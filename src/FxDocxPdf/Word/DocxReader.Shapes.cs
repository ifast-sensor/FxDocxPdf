// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    /// <summary>Resolved anchor position: reference frame, alignment, absolute offset and wp14 percentage offset.</summary>
    private sealed record AnchorPlacement(
        string HRel, string VRel, string? HAlign, string? VAlign,
        long OffX, long OffY, double? HPct, double? VPct);

    /// <summary>
    /// Reads positionH/positionV. They may be wrapped in mc:AlternateContent (the wp14 percentage form puts
    /// pctPos*Offset in the Choice branch and a posOffset fallback beside it), so search descendants.
    /// </summary>
    private static AnchorPlacement ReadAnchorPlacement(XElement anchor, string defaultHRel, string defaultVRel)
    {
        var posH = anchor.Descendants(WP + "positionH").FirstOrDefault();
        var posV = anchor.Descendants(WP + "positionV").FirstOrDefault();
        long offX = 0, offY = 0;
        double? hPct = null, vPct = null;
        string? hAlign = null, vAlign = null;
        var hRel = defaultHRel;
        var vRel = defaultVRel;
        if (posH != null)
        {
            hRel = posH.Attribute("relativeFrom")?.Value ?? defaultHRel;
            if (long.TryParse(posH.Element(WP + "posOffset")?.Value, out var hv)) offX = hv;
            if (double.TryParse(posH.Element(WP14 + "pctPosHOffset")?.Value, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out var hp))
                hPct = hp / 100000d;
            hAlign = posH.Element(WP + "align")?.Value;
        }
        if (posV != null)
        {
            vRel = posV.Attribute("relativeFrom")?.Value ?? defaultVRel;
            if (long.TryParse(posV.Element(WP + "posOffset")?.Value, out var vv)) offY = vv;
            if (double.TryParse(posV.Element(WP14 + "pctPosVOffset")?.Value, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out var vp))
                vPct = vp / 100000d;
            vAlign = posV.Element(WP + "align")?.Value;
        }
        return new AnchorPlacement(hRel, vRel, hAlign, vAlign, offX, offY, hPct, vPct);
    }

    /// <summary>
    /// Reads anchor shapes (filled rectangles) from drawing elements.
    /// Handles both simple shapes and group shapes (wpg:wgp).
    /// </summary>
    private static List<DocxShape> ReadAnchorShapes(XElement drawing, Dictionary<string, string>? themeColors)
    {
        var result = new List<DocxShape>();
        var anchor = drawing.Descendants(WP + "anchor").FirstOrDefault();
        if (anchor == null) return result;

        // Only interested in behind-doc shapes (background fills)
        if (anchor.Attribute("behindDoc")?.Value != "1") return result;

        // Skip if it has a blip (it's an image, not a shape)
        if (anchor.Descendants(A + "blip").Any()) return result;

        // Get anchor position. When the anchor uses a percentage or alignment instead of posOffset the
        // absolute offset stays 0 and the renderer resolves the origin from the page/margin frame.
        var placement = ReadAnchorPlacement(anchor, "column", "paragraph");
        long anchorOffsetX = placement.OffX, anchorOffsetY = placement.OffY;
        long anchorExtCx = 0, anchorExtCy = 0;
        var anchorExtent = anchor.Element(WP + "extent");
        if (anchorExtent != null)
        {
            long.TryParse(anchorExtent.Attribute("cx")?.Value, out anchorExtCx);
            long.TryParse(anchorExtent.Attribute("cy")?.Value, out anchorExtCy);
        }

        List<DocxShape> Stamp(List<DocxShape> shapes) => shapes.Select(s => s with
        {
            HRelativeFrom = placement.HRel,
            VRelativeFrom = placement.VRel,
            HAlign = placement.HAlign,
            VAlign = placement.VAlign,
            HPct = placement.HPct,
            VPct = placement.VPct,
            AnchorWidthEmu = anchorExtCx,
            AnchorHeightEmu = anchorExtCy,
        }).ToList();

        // Check for group shape (wpg:wgp)
        var grpSp = anchor.Descendants(WPG + "wgp").FirstOrDefault();
        if (grpSp != null)
        {
            // Read group coordinate mapping
            var grpSpPr = grpSp.Element(WPG + "grpSpPr");
            var grpXfrm = grpSpPr?.Element(A + "xfrm");
            long grpExtCx = 1, grpExtCy = 1, chOffX = 0, chOffY = 0, chExtCx = 1, chExtCy = 1;
            if (grpXfrm != null)
            {
                var ext = grpXfrm.Element(A + "ext");
                if (ext != null)
                {
                    long.TryParse(ext.Attribute("cx")?.Value, out grpExtCx);
                    long.TryParse(ext.Attribute("cy")?.Value, out grpExtCy);
                }
                var chOff = grpXfrm.Element(A + "chOff");
                if (chOff != null)
                {
                    long.TryParse(chOff.Attribute("x")?.Value, out chOffX);
                    long.TryParse(chOff.Attribute("y")?.Value, out chOffY);
                }
                var chExt = grpXfrm.Element(A + "chExt");
                if (chExt != null)
                {
                    long.TryParse(chExt.Attribute("cx")?.Value, out chExtCx);
                    long.TryParse(chExt.Attribute("cy")?.Value, out chExtCy);
                }
            }
            if (chExtCx == 0) chExtCx = 1;
            if (chExtCy == 0) chExtCy = 1;

            // Read group-level fill for grpFill inheritance
            PdfColor? grpFillColor = null;
            float grpFillAlpha = 1f;
            var grpSolidFill = grpSpPr?.Element(A + "solidFill");
            if (grpSolidFill != null)
            {
                (grpFillColor, grpFillAlpha) = ResolveSolidFill(grpSolidFill, themeColors);
            }

            // Process child shapes (both direct wsp and nested grpSp sub-groups)
            ProcessGroupChildren(grpSp, result, themeColors, grpFillColor, grpFillAlpha,
                anchorOffsetX, anchorOffsetY, chOffX, chOffY, grpExtCx, grpExtCy, chExtCx, chExtCy);
            return Stamp(result);
        }

        // Fall back to single-shape handling (non-group)
        var spPr = anchor.Descendants(WPS + "spPr").FirstOrDefault()
              ?? anchor.Descendants(A + "spPr").FirstOrDefault();
        if (spPr == null) return result;

        // Check for stroke
        PdfColor? singleStrokeColor = null;
        float singleStrokeWidth = 0;
        var singleLn = spPr.Element(A + "ln");
        if (singleLn != null)
        {
            var lnFill = singleLn.Element(A + "solidFill");
            if (lnFill != null)
            {
                (singleStrokeColor, _) = ResolveSolidFill(lnFill, themeColors);
                float.TryParse(singleLn.Attribute("w")?.Value, out singleStrokeWidth);
            }
        }

        bool singleHasNoFill = spPr.Element(A + "noFill") != null;
        if (singleHasNoFill && singleStrokeColor == null) return result;

        PdfColor? singleColor = null;
        float singleAlpha = 1f;
        var solidFill = spPr.Element(A + "solidFill");
        if (solidFill != null)
        {
            (singleColor, singleAlpha) = ResolveSolidFill(solidFill, themeColors);
        }
        if (singleColor == null && singleStrokeColor == null) return result;

        // Get extent (size)
        var extent = anchor.Element(WP + "extent");
        long widthEmu = 0, heightEmu = 0;
        if (extent != null)
        {
            long.TryParse(extent.Attribute("cx")?.Value, out widthEmu);
            long.TryParse(extent.Attribute("cy")?.Value, out heightEmu);
        }

        var (presetGeom, frameThicknessRatio, customPaths) =
            ReadShapeGeometry(spPr, widthEmu, heightEmu);

        var shapeFill = singleColor ?? new PdfColor(1, 1, 1); // default white if stroke-only
        result.Add(new DocxShape(widthEmu, heightEmu, anchorOffsetX, anchorOffsetY, shapeFill, singleAlpha,
            presetGeom, frameThicknessRatio, customPaths,
            StrokeColor: singleStrokeColor, StrokeWidthEmu: singleStrokeWidth,
            FillOnly: singleColor != null && singleStrokeColor == null,
            HasFill: singleColor != null));
        return Stamp(result);
    }

    private static void ProcessGroupChildren(
        XElement groupElement, List<DocxShape> result,
        Dictionary<string, string>? themeColors,
        PdfColor? grpFillColor, float grpFillAlpha,
        long anchorOffsetX, long anchorOffsetY,
        long chOffX, long chOffY,
        long grpExtCx, long grpExtCy,
        long chExtCx, long chExtCy)
    {
        foreach (var child in groupElement.Elements())
        {
            if (child.Name == WPS + "wsp")
            {
                ReadSingleWspShape(child, result, themeColors, grpFillColor, grpFillAlpha,
                    anchorOffsetX, anchorOffsetY, chOffX, chOffY, grpExtCx, grpExtCy, chExtCx, chExtCy);
            }
            else if (child.Name == WPG + "grpSp")
            {
                // Nested sub-group: read its own coordinate mapping, then recurse
                var subGrpSpPr = child.Element(WPG + "grpSpPr");
                var subXfrm = subGrpSpPr?.Element(A + "xfrm");
                long subOffX = 0, subOffY = 0, subCx = 1, subCy = 1;
                long subChOffX = 0, subChOffY = 0, subChCx = 1, subChCy = 1;
                if (subXfrm != null)
                {
                    var off = subXfrm.Element(A + "off");
                    if (off != null)
                    {
                        long.TryParse(off.Attribute("x")?.Value, out subOffX);
                        long.TryParse(off.Attribute("y")?.Value, out subOffY);
                    }
                    var ext = subXfrm.Element(A + "ext");
                    if (ext != null)
                    {
                        long.TryParse(ext.Attribute("cx")?.Value, out subCx);
                        long.TryParse(ext.Attribute("cy")?.Value, out subCy);
                    }
                    var cOff = subXfrm.Element(A + "chOff");
                    if (cOff != null)
                    {
                        long.TryParse(cOff.Attribute("x")?.Value, out subChOffX);
                        long.TryParse(cOff.Attribute("y")?.Value, out subChOffY);
                    }
                    var cExt = subXfrm.Element(A + "chExt");
                    if (cExt != null)
                    {
                        long.TryParse(cExt.Attribute("cx")?.Value, out subChCx);
                        long.TryParse(cExt.Attribute("cy")?.Value, out subChCy);
                    }
                }
                if (subChCx == 0) subChCx = 1;
                if (subChCy == 0) subChCy = 1;

                // Sub-group fill inheritance
                PdfColor? subGrpFill = grpFillColor;
                float subGrpAlpha = grpFillAlpha;
                var subFill = subGrpSpPr?.Element(A + "solidFill");
                if (subFill != null)
                    (subGrpFill, subGrpAlpha) = ResolveSolidFill(subFill, themeColors);

                // Map sub-group origin to parent coordinate space then to page EMU
                var mappedAnchorX = anchorOffsetX + (subOffX - chOffX) * grpExtCx / chExtCx;
                var mappedAnchorY = anchorOffsetY + (subOffY - chOffY) * grpExtCy / chExtCy;
                var mappedExtCx = subCx * grpExtCx / chExtCx;
                var mappedExtCy = subCy * grpExtCy / chExtCy;

                ProcessGroupChildren(child, result, themeColors, subGrpFill, subGrpAlpha,
                    mappedAnchorX, mappedAnchorY,
                    subChOffX, subChOffY,
                    mappedExtCx, mappedExtCy,
                    subChCx, subChCy);
            }
        }
    }

    private static void ReadSingleWspShape(
        XElement childWsp, List<DocxShape> result,
        Dictionary<string, string>? themeColors,
        PdfColor? grpFillColor, float grpFillAlpha,
        long anchorOffsetX, long anchorOffsetY,
        long chOffX, long chOffY,
        long grpExtCx, long grpExtCy,
        long chExtCx, long chExtCy)
    {
        var childSpPr = childWsp.Element(WPS + "spPr") ?? childWsp.Element(A + "spPr");
        if (childSpPr == null) return;

        // Read stroke/outline
        PdfColor? strokeColor = null;
        float strokeWidthEmu = 0;
        var ln = childSpPr.Element(A + "ln");
        if (ln != null)
        {
            var lnNoFill = ln.Element(A + "noFill");
            if (lnNoFill == null)
            {
                var lnFill = ln.Element(A + "solidFill");
                if (lnFill != null)
                {
                    (strokeColor, _) = ResolveSolidFill(lnFill, themeColors);
                    float.TryParse(ln.Attribute("w")?.Value, out strokeWidthEmu);
                }
            }
        }

        bool hasNoFill = childSpPr.Element(A + "noFill") != null;

        PdfColor? fillColor = null;
        float alpha = 1f;
        if (!hasNoFill)
        {
            var childFill = childSpPr.Element(A + "solidFill");
            if (childFill != null)
            {
                (fillColor, alpha) = ResolveSolidFill(childFill, themeColors);
            }
            else if (childSpPr.Element(A + "grpFill") != null && grpFillColor != null)
            {
                fillColor = grpFillColor;
                alpha = grpFillAlpha;
            }
            else if (childSpPr.Element(A + "grpFill") == null)
            {
                // No explicit fill: shape style fillRef supplies the colour (idx 0 means no fill).
                var fillRef = childWsp.Element(WPS + "style")?.Element(A + "fillRef");
                var fillRefColor = fillRef?.Element(A + "schemeClr") ?? fillRef?.Element(A + "srgbClr");
                if (fillRefColor != null && fillRef!.Attribute("idx")?.Value != "0")
                    (fillColor, alpha) = ResolveSolidFill(new XElement(A + "solidFill", fillRefColor), themeColors);
            }
        }

        // Skip if neither fill nor stroke
        if (fillColor == null && strokeColor == null) return;

        // Get child shape position/size in child coordinate space
        var childXfrm = childSpPr.Element(A + "xfrm");
        if (childXfrm == null) return;
        long childOffX = 0, childOffY = 0, childCx = 0, childCy = 0;
        var cOff = childXfrm.Element(A + "off");
        if (cOff != null)
        {
            long.TryParse(cOff.Attribute("x")?.Value, out childOffX);
            long.TryParse(cOff.Attribute("y")?.Value, out childOffY);
        }
        var cExt = childXfrm.Element(A + "ext");
        if (cExt != null)
        {
            long.TryParse(cExt.Attribute("cx")?.Value, out childCx);
            long.TryParse(cExt.Attribute("cy")?.Value, out childCy);
        }

        var (childPresetGeom, childFrameThicknessRatio, childCustomPaths) =
            ReadShapeGeometry(childSpPr, childCx, childCy);

        // Map child coordinates to page-relative EMU
        var pageX = anchorOffsetX + (childOffX - chOffX) * grpExtCx / chExtCx;
        var pageY = anchorOffsetY + (childOffY - chOffY) * grpExtCy / chExtCy;
        var pageW = childCx * grpExtCx / chExtCx;
        var pageH = childCy * grpExtCy / chExtCy;

        var shapeFill = fillColor ?? new PdfColor(1, 1, 1);
        result.Add(new DocxShape(pageW, pageH, pageX, pageY, shapeFill, alpha,
            childPresetGeom, childFrameThicknessRatio, childCustomPaths,
            StrokeColor: strokeColor, StrokeWidthEmu: strokeWidthEmu,
            FillOnly: fillColor != null && strokeColor == null,
            HasFill: fillColor != null));
    }

    /// <summary>
    /// For a wps:wsp that sits inside a wpg group, returns its rectangle in EMU relative to the
    /// outermost group frame (top-left of the frame = 0,0), applying each group's child-to-frame scale.
    /// Returns false when the shape is not inside a group or has no xfrm.
    /// </summary>
    private static bool TryGetGroupChildRect(XElement wsp, out long x, out long y, out long w, out long h)
    {
        x = y = w = h = 0;
        var xfrm = wsp.Element(WPS + "spPr")?.Element(A + "xfrm");
        var off = xfrm?.Element(A + "off");
        var ext = xfrm?.Element(A + "ext");
        if (off == null || ext == null) return false;
        long.TryParse(off.Attribute("x")?.Value, out var curX);
        long.TryParse(off.Attribute("y")?.Value, out var curY);
        long.TryParse(ext.Attribute("cx")?.Value, out var curW);
        long.TryParse(ext.Attribute("cy")?.Value, out var curH);

        bool insideGroup = false;
        // Walk up through each enclosing group (wgp or nested grpSp), mapping child space to its parent space.
        foreach (var grp in wsp.Ancestors().Where(e => e.Name == WPG + "wgp" || e.Name == WPG + "grpSp"))
        {
            var gx = grp.Element(WPG + "grpSpPr")?.Element(A + "xfrm");
            if (gx == null) { insideGroup = true; continue; }
            long gOffX = 0, gOffY = 0, gExtCx = 1, gExtCy = 1, cOffX = 0, cOffY = 0, cExtCx = 1, cExtCy = 1;
            var gOff = gx.Element(A + "off");
            if (gOff != null)
            {
                long.TryParse(gOff.Attribute("x")?.Value, out gOffX);
                long.TryParse(gOff.Attribute("y")?.Value, out gOffY);
            }
            var gExt = gx.Element(A + "ext");
            if (gExt != null)
            {
                long.TryParse(gExt.Attribute("cx")?.Value, out gExtCx);
                long.TryParse(gExt.Attribute("cy")?.Value, out gExtCy);
            }
            var cOff = gx.Element(A + "chOff");
            if (cOff != null)
            {
                long.TryParse(cOff.Attribute("x")?.Value, out cOffX);
                long.TryParse(cOff.Attribute("y")?.Value, out cOffY);
            }
            var cExt = gx.Element(A + "chExt");
            if (cExt != null)
            {
                long.TryParse(cExt.Attribute("cx")?.Value, out cExtCx);
                long.TryParse(cExt.Attribute("cy")?.Value, out cExtCy);
            }
            if (cExtCx == 0) cExtCx = 1;
            if (cExtCy == 0) cExtCy = 1;

            curX = (curX - cOffX) * gExtCx / cExtCx;
            curY = (curY - cOffY) * gExtCy / cExtCy;
            curW = curW * gExtCx / cExtCx;
            curH = curH * gExtCy / cExtCy;
            // A nested grpSp's off is in its parent's child space; the outermost wgp's off is the
            // anchor position itself, so it is not added.
            if (grp.Name == WPG + "grpSp")
            {
                curX += gOffX;
                curY += gOffY;
            }
            insideGroup = true;
        }
        if (!insideGroup) return false;
        x = curX; y = curY; w = curW; h = curH;
        return true;
    }

    private static (string? PresetGeometry, float FrameThicknessRatio, List<DocxCustomPath>? CustomPaths)
        ReadShapeGeometry(XElement spPr, long widthEmu, long heightEmu)
    {
        string? presetGeom = null;
        float frameThicknessRatio = 0.125f;
        List<DocxCustomPath>? customPaths = null;

        var prstGeom = spPr.Element(A + "prstGeom");
        if (prstGeom != null)
        {
            presetGeom = prstGeom.Attribute("prst")?.Value;
            if (presetGeom == "frame")
            {
                var avLst = prstGeom.Element(A + "avLst");
                var gd = avLst?.Elements(A + "gd")
                    .FirstOrDefault(g => g.Attribute("name")?.Value == "adj1");
                if (gd != null)
                {
                    var fmla = gd.Attribute("fmla")?.Value;
                    if (fmla != null && fmla.StartsWith("val ") &&
                        int.TryParse(fmla.Substring(4), out var v))
                        frameThicknessRatio = v / 100000f;
                }
            }
            return (presetGeom, frameThicknessRatio, customPaths);
        }

        var custGeom = spPr.Element(A + "custGeom");
        if (custGeom != null)
        {
            customPaths = ParseCustomGeometryPaths(custGeom, widthEmu, heightEmu);
            if (customPaths is { Count: > 0 })
                presetGeom = "custom";
        }

        return (presetGeom, frameThicknessRatio, customPaths);
    }
}

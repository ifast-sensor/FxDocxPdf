// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Shape rendering ─────────────────────────────────────────────────

    private static void RenderShape(RenderState state, DocxShape shape)
    {
        const float emuPerPoint = 914400f / 72f;

        var width = shape.WidthEmu / emuPerPoint;
        var height = shape.HeightEmu / emuPerPoint;
        var x = state.Options.MarginLeft + shape.OffsetXEmu / emuPerPoint;
        var y = (state.Options.PageHeight - state.Options.MarginTop) - shape.OffsetYEmu / emuPerPoint - height;

        if (shape.HAlign != null || shape.HPct != null || shape.VAlign != null || shape.VPct != null)
            (x, y) = ResolveAnchoredShapeOrigin(state.Options, shape, x, y, height);

        // Alpha-blend fill color over white background
        var fc = shape.FillColor;
        var a = shape.Alpha;
        var blended = new PdfColor(
            1f + (fc.R - 1f) * a,
            1f + (fc.G - 1f) * a,
            1f + (fc.B - 1f) * a);

        RenderShapeGeometry(state.CurrentPage!, x, y, width, height, blended, shape);

        // Render stroke/outline if present (the box outline is only right for rectangles)
        if (shape.StrokeColor != null && shape.PresetGeometry is null or "rect")
        {
            var strokeWidth = shape.StrokeWidthEmu > 0 ? shape.StrokeWidthEmu / emuPerPoint : 0.75f;
            var sc = shape.StrokeColor.Value;
            state.CurrentPage!.AddLine(x, y, x + width, y, sc, strokeWidth);                // bottom
            state.CurrentPage!.AddLine(x, y + height, x + width, y + height, sc, strokeWidth); // top
            state.CurrentPage!.AddLine(x, y, x, y + height, sc, strokeWidth);                // left
            state.CurrentPage!.AddLine(x + width, y, x + width, y + height, sc, strokeWidth); // right
        }
    }

    // Places a shape whose anchor uses alignment or a percentage offset instead of an absolute posOffset;
    // shape.Offset*Emu is then the shape's offset inside the anchor frame.
    private static (float X, float Y) ResolveAnchoredShapeOrigin(
        LayoutSettings options, DocxShape shape, float legacyX, float legacyY, float height)
    {
        const float emuPerPoint = 914400f / 72f;
        var frameW = shape.AnchorWidthEmu / emuPerPoint;
        var frameH = shape.AnchorHeightEmu / emuPerPoint;
        var x = legacyX;
        var y = legacyY;

        if (shape.HAlign != null || shape.HPct != null)
        {
            var onPage = shape.HRelativeFrom == "page";
            var refLeft = onPage ? 0f : options.MarginLeft;
            var refW = onPage ? options.PageWidth : options.PageWidth - options.MarginLeft - options.MarginRight;
            var frameLeft = shape.HAlign switch
            {
                "center" => refLeft + (refW - frameW) / 2,
                "right" => refLeft + refW - frameW,
                "left" => refLeft,
                _ => refLeft + (float)(shape.HPct ?? 0) * refW,
            };
            x = frameLeft + shape.OffsetXEmu / emuPerPoint;
        }

        if (shape.VAlign != null || shape.VPct != null)
        {
            var onPage = shape.VRelativeFrom == "page";
            var refTop = onPage ? options.PageHeight : options.PageHeight - options.MarginTop;
            var refH = onPage ? options.PageHeight : options.PageHeight - options.MarginTop - options.MarginBottom;
            var frameTop = shape.VAlign switch
            {
                "center" => refTop - (refH - frameH) / 2,
                "bottom" => refTop - refH + frameH,
                "top" => refTop,
                _ => refTop - (float)(shape.VPct ?? 0) * refH,
            };
            y = frameTop - shape.OffsetYEmu / emuPerPoint - height;
        }

        return (x, y);
    }

    private static void RenderHeaderFooterShape(PdfPage page, LayoutSettings options, DocxShape shape)
    {
        const float emuPerPoint = 914400f / 72f;

        var width = shape.WidthEmu / emuPerPoint;
        var height = shape.HeightEmu / emuPerPoint;
        var x = options.MarginLeft + shape.OffsetXEmu / emuPerPoint;
        // Header/footer anchors are typically page-relative; don't subtract page top margin.
        var y = options.PageHeight - shape.OffsetYEmu / emuPerPoint - height;

        var fc = shape.FillColor;
        var a = shape.Alpha;
        var blended = new PdfColor(
            1f + (fc.R - 1f) * a,
            1f + (fc.G - 1f) * a,
            1f + (fc.B - 1f) * a);

        RenderShapeGeometry(page, x, y, width, height, blended, shape);

        if (shape.StrokeColor != null && shape.PresetGeometry is null or "rect")
        {
            var strokeWidth = shape.StrokeWidthEmu > 0 ? shape.StrokeWidthEmu / emuPerPoint : 0.75f;
            var sc = shape.StrokeColor.Value;
            page.AddLine(x, y, x + width, y, sc, strokeWidth);
            page.AddLine(x, y + height, x + width, y + height, sc, strokeWidth);
            page.AddLine(x, y, x, y + height, sc, strokeWidth);
            page.AddLine(x + width, y, x + width, y + height, sc, strokeWidth);
        }
    }

    /// <summary>
    /// Renders shape geometry. For "frame" shapes, draws only the border area.
    /// Supports frame, ellipse and custom polygon paths; defaults to rectangle.
    /// </summary>
    private static void RenderShapeGeometry(PdfPage page, float x, float y, float width, float height,
        PdfColor color, DocxShape shape)
    {
        // If shape has no explicit fill (stroke-only), skip fill rendering
        if (!shape.HasFill) return;

        if (shape.PresetGeometry == "frame")
        {
            // Frame shape: draw 4 border rectangles, leaving center empty
            var t = shape.FrameThicknessRatio * Math.Min(width, height);
            // Top border
            page.AddRectangle(x, y + height - t, width, t, color);
            // Bottom border
            page.AddRectangle(x, y, width, t, color);
            // Left border (between top and bottom)
            page.AddRectangle(x, y + t, t, height - 2 * t, color);
            // Right border (between top and bottom)
            page.AddRectangle(x + width - t, y + t, t, height - 2 * t, color);
        }
        else if (shape.PresetGeometry == "ellipse")
        {
            page.AddEllipse(x, y, width, height, color);
        }
        else if (shape.PresetGeometry == "custom" && shape.CustomPaths is { Count: > 0 })
        {
            foreach (var path in shape.CustomPaths)
            {
                if (path.Subpaths.Count == 0)
                    continue;

                var mappedSubpaths = path.Subpaths
                    .Where(subpath => subpath.Count >= 3)
                    .Select(subpath => subpath
                        .Select(p => new PdfPoint(
                            x + p.X * width,
                            y + height - p.Y * height))
                        .ToList())
                    .Where(subpath => subpath.Count >= 3)
                    .ToList();

                if (mappedSubpaths.Count == 0)
                    continue;

                // Always use AddCompoundPolygon so the even-odd fill rule
                // (path.UseEvenOddFill) is honoured for single-subpath shapes too.
                page.AddCompoundPolygon(mappedSubpaths, color, path.UseEvenOddFill);
            }
        }
        else if (shape.PresetGeometry == "homePlate")
        {
            // Preset default adj=50000 of the short side gives the tip depth.
            var tip = Math.Min(width, height) * 0.5f;
            page.AddCompoundPolygon(new List<List<PdfPoint>>
            {
                new()
                {
                    new PdfPoint(x, y + height),
                    new PdfPoint(x + width - tip, y + height),
                    new PdfPoint(x + width, y + height / 2),
                    new PdfPoint(x + width - tip, y),
                    new PdfPoint(x, y),
                },
            }, color, false);
        }
        else
        {
            page.AddRectangle(x, y, width, height, color);
        }
    }

    // ── Image rendering ─────────────────────────────────────────────────

    private static void RenderImage(RenderState state, DocxImage image, string alignment = "left", float inlineVerticalOffset = 0)
    {
        const float emuPerPoint = 914400f / 72f;

        var width = image.WidthEmu > 0 ? image.WidthEmu / emuPerPoint : 200f;
        var height = image.HeightEmu > 0 ? image.HeightEmu / emuPerPoint : 150f;

        // Anchor images: render at absolute offset position without advancing cursor
        if (image.IsAnchor && !image.IsWrapTopBottom)
        {
            // BehindDoc images are rendered on the page they appear on
            if (image.IsBehindDoc)
            {
                var pageIdx = state.Doc.Pages.Count - 1;
                if (!state.BehindDocImagesPerPage.TryGetValue(pageIdx, out var list))
                {
                    list = new List<(DocxImage, float)>();
                    state.BehindDocImagesPerPage[pageIdx] = list;
                }
                list.Add((image, state.CurrentY));
                return;
            }

            var anchorX = state.Options.MarginLeft + image.OffsetXEmu / emuPerPoint;
            // For positionV relativeFrom="paragraph", Word measures the anchor
            // from the paragraph's line-box TOP, not its baseline.  Use the
            // captured paragraph top (set at paragraph entry, before the
            // top-of-page ascent advance) as the anchor base.  Fall back to
            // CurrentY for unset/non-paragraph relative anchors.
            var anchorBaseY = image.RelativeFromV == "paragraph" && state.CurrentParagraphTopY > 0
                ? state.CurrentParagraphTopY
                : state.CurrentY;
            var anchorY = anchorBaseY - image.OffsetYEmu / emuPerPoint;

            // Clamp to page bounds
            if (width > state.Options.PageWidth - state.Options.MarginLeft - state.Options.MarginRight)
            {
                var scale = (state.Options.PageWidth - state.Options.MarginLeft - state.Options.MarginRight) / width;
                width *= scale;
                height *= scale;
            }

            state.CurrentPage!.AddImage(image.Content, anchorX, anchorY - height, width, height);
            return; // Don't advance Y
        }

        // Clamp to usable width
        if (width > state.UsableWidth)
        {
            var scale = state.UsableWidth / width;
            width *= scale;
            height *= scale;
        }

        // Move the whole image to the next column/page when it does not fit in
        // the remaining space. Word keeps an inline image intact rather than
        // clipping it at the bottom. EnsurePage only adds a page once the cursor
        // is already past the bottom margin, which leaves a partial image
        // clipped, so handle the break here. In a multi-column section flow to
        // the next column first (as EnsurePage does); only force a new page when
        // no column remains. Skip entirely when already at the top of a fresh
        // column/page, otherwise an image taller than the usable area would push
        // out a blank column/page ahead of it (Word overflows there).
        if (state.CurrentY - height < state.Options.MarginBottom && !state.IsTopOfPage)
        {
            if (!(state.ColumnCount > 1 && state.AdvanceToNextColumn()))
                state.ForceNewPage();
        }

        var x = state.Options.MarginLeft;
        if (image.IsWrapTopBottom)
        {
            // wrapTopAndBottom: use anchor horizontal offset
            const float emuPerPt = 914400f / 72f;
            x = state.Options.MarginLeft + image.OffsetXEmu / emuPerPt;
            if (x + width > state.Options.PageWidth - state.Options.MarginRight)
                x = state.Options.PageWidth - state.Options.MarginRight - width;
            if (x < state.Options.MarginLeft)
                x = state.Options.MarginLeft;
        }
        else if (alignment == "center")
            x = state.Options.MarginLeft + (state.UsableWidth - width) / 2;
        else if (alignment == "right")
            x = state.Options.MarginLeft + state.UsableWidth - width;
        var y = state.CurrentY - height + inlineVerticalOffset;
        var maximumY = state.Options.PageHeight - state.Options.MarginTop - height;
        if (y > maximumY)
            y = maximumY;

        state.CurrentPage!.AddImage(image.Content, x, y, width, height);
        state.AdvanceY(height + 1f); // 1pt gap after image
    }
}

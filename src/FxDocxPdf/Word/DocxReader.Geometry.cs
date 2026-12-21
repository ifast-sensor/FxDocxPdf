// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static List<DocxCustomPath>? ParseCustomGeometryPaths(XElement custGeom, long widthEmu, long heightEmu)
    {
        var pathList = custGeom.Element(A + "pathLst");
        if (pathList == null) return null;

        var result = new List<DocxCustomPath>();
        foreach (var path in pathList.Elements(A + "path"))
        {
            long pathW = widthEmu > 0 ? widthEmu : 1;
            long pathH = heightEmu > 0 ? heightEmu : 1;
            if (long.TryParse(path.Attribute("w")?.Value, out var parsedW) && parsedW > 0)
                pathW = parsedW;
            if (long.TryParse(path.Attribute("h")?.Value, out var parsedH) && parsedH > 0)
                pathH = parsedH;

            var vars = new Dictionary<string, double>(StringComparer.Ordinal)
            {
                ["w"] = pathW,
                ["h"] = pathH,
            };

            var gdList = custGeom.Element(A + "gdLst");
            if (gdList != null)
            {
                foreach (var gd in gdList.Elements(A + "gd"))
                {
                    var name = gd.Attribute("name")?.Value;
                    var fmla = gd.Attribute("fmla")?.Value;
                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(fmla))
                        continue;
                    vars[name] = EvaluateGuideFormula(fmla, vars);
                }
            }

            var subpaths = new List<List<DocxPolygonPoint>>();
            var current = new List<DocxPolygonPoint>();
            foreach (var cmd in path.Elements())
            {
                if (cmd.Name == A + "moveTo")
                {
                    if (current.Count >= 3)
                        subpaths.Add(current);
                    current = new List<DocxPolygonPoint>();
                    var pt = cmd.Element(A + "pt");
                    if (TryReadPathPoint(pt, vars, pathW, pathH, out var p))
                        current.Add(p);
                }
                else if (cmd.Name == A + "lnTo")
                {
                    var pt = cmd.Element(A + "pt");
                    if (TryReadPathPoint(pt, vars, pathW, pathH, out var p))
                        current.Add(p);
                }
                else if (cmd.Name == A + "arcTo")
                {
                    // Approximate arcTo segments into polyline points.
                    AppendArcToPoints(current, cmd, vars, pathW, pathH);
                }
                else if (cmd.Name == A + "quadBezTo")
                {
                    // Approximate quadratic Bezier segments into polyline points.
                    AppendQuadraticBezierPoints(current, cmd, vars, pathW, pathH);
                }
                else if (cmd.Name == A + "cubicBezTo")
                {
                    // Approximate cubic Bezier segments into polyline points.
                    AppendCubicBezierPoints(current, cmd, vars, pathW, pathH);
                }
                else if (cmd.Name == A + "close")
                {
                    if (current.Count >= 3)
                    {
                        subpaths.Add(current);
                        current = new List<DocxPolygonPoint>();
                    }
                }
            }

            if (current.Count >= 3)
                subpaths.Add(current);

            if (subpaths.Count > 0)
            {
                // Always use even-odd fill for custGeom paths. Complex single-subpath
                // polygons that self-intersect (e.g. decorative arcs) require even-odd
                // to render correctly instead of filling the entire bounding area solid.
                result.Add(new DocxCustomPath(subpaths, UseEvenOddFill: true));
            }
        }

        return result.Count > 0 ? result : null;
    }

    private static bool TryReadPathPoint(XElement? pt, Dictionary<string, double> vars, long pathW, long pathH,
        out DocxPolygonPoint point)
    {
        point = new DocxPolygonPoint(0, 0);
        if (pt == null) return false;

        var xToken = pt.Attribute("x")?.Value;
        var yToken = pt.Attribute("y")?.Value;
        if (string.IsNullOrEmpty(xToken) || string.IsNullOrEmpty(yToken))
            return false;

        var x = ResolveGuideToken(xToken, vars);
        var y = ResolveGuideToken(yToken, vars);
        if (pathW <= 0 || pathH <= 0) return false;

        var xNorm = (float)(x / pathW);
        var yNorm = (float)(y / pathH);
        point = new DocxPolygonPoint(
            Math.Clamp(xNorm, -0.25f, 1.25f),
            Math.Clamp(yNorm, -0.25f, 1.25f));
        return true;
    }

    private static void AppendArcToPoints(List<DocxPolygonPoint> current, XElement arcTo,
        Dictionary<string, double> vars, long pathW, long pathH)
    {
        if (current.Count == 0 || pathW <= 0 || pathH <= 0)
            return;

        var wR = ResolveGuideToken(arcTo.Attribute("wR")?.Value ?? "0", vars);
        var hR = ResolveGuideToken(arcTo.Attribute("hR")?.Value ?? "0", vars);
        var stAng = ResolveGuideToken(arcTo.Attribute("stAng")?.Value ?? "0", vars);
        var swAng = ResolveGuideToken(arcTo.Attribute("swAng")?.Value ?? "0", vars);

        if (Math.Abs(wR) < 0.0001 || Math.Abs(hR) < 0.0001 || Math.Abs(swAng) < 0.0001)
            return;

        var startRad = stAng / 60000d * Math.PI / 180d;
        var sweepRad = swAng / 60000d * Math.PI / 180d;

        // In DrawingML arcTo, the current point is on the ellipse at start angle.
        var startX = current[^1].X * pathW;
        var startY = current[^1].Y * pathH;
        var centerX = startX - wR * Math.Cos(startRad);
        var centerY = startY - hR * Math.Sin(startRad);

        var steps = Math.Clamp((int)Math.Ceiling(Math.Abs(sweepRad) / (Math.PI / 16d)), 4, 96);
        for (var i = 1; i <= steps; i++)
        {
            var t = startRad + sweepRad * i / steps;
            var x = centerX + wR * Math.Cos(t);
            var y = centerY + hR * Math.Sin(t);
            AppendNormalizedPoint(current, x, y, pathW, pathH);
        }
    }

    private static void AppendQuadraticBezierPoints(List<DocxPolygonPoint> current, XElement quadBezTo,
        Dictionary<string, double> vars, long pathW, long pathH)
    {
        if (current.Count == 0 || pathW <= 0 || pathH <= 0)
            return;

        var pts = quadBezTo.Elements(A + "pt").ToList();
        if (pts.Count < 2)
            return;

        if (!TryReadPathPoint(pts[0], vars, pathW, pathH, out var c1) ||
            !TryReadPathPoint(pts[1], vars, pathW, pathH, out var p2))
            return;

        var p0x = current[^1].X * pathW;
        var p0y = current[^1].Y * pathH;
        var p1x = c1.X * pathW;
        var p1y = c1.Y * pathH;
        var p2x = p2.X * pathW;
        var p2y = p2.Y * pathH;

        const int steps = 12;
        for (var i = 1; i <= steps; i++)
        {
            var t = i / (double)steps;
            var mt = 1d - t;
            var x = mt * mt * p0x + 2d * mt * t * p1x + t * t * p2x;
            var y = mt * mt * p0y + 2d * mt * t * p1y + t * t * p2y;
            AppendNormalizedPoint(current, x, y, pathW, pathH);
        }
    }

    private static void AppendCubicBezierPoints(List<DocxPolygonPoint> current, XElement cubicBezTo,
        Dictionary<string, double> vars, long pathW, long pathH)
    {
        if (current.Count == 0 || pathW <= 0 || pathH <= 0)
            return;

        var pts = cubicBezTo.Elements(A + "pt").ToList();
        if (pts.Count < 3)
            return;

        if (!TryReadPathPoint(pts[0], vars, pathW, pathH, out var c1) ||
            !TryReadPathPoint(pts[1], vars, pathW, pathH, out var c2) ||
            !TryReadPathPoint(pts[2], vars, pathW, pathH, out var p3))
            return;

        var p0x = current[^1].X * pathW;
        var p0y = current[^1].Y * pathH;
        var p1x = c1.X * pathW;
        var p1y = c1.Y * pathH;
        var p2x = c2.X * pathW;
        var p2y = c2.Y * pathH;
        var p3x = p3.X * pathW;
        var p3y = p3.Y * pathH;

        const int steps = 16;
        for (var i = 1; i <= steps; i++)
        {
            var t = i / (double)steps;
            var mt = 1d - t;
            var x = mt * mt * mt * p0x
                + 3d * mt * mt * t * p1x
                + 3d * mt * t * t * p2x
                + t * t * t * p3x;
            var y = mt * mt * mt * p0y
                + 3d * mt * mt * t * p1y
                + 3d * mt * t * t * p2y
                + t * t * t * p3y;
            AppendNormalizedPoint(current, x, y, pathW, pathH);
        }
    }

    private static void AppendNormalizedPoint(List<DocxPolygonPoint> current, double x, double y, long pathW, long pathH)
    {
        if (pathW <= 0 || pathH <= 0)
            return;

        var nx = (float)(x / pathW);
        var ny = (float)(y / pathH);
        nx = Math.Clamp(nx, -0.25f, 1.25f);
        ny = Math.Clamp(ny, -0.25f, 1.25f);

        if (current.Count > 0)
        {
            var last = current[^1];
            if (Math.Abs(last.X - nx) < 0.0001f && Math.Abs(last.Y - ny) < 0.0001f)
                return;
        }

        current.Add(new DocxPolygonPoint(nx, ny));
    }

    private static double EvaluateGuideFormula(string formula, Dictionary<string, double> vars)
    {
        var tokens = formula.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0) return 0;

        if (tokens[0] == "val" && tokens.Length >= 2)
            return ResolveGuideToken(tokens[1], vars);

        if (tokens[0] == "*/" && tokens.Length >= 4)
        {
            var a = ResolveGuideToken(tokens[1], vars);
            var b = ResolveGuideToken(tokens[2], vars);
            var c = ResolveGuideToken(tokens[3], vars);
            return Math.Abs(c) < 0.0001 ? 0 : (a * b / c);
        }

        if (tokens[0] == "+-" && tokens.Length >= 4)
        {
            var a = ResolveGuideToken(tokens[1], vars);
            var b = ResolveGuideToken(tokens[2], vars);
            var c = ResolveGuideToken(tokens[3], vars);
            return a + b - c;
        }

        return tokens.Length == 1 ? ResolveGuideToken(tokens[0], vars) : 0;
    }

    private static double ResolveGuideToken(string token, Dictionary<string, double> vars)
    {
        if (double.TryParse(token, out var num)) return num;
        if (vars.TryGetValue(token, out var value)) return value;
        return 0;
    }

    /// <summary>
    /// Resolves a solidFill element to a PdfColor and alpha value.
    /// </summary>
    private static (PdfColor? Color, float Alpha) ResolveSolidFill(XElement solidFill, Dictionary<string, string>? themeColors)
    {
        PdfColor? fillColor = null;
        float alpha = 1f;

        var srgbClr = solidFill.Element(A + "srgbClr");
        if (srgbClr != null)
        {
            fillColor = PdfColor.FromHex(srgbClr.Attribute("val")?.Value ?? "000000");
            var alphaEl = srgbClr.Element(A + "alpha");
            if (alphaEl != null && int.TryParse(alphaEl.Attribute("val")?.Value, out var a))
                alpha = a / 100000f;
        }

        var schemeClr = solidFill.Element(A + "schemeClr");
        if (schemeClr != null && themeColors != null)
        {
            var schemeVal = schemeClr.Attribute("val")?.Value;
            var themeKey = schemeVal switch
            {
                "tx2" or "dk2" => "dk2",
                "tx1" or "dk1" => "dk1",
                "bg1" or "lt1" => "lt1",
                "bg2" or "lt2" => "lt2",
                "accent1" => "accent1",
                "accent2" => "accent2",
                "accent3" => "accent3",
                "accent4" => "accent4",
                "accent5" => "accent5",
                "accent6" => "accent6",
                _ => schemeVal
            };
            if (themeKey != null && themeColors.TryGetValue(themeKey, out var hex))
            {
                fillColor = PdfColor.FromHex(hex);
                // Per OOXML spec, lumMod/lumOff modify the HSL luminance (L) channel
                // of the source color. Applying the factor/offset linearly to RGB
                // produces a desaturated (gray) result instead of the expected tint.
                var lumModEl = schemeClr.Element(A + "lumMod");
                var lumOffEl = schemeClr.Element(A + "lumOff");
                if (lumModEl != null || lumOffEl != null)
                {
                    var fc = fillColor.Value;
                    RgbToHsl(fc.R, fc.G, fc.B, out var h, out var s, out var l);
                    if (lumModEl != null && int.TryParse(lumModEl.Attribute("val")?.Value, out var lm))
                        l *= (lm / 100000f);
                    if (lumOffEl != null && int.TryParse(lumOffEl.Attribute("val")?.Value, out var lo))
                        l += (lo / 100000f);
                    if (l < 0f) l = 0f; else if (l > 1f) l = 1f;
                    HslToRgb(h, s, l, out var r2, out var g2, out var b2);
                    fillColor = new PdfColor(r2, g2, b2);
                }
            }
            var alphaEl = schemeClr.Element(A + "alpha");
            if (alphaEl != null && int.TryParse(alphaEl.Attribute("val")?.Value, out var a))
                alpha = a / 100000f;
        }

        return (fillColor, alpha);
    }

    private static void RgbToHsl(float r, float g, float b, out float h, out float s, out float l)
    {
        var max = Math.Max(r, Math.Max(g, b));
        var min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2f;
        var d = max - min;
        if (d < 1e-6f)
        {
            h = 0f;
            s = 0f;
            return;
        }
        s = l > 0.5f ? d / (2f - max - min) : d / (max + min);
        if (max == r)
            h = ((g - b) / d + (g < b ? 6f : 0f)) / 6f;
        else if (max == g)
            h = ((b - r) / d + 2f) / 6f;
        else
            h = ((r - g) / d + 4f) / 6f;
    }

    private static void HslToRgb(float h, float s, float l, out float r, out float g, out float b)
    {
        if (s < 1e-6f)
        {
            r = g = b = l;
            return;
        }
        var q = l < 0.5f ? l * (1f + s) : l + s - l * s;
        var p = 2f * l - q;
        r = HueToRgb(p, q, h + 1f / 3f);
        g = HueToRgb(p, q, h);
        b = HueToRgb(p, q, h - 1f / 3f);
    }

    private static float HueToRgb(float p, float q, float t)
    {
        if (t < 0f) t += 1f;
        if (t > 1f) t -= 1f;
        if (t < 1f / 6f) return p + (q - p) * 6f * t;
        if (t < 1f / 2f) return q;
        if (t < 2f / 3f) return p + (q - p) * (2f / 3f - t) * 6f;
        return p;
    }

    /// <summary>
    /// Reads theme colors from theme1.xml.
    /// </summary>
    private static Dictionary<string, string> ReadThemeColors(ZipArchive archive)
    {
        var colors = new Dictionary<string, string>();
        var entry = archive.GetEntry("word/theme/theme1.xml");
        if (entry == null) return colors;

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        var colorScheme = doc.Descendants(A + "clrScheme").FirstOrDefault();
        if (colorScheme == null) return colors;

        foreach (var el in colorScheme.Elements())
        {
            var name = el.Name.LocalName; // dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink
            var srgb = el.Element(A + "srgbClr");
            if (srgb != null)
            {
                colors[name] = srgb.Attribute("val")?.Value ?? "";
            }
            else
            {
                var sysClr = el.Element(A + "sysClr");
                if (sysClr != null)
                    colors[name] = sysClr.Attribute("lastClr")?.Value ?? "000000";
            }
        }

        return colors;
    }
}

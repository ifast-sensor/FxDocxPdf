// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static (Dictionary<string, DocxStyleInfo> Styles, float DefaultLineSpacing, bool DefaultLineSpacingAbsolute, string? DefaultFontName, string? DefaultEastAsiaFontName, Dictionary<string, DocxTableStyleInfo> TableStyles) ReadStyles(ZipArchive archive)
    {
        var styles = new Dictionary<string, DocxStyleInfo>();
        var (majorThemeLatinFont, minorThemeLatinFont, majorThemeEastAsiaFont, minorThemeEastAsiaFont) = ReadThemeFonts(archive);
        var entry = archive.GetEntry("word/styles.xml");
        if (entry == null) return (styles, 0, false, null, null, new Dictionary<string, DocxTableStyleInfo>());

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        // Read docDefaults for baseline paragraph/run properties
        float defaultFontSize = 11f;
        float defaultSpacingAfter = -1;
        float defaultSpacingBefore = 0;
        float defaultLineSpacing = 0;
        bool defaultLineSpacingAbsolute = false;
        string? defaultEastAsiaLang = null;

        var docDefaults = doc.Descendants(W + "docDefaults").FirstOrDefault();
        if (docDefaults != null)
        {
            var rPrDefault = docDefaults.Element(W + "rPrDefault")?.Element(W + "rPr");
            if (rPrDefault != null)
            {
                var sz = rPrDefault.Element(W + "sz")?.Attribute(W + "val")?.Value;
                if (float.TryParse(sz, out var s) && s > 0)
                    defaultFontSize = s / 2f;

                defaultEastAsiaLang = rPrDefault.Element(W + "lang")?.Attribute(W + "eastAsia")?.Value;
            }

            var pPrDefault = docDefaults.Element(W + "pPrDefault")?.Element(W + "pPr");
            if (pPrDefault != null)
            {
                var spacing = pPrDefault.Element(W + "spacing");
                if (spacing != null)
                {
                    if (int.TryParse(spacing.Attribute(W + "before")?.Value, out var sb))
                        defaultSpacingBefore = sb / 20f;
                    if (int.TryParse(spacing.Attribute(W + "after")?.Value, out var sa))
                        defaultSpacingAfter = sa / 20f;
                    if (int.TryParse(spacing.Attribute(W + "line")?.Value, out var sl))
                    {
                        var lineRule = spacing.Attribute(W + "lineRule")?.Value;
                        defaultLineSpacingAbsolute = lineRule == "exact" || lineRule == "atLeast";
                        defaultLineSpacing = defaultLineSpacingAbsolute
                            ? sl / 20f : sl / 240f;
                    }
                }
            }
        }

        var effectiveThemeEastAsiaFont = ResolveThemeEastAsiaFont(defaultEastAsiaLang, majorThemeEastAsiaFont, minorThemeEastAsiaFont);

        // Two-pass style reading: first pass populates all styles, second pass resolves basedOn inheritance
        var styleElements = doc.Descendants(W + "style").ToList();
        var basedOnMap = new Dictionary<string, string>(); // styleId -> basedOn styleId
        string? defaultParagraphStyleId = null;

        // First pass: read all styles without inheritance
        foreach (var style in styleElements)
        {
            var styleId = style.Attribute(W + "styleId")?.Value;
            if (string.IsNullOrEmpty(styleId)) continue;
            var styleType = style.Attribute(W + "type")?.Value;
            var styleName = style.Element(W + "name")?.Attribute(W + "val")?.Value;
            if (styleType == "paragraph"
                && (style.Attribute(W + "default")?.Value == "1"
                    || string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase)))
            {
                defaultParagraphStyleId ??= styleId;
            }

            var basedOn = style.Element(W + "basedOn")?.Attribute(W + "val")?.Value;
            if (!string.IsNullOrEmpty(basedOn))
                basedOnMap[styleId] = basedOn;

            var rPr = style.Element(W + "rPr");
            var pPr = style.Element(W + "pPr");

            // Character styles should not inherit default font size;
            // they should only carry an explicit size if defined.
            float fontSize = styleType == "character" ? 0 : defaultFontSize;
            bool bold = false;
            bool italic = false;
            PdfColor? color = null;
            string alignment = "";
            float spacingBefore = defaultSpacingBefore;
            float spacingAfter = defaultSpacingAfter;
            bool caps = false;
            float styleLineSpacing = 0;
            bool styleLineSpacingAbsolute = false;
            bool styleLineSpacingExact = false;
            bool contextualSpacing = false;
            string? styleFontName = null;
            float styleCharSpacing = 0;
            string? styleVertAlign = null;
            float styleIndentLeft = 0, styleIndentRight = 0, styleIndentFirstLine = 0;
            bool styleHasIndentLeft = false, styleHasIndentRight = false, styleHasIndentFirstLine = false;

            if (rPr != null)
            {
                if (rPr.Element(W + "b") != null) bold = true;
                if (rPr.Element(W + "i") != null) italic = true;
                if (rPr.Element(W + "caps") != null) caps = true;
                var sz = rPr.Element(W + "sz")?.Attribute(W + "val")?.Value;
                if (float.TryParse(sz, out var s) && s > 0)
                    fontSize = s / 2f;
                color = ReadRunColor(rPr);
                var rFonts = rPr.Element(W + "rFonts");
                if (rFonts != null)
                    styleFontName = ResolveFontNameFromRFonts(rFonts, majorThemeLatinFont, minorThemeLatinFont,
                        effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont);
                var spacingEl = rPr.Element(W + "spacing");
                if (spacingEl != null && int.TryParse(spacingEl.Attribute(W + "val")?.Value, out var scs))
                    styleCharSpacing = scs / 20f;
                var vaEl = rPr.Element(W + "vertAlign");
                if (vaEl != null)
                    styleVertAlign = vaEl.Attribute(W + "val")?.Value;
            }

            if (pPr != null)
            {
                var jc = pPr.Element(W + "jc")?.Attribute(W + "val")?.Value;
                if (!string.IsNullOrEmpty(jc))
                    alignment = jc;
                var spacing = pPr.Element(W + "spacing");
                if (spacing != null)
                {
                    if (int.TryParse(spacing.Attribute(W + "before")?.Value, out var sb))
                        spacingBefore = sb / 20f;
                    if (int.TryParse(spacing.Attribute(W + "after")?.Value, out var sa))
                        spacingAfter = sa / 20f;
                    if (int.TryParse(spacing.Attribute(W + "line")?.Value, out var sl))
                    {
                        var lineRule = spacing.Attribute(W + "lineRule")?.Value;
                        styleLineSpacingAbsolute = lineRule == "exact" || lineRule == "atLeast";
                        styleLineSpacingExact = lineRule == "exact";
                        styleLineSpacing = styleLineSpacingAbsolute ? sl / 20f : sl / 240f;
                    }
                }
                if (pPr.Element(W + "contextualSpacing") != null)
                    contextualSpacing = true;

                // Indentation from style
                var styleInd = pPr.Element(W + "ind");
                if (styleInd != null)
                {
                    var leftAttr = styleInd.Attribute(W + "left") ?? styleInd.Attribute(W + "start");
                    if (leftAttr != null && int.TryParse(leftAttr.Value, out var sli))
                    {
                        styleIndentLeft = sli / 20f;
                        styleHasIndentLeft = true;
                    }
                    var rightAttr = styleInd.Attribute(W + "right") ?? styleInd.Attribute(W + "end");
                    if (rightAttr != null && int.TryParse(rightAttr.Value, out var sri))
                    {
                        styleIndentRight = sri / 20f;
                        styleHasIndentRight = true;
                    }
                    var flAttr = styleInd.Attribute(W + "firstLine");
                    if (flAttr != null && int.TryParse(flAttr.Value, out var sfl))
                    {
                        styleIndentFirstLine = sfl / 20f;
                        styleHasIndentFirstLine = true;
                    }
                    var hgAttr = styleInd.Attribute(W + "hanging");
                    if (hgAttr != null && int.TryParse(hgAttr.Value, out var shg))
                    {
                        styleIndentFirstLine = -shg / 20f;
                        styleHasIndentFirstLine = true;
                    }
                }
            }

            // keepNext: determined from pPr element
            var keepNextStyle = pPr?.Element(W + "keepNext") is { } kn &&
                kn.Attribute(W + "val")?.Value is not ("0" or "false");

            // Heading styles get bold by default
            if (styleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) ||
                styleId.StartsWith("heading", StringComparison.Ordinal))
            {
                bold = true;
            }

            styles[styleId] = new DocxStyleInfo(fontSize, bold, italic, color, alignment, spacingBefore, spacingAfter, caps, styleLineSpacing, styleLineSpacingAbsolute, styleLineSpacingExact, contextualSpacing, styleFontName, styleCharSpacing, KeepNext: keepNextStyle, VerticalAlign: styleVertAlign,
                IndentLeft: styleIndentLeft, IndentRight: styleIndentRight, IndentFirstLine: styleIndentFirstLine,
                HasIndentLeft: styleHasIndentLeft, HasIndentRight: styleHasIndentRight, HasIndentFirstLine: styleHasIndentFirstLine);
        }

        // Second pass: resolve basedOn inheritance
        foreach (var style in styleElements)
        {
            var styleId = style.Attribute(W + "styleId")?.Value;
            if (string.IsNullOrEmpty(styleId)) continue;
            if (!basedOnMap.TryGetValue(styleId, out var basedOnId)) continue;
            if (!styles.TryGetValue(basedOnId, out var baseStyle)) continue;
            if (!styles.TryGetValue(styleId, out var current)) continue;

            var rPr = style.Element(W + "rPr");
            var pPr = style.Element(W + "pPr");

            // Merge: base values overridden by explicitly set values
            var fontSize = current.FontSize;
            if (rPr?.Element(W + "sz") == null) fontSize = baseStyle.FontSize;
            var bold = current.Bold || baseStyle.Bold;
            var italic = current.Italic || baseStyle.Italic;
            var caps2 = current.Caps || baseStyle.Caps;
            var color2 = current.Color ?? baseStyle.Color;
            var alignment = !string.IsNullOrEmpty(current.Alignment) ? current.Alignment : baseStyle.Alignment;
            var styleFontName = !string.IsNullOrWhiteSpace(current.FontName) ? current.FontName : baseStyle.FontName;
            var spacingEl = pPr?.Element(W + "spacing");
            var spacingBefore = spacingEl?.Attribute(W + "before") != null ? current.SpacingBefore : baseStyle.SpacingBefore;
            var spacingAfter = spacingEl?.Attribute(W + "after") != null ? current.SpacingAfter : baseStyle.SpacingAfter;
            var lineSpacing3 = spacingEl?.Attribute(W + "line") != null ? current.LineSpacing : baseStyle.LineSpacing;
            var lineSpacingAbsolute3 = spacingEl?.Attribute(W + "line") != null ? current.LineSpacingAbsolute : baseStyle.LineSpacingAbsolute;
            var lineSpacingExact3 = spacingEl?.Attribute(W + "line") != null ? current.LineSpacingExact : baseStyle.LineSpacingExact;
            var contextualSpacing2 = current.ContextualSpacing || baseStyle.ContextualSpacing;
            var charSpacing2 = rPr?.Element(W + "spacing") != null ? current.CharSpacing : baseStyle.CharSpacing;
            // keepNext is inherited from base style if not explicitly set by the derived style
            var keepNext2 = current.KeepNext ||
                (pPr?.Element(W + "keepNext") == null && baseStyle.KeepNext);
            var vertAlign2 = !string.IsNullOrEmpty(current.VerticalAlign) ? current.VerticalAlign : baseStyle.VerticalAlign;

            // Indent: per-attribute fallback to base style
            bool curHasLeft = current.HasIndentLeft;
            bool curHasRight = current.HasIndentRight;
            bool curHasFirstLine = current.HasIndentFirstLine;
            float indLeft2 = curHasLeft ? current.IndentLeft : baseStyle.IndentLeft;
            float indRight2 = curHasRight ? current.IndentRight : baseStyle.IndentRight;
            float indFirst2 = curHasFirstLine ? current.IndentFirstLine : baseStyle.IndentFirstLine;
            bool hasLeft2 = curHasLeft || baseStyle.HasIndentLeft;
            bool hasRight2 = curHasRight || baseStyle.HasIndentRight;
            bool hasFirst2 = curHasFirstLine || baseStyle.HasIndentFirstLine;

            styles[styleId] = new DocxStyleInfo(fontSize, bold, italic, color2, alignment, spacingBefore, spacingAfter, caps2, lineSpacing3, lineSpacingAbsolute3, lineSpacingExact3, contextualSpacing2, styleFontName, charSpacing2, KeepNext: keepNext2, VerticalAlign: vertAlign2,
                IndentLeft: indLeft2, IndentRight: indRight2, IndentFirstLine: indFirst2,
                HasIndentLeft: hasLeft2, HasIndentRight: hasRight2, HasIndentFirstLine: hasFirst2);
        }

        if (!styles.ContainsKey("Normal")
            && defaultParagraphStyleId != null
            && styles.TryGetValue(defaultParagraphStyleId, out var defaultParagraphStyle))
        {
            styles["Normal"] = defaultParagraphStyle;
        }

        // Extract default font name from Normal style or docDefaults
        string? defaultFontName = null;
        string? defaultEastAsiaFontName = null;
        XElement? normalStyleRFonts = null;
        foreach (var style in styleElements)
        {
            var sid = style.Attribute(W + "styleId")?.Value;
            if (sid == "Normal" || style.Attribute(W + "default")?.Value == "1")
            {
                normalStyleRFonts = style.Element(W + "rPr")?.Element(W + "rFonts");
                if (normalStyleRFonts != null && RFontsHasLatinAttr(normalStyleRFonts))
                {
                    defaultFontName = ResolveFontNameFromRFonts(normalStyleRFonts, majorThemeLatinFont, minorThemeLatinFont,
                        effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont);
                    defaultEastAsiaFontName = ResolveFontNameFromRFonts(normalStyleRFonts, majorThemeLatinFont, minorThemeLatinFont,
                        effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont, preferEastAsiaTheme: true);
                }
                break;
            }
        }
        if (defaultFontName == null && docDefaults != null)
        {
            var rFonts = docDefaults.Element(W + "rPrDefault")?.Element(W + "rPr")?.Element(W + "rFonts");
            if (rFonts != null)
            {
                defaultFontName = ResolveFontNameFromRFonts(rFonts, majorThemeLatinFont, minorThemeLatinFont,
                    effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont);
                defaultEastAsiaFontName = ResolveFontNameFromRFonts(rFonts, majorThemeLatinFont, minorThemeLatinFont,
                    effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont, preferEastAsiaTheme: true);
            }
        }
        // Last resort: accept the Normal-style cs/eastAsia fallback (e.g. legacy docs without docDefaults)
        if (defaultFontName == null && normalStyleRFonts != null)
        {
            defaultFontName = ResolveFontNameFromRFonts(normalStyleRFonts, majorThemeLatinFont, minorThemeLatinFont,
                effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont);
            defaultEastAsiaFontName ??= ResolveFontNameFromRFonts(normalStyleRFonts, majorThemeLatinFont, minorThemeLatinFont,
                effectiveThemeEastAsiaFont, effectiveThemeEastAsiaFont, preferEastAsiaTheme: true);
        }
        if (defaultEastAsiaFontName == null)
            defaultEastAsiaFontName = effectiveThemeEastAsiaFont;

        // OOXML default line spacing is single (1.0) when not specified
        if (defaultLineSpacing == 0)
            defaultLineSpacing = 1.0f;

        // Parse table styles
        var tableStyles = new Dictionary<string, DocxTableStyleInfo>();
        foreach (var style in styleElements)
        {
            var styleType = style.Attribute(W + "type")?.Value;
            if (styleType != "table") continue;
            var styleId = style.Attribute(W + "styleId")?.Value;
            if (string.IsNullOrEmpty(styleId)) continue;

            var tblPrStyle = style.Element(W + "tblPr");
            var tblBordersStyle = tblPrStyle?.Element(W + "tblBorders");
            bool hasBorders = false;
            DocxBorderEdge? bTop = null, bBottom = null, bLeft = null, bRight = null, bInsideH = null, bInsideV = null;
            if (tblBordersStyle != null)
            {
                bTop = ReadBorderEdge(tblBordersStyle.Element(W + "top"));
                bBottom = ReadBorderEdge(tblBordersStyle.Element(W + "bottom"));
                bLeft = ReadBorderEdge(tblBordersStyle.Element(W + "left"));
                bRight = ReadBorderEdge(tblBordersStyle.Element(W + "right"));
                bInsideH = ReadBorderEdge(tblBordersStyle.Element(W + "insideH"));
                bInsideV = ReadBorderEdge(tblBordersStyle.Element(W + "insideV"));
                if (bTop != null || bBottom != null || bLeft != null || bRight != null || bInsideH != null || bInsideV != null)
                    hasBorders = true;
            }

            // Paragraph-level spacing from table style pPr
            float paraLineSpacing = -1;
            float paraSpacingAfter = -1;
            var stylePPr = style.Element(W + "pPr");
            if (stylePPr != null)
            {
                var spacingEl = stylePPr.Element(W + "spacing");
                if (spacingEl != null)
                {
                    var lineRule = spacingEl.Attribute(W + "lineRule")?.Value;
                    if (int.TryParse(spacingEl.Attribute(W + "line")?.Value, out var lineVal))
                    {
                        if (lineRule == "exact" || lineRule == "atLeast")
                            paraLineSpacing = lineVal / 20f; // twips to pt
                        else
                            paraLineSpacing = lineVal / 240f; // auto multiplier
                    }
                    if (int.TryParse(spacingEl.Attribute(W + "after")?.Value, out var afterVal))
                        paraSpacingAfter = afterVal / 20f; // twips to pt
                }
            }

            // Cell margins from table style
            float cmTop = -1, cmBottom = -1, cmLeft = -1, cmRight = -1;
            var styleCellMar = tblPrStyle?.Element(W + "tblCellMar");
            if (styleCellMar != null)
            {
                if (int.TryParse(styleCellMar.Element(W + "top")?.Attribute(W + "w")?.Value, out var smt))
                    cmTop = smt / 20f;
                if (int.TryParse(styleCellMar.Element(W + "bottom")?.Attribute(W + "w")?.Value, out var smb))
                    cmBottom = smb / 20f;
                if (int.TryParse(styleCellMar.Element(W + "left")?.Attribute(W + "w")?.Value, out var sml))
                    cmLeft = sml / 20f;
                if (int.TryParse(styleCellMar.Element(W + "right")?.Attribute(W + "w")?.Value, out var smr))
                    cmRight = smr / 20f;
            }

            // Band shading
            PdfColor? band1Horz = null, band2Horz = null;
            DocxBorders? firstRowBorders = null;
            DocxBorders? firstColBorders = null;
            DocxBorders? band1HorzBorders = null;
            DocxBorders? band2HorzBorders = null;
            foreach (var tsp in style.Elements(W + "tblStylePr"))
            {
                var tspType = tsp.Attribute(W + "type")?.Value;
                var tcPr = tsp.Element(W + "tcPr");
                if (tcPr == null) continue;
                var shd = tcPr.Element(W + "shd");
                var fill = shd?.Attribute(W + "fill")?.Value;
                PdfColor? shadingColor = !string.IsNullOrEmpty(fill) && fill != "auto" ? PdfColor.FromHex(fill) : null;

                if (tspType == "band1Horz")
                {
                    if (shadingColor != null) band1Horz = shadingColor;
                    var bBorders = tcPr.Element(W + "tcBorders");
                    if (bBorders != null)
                        band1HorzBorders = new DocxBorders(
                            Top: ReadBorderEdgeAllowNil(bBorders.Element(W + "top")),
                            Bottom: ReadBorderEdgeAllowNil(bBorders.Element(W + "bottom")),
                            Left: ReadBorderEdgeAllowNil(bBorders.Element(W + "left")),
                            Right: ReadBorderEdgeAllowNil(bBorders.Element(W + "right"))
                        );
                }
                else if (tspType == "band2Horz")
                {
                    if (shadingColor != null) band2Horz = shadingColor;
                    var bBorders = tcPr.Element(W + "tcBorders");
                    if (bBorders != null)
                        band2HorzBorders = new DocxBorders(
                            Top: ReadBorderEdgeAllowNil(bBorders.Element(W + "top")),
                            Bottom: ReadBorderEdgeAllowNil(bBorders.Element(W + "bottom")),
                            Left: ReadBorderEdgeAllowNil(bBorders.Element(W + "left")),
                            Right: ReadBorderEdgeAllowNil(bBorders.Element(W + "right"))
                        );
                }
                else if (tspType == "firstRow")
                {
                    var frBorders = tcPr.Element(W + "tcBorders");
                    if (frBorders != null)
                        firstRowBorders = new DocxBorders(
                            Top: ReadBorderEdgeAllowNil(frBorders.Element(W + "top")),
                            Bottom: ReadBorderEdgeAllowNil(frBorders.Element(W + "bottom")),
                            Left: ReadBorderEdgeAllowNil(frBorders.Element(W + "left")),
                            Right: ReadBorderEdgeAllowNil(frBorders.Element(W + "right"))
                        );
                }
                else if (tspType == "firstCol")
                {
                    var fcBorders = tcPr.Element(W + "tcBorders");
                    if (fcBorders != null)
                        firstColBorders = new DocxBorders(
                            Top: ReadBorderEdgeAllowNil(fcBorders.Element(W + "top")),
                            Bottom: ReadBorderEdgeAllowNil(fcBorders.Element(W + "bottom")),
                            Left: ReadBorderEdgeAllowNil(fcBorders.Element(W + "left")),
                            Right: ReadBorderEdgeAllowNil(fcBorders.Element(W + "right"))
                        );
                }
            }

            tableStyles[styleId] = new DocxTableStyleInfo(hasBorders, bTop, bBottom, bLeft, bRight, bInsideH, bInsideV,
                band1Horz, band2Horz, firstRowBorders, firstColBorders, cmTop, cmBottom, cmLeft, cmRight,
                ParagraphSpacingAfter: paraSpacingAfter, ParagraphLineSpacing: paraLineSpacing,
                Band1HorzBorders: band1HorzBorders, Band2HorzBorders: band2HorzBorders);
        }

        return (styles, defaultLineSpacing, defaultLineSpacingAbsolute, defaultFontName, defaultEastAsiaFontName, tableStyles);
    }

    /// <summary>
    /// Reads major/minor Latin and East-Asia script theme fonts from theme1.xml.
    /// </summary>
    private static (string? MajorLatinFont, string? MinorLatinFont, Dictionary<string, string> MajorEastAsiaFonts, Dictionary<string, string> MinorEastAsiaFonts) ReadThemeFonts(ZipArchive archive)
    {
        var entry = archive.GetEntry("word/theme/theme1.xml");
        if (entry == null) return (null, null, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        var fontScheme = doc.Descendants(A + "fontScheme").FirstOrDefault();
        if (fontScheme == null) return (null, null, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));

        var majorLatin = fontScheme.Element(A + "majorFont")?.Element(A + "latin")?.Attribute("typeface")?.Value;
        var minorLatin = fontScheme.Element(A + "minorFont")?.Element(A + "latin")?.Attribute("typeface")?.Value;

        var majorEastAsia = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var minorEastAsia = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        var majorFont = fontScheme.Element(A + "majorFont");
        var minorFont = fontScheme.Element(A + "minorFont");
        if (majorFont != null)
        {
            foreach (var f in majorFont.Elements(A + "font"))
            {
                var script = f.Attribute("script")?.Value;
                var typeface = f.Attribute("typeface")?.Value;
                if (!string.IsNullOrWhiteSpace(script) && !string.IsNullOrWhiteSpace(typeface))
                    majorEastAsia[script] = typeface;
            }
        }
        if (minorFont != null)
        {
            foreach (var f in minorFont.Elements(A + "font"))
            {
                var script = f.Attribute("script")?.Value;
                var typeface = f.Attribute("typeface")?.Value;
                if (!string.IsNullOrWhiteSpace(script) && !string.IsNullOrWhiteSpace(typeface))
                    minorEastAsia[script] = typeface;
            }
        }

        return (string.IsNullOrWhiteSpace(majorLatin) ? null : PdfWriter.MaybeFallbackForMissingFont(majorLatin),
            string.IsNullOrWhiteSpace(minorLatin) ? null : PdfWriter.MaybeFallbackForMissingFont(minorLatin),
            majorEastAsia, minorEastAsia);
    }

    private static bool RFontsHasLatinAttr(XElement rFonts) =>
        rFonts.Attribute(W + "ascii") != null
        || rFonts.Attribute(W + "hAnsi") != null
        || rFonts.Attribute(W + "asciiTheme") != null
        || rFonts.Attribute(W + "hAnsiTheme") != null;

    /// <summary>
    /// Resolves effective font name from w:rFonts, including Latin and EastAsia theme references.
    /// </summary>
    private static string? ResolveFontNameFromRFonts(XElement rFonts, string? majorThemeLatinFont, string? minorThemeLatinFont,
        string? majorThemeEastAsiaFont, string? minorThemeEastAsiaFont, bool preferEastAsiaTheme = false)
    {
        // OOXML rFonts attributes are scoped by script:
        //   ascii / asciiTheme / hAnsi / hAnsiTheme  → Latin / Western text
        //   eastAsia / eastAsiaTheme                 → CJK text
        //   cs / cstheme                             → complex scripts (Arabic, Hebrew, Thai)
        // For Latin runs, w:cs and w:eastAsia must NOT take priority over the Latin theme;
        // doing so causes themed Latin docs (where docDefaults sets cs="Times New Roman" for
        // complex-script fallback while ascii/hAnsiTheme point to Century Gothic) to render
        // body text in Times New Roman instead of the theme's Latin face.

        static string? ResolveThemeToken(string? themeFont,
            string? majorLatin, string? minorLatin, string? majorEa, string? minorEa)
        {
            if (string.IsNullOrWhiteSpace(themeFont)) return null;
            if (themeFont!.EndsWith("EastAsia", StringComparison.OrdinalIgnoreCase))
            {
                if (themeFont.StartsWith("major", StringComparison.OrdinalIgnoreCase))
                    return majorEa ?? majorLatin;
                if (themeFont.StartsWith("minor", StringComparison.OrdinalIgnoreCase))
                    return minorEa ?? minorLatin;
            }
            if (themeFont.StartsWith("major", StringComparison.OrdinalIgnoreCase))
                return majorLatin;
            if (themeFont.StartsWith("minor", StringComparison.OrdinalIgnoreCase))
                return minorLatin;
            return null;
        }

        if (preferEastAsiaTheme)
        {
            var eaExplicit = rFonts.Attribute(W + "eastAsia")?.Value;
            if (!string.IsNullOrWhiteSpace(eaExplicit))
                return eaExplicit;
            var eaThemeResolved = ResolveThemeToken(rFonts.Attribute(W + "eastAsiaTheme")?.Value,
                majorThemeLatinFont, minorThemeLatinFont, majorThemeEastAsiaFont, minorThemeEastAsiaFont);
            if (!string.IsNullOrWhiteSpace(eaThemeResolved))
                return eaThemeResolved;
        }

        // Latin (preferred): explicit ascii/hAnsi → asciiTheme/hAnsiTheme.
        var latinExplicit = rFonts.Attribute(W + "ascii")?.Value
            ?? rFonts.Attribute(W + "hAnsi")?.Value;
        if (!string.IsNullOrWhiteSpace(latinExplicit))
            return latinExplicit;

        var latinThemeResolved = ResolveThemeToken(
            rFonts.Attribute(W + "asciiTheme")?.Value ?? rFonts.Attribute(W + "hAnsiTheme")?.Value,
            majorThemeLatinFont, minorThemeLatinFont, majorThemeEastAsiaFont, minorThemeEastAsiaFont);
        if (!string.IsNullOrWhiteSpace(latinThemeResolved))
            return latinThemeResolved;

        // Final fallbacks: complex-script and East Asian explicit/theme entries.
        // Skip cs/cstheme for Latin runs when the value is a Word "(Body CS)"/"(Heading CS)" placeholder
        // — those are not real installed font names, and using them prevents inheritance from finding the
        // theme's Latin face (e.g. Century Gothic via docDefaults asciiTheme=minorHAnsi).
        var csValue = rFonts.Attribute(W + "cs")?.Value;
        var eaValue = rFonts.Attribute(W + "eastAsia")?.Value;
        var fallbackExplicit = csValue ?? eaValue;
        if (!string.IsNullOrWhiteSpace(fallbackExplicit) && !LooksLikeComplexScriptPlaceholder(fallbackExplicit))
            return fallbackExplicit;

        var fallbackTheme = ResolveThemeToken(
            rFonts.Attribute(W + "cstheme")?.Value ?? rFonts.Attribute(W + "eastAsiaTheme")?.Value,
            majorThemeLatinFont, minorThemeLatinFont, majorThemeEastAsiaFont, minorThemeEastAsiaFont);
        return fallbackTheme;
    }

    private static bool LooksLikeComplexScriptPlaceholder(string? font)
    {
        if (string.IsNullOrWhiteSpace(font)) return false;
        // Word stamps synthetic names like "Times New Roman (Body CS)" / "Calibri (Headings CS)"
        // when a theme's complex-script font is referenced but not yet resolved to an installed face.
        return font!.IndexOf("(Body CS)", StringComparison.OrdinalIgnoreCase) >= 0
            || font.IndexOf("(Headings CS)", StringComparison.OrdinalIgnoreCase) >= 0
            || font.IndexOf("(Heading CS)", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    private static string? ResolveThemeEastAsiaFont(string? eastAsiaLang,
        Dictionary<string, string> majorThemeEastAsiaFonts,
        Dictionary<string, string> minorThemeEastAsiaFonts)
    {
        var script = GetThemeScriptFromEastAsiaLang(eastAsiaLang);
        if (script != null)
        {
            if (minorThemeEastAsiaFonts.TryGetValue(script, out var minor) && !string.IsNullOrWhiteSpace(minor))
                return minor;
            if (majorThemeEastAsiaFonts.TryGetValue(script, out var major) && !string.IsNullOrWhiteSpace(major))
                return major;
        }

        // Fallback to Traditional Chinese first because many zh-TW docs use it.
        if (minorThemeEastAsiaFonts.TryGetValue("Hant", out var hantMinor) && !string.IsNullOrWhiteSpace(hantMinor))
            return hantMinor;
        if (majorThemeEastAsiaFonts.TryGetValue("Hant", out var hantMajor) && !string.IsNullOrWhiteSpace(hantMajor))
            return hantMajor;

        return minorThemeEastAsiaFonts.Values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v))
            ?? majorThemeEastAsiaFonts.Values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v));
    }

    private static string? GetThemeScriptFromEastAsiaLang(string? eastAsiaLang)
    {
        if (string.IsNullOrWhiteSpace(eastAsiaLang)) return null;
        var lang = eastAsiaLang.Trim().ToLowerInvariant();
        if (lang.StartsWith("zh-tw", StringComparison.Ordinal)
            || lang.StartsWith("zh-hk", StringComparison.Ordinal)
            || lang.StartsWith("zh-mo", StringComparison.Ordinal)
            || lang.Contains("hant", StringComparison.Ordinal))
            return "Hant";
        if (lang.StartsWith("zh", StringComparison.Ordinal)
            || lang.Contains("hans", StringComparison.Ordinal))
            return "Hans";
        if (lang.StartsWith("ja", StringComparison.Ordinal))
            return "Jpan";
        if (lang.StartsWith("ko", StringComparison.Ordinal))
            return "Hang";
        return null;
    }
}

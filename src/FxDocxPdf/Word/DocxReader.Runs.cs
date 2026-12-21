// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static DocxBorderEdge? ReadBorderEdge(XElement? el)
    {
        if (el == null) return null;
        var val = el.Attribute(W + "val")?.Value;
        if (string.IsNullOrEmpty(val) || val == "none" || val == "nil") return null;
        // sz is in eighths of a point
        float width = 1f;
        if (int.TryParse(el.Attribute(W + "sz")?.Value, out var sz))
            width = sz / 8f;
        var colorHex = el.Attribute(W + "color")?.Value;
        var color = !string.IsNullOrEmpty(colorHex) && colorHex != "auto"
            ? PdfColor.FromHex(colorHex)
            : new PdfColor(0, 0, 0);
        var space = float.TryParse(el.Attribute(W + "space")?.Value, out var parsedSpace)
            ? parsedSpace
            : 0f;
        return new DocxBorderEdge(Math.Max(0.5f, width), color, space, val);
    }

    /// <summary>Like <see cref="ReadBorderEdge"/> but returns
    /// <see cref="DocxBorderEdge.Nil"/> for explicit val="nil"/"none" so callers
    /// can distinguish "explicitly suppressed" from "not specified".</summary>
    private static DocxBorderEdge? ReadBorderEdgeAllowNil(XElement? el)
    {
        if (el == null) return null;
        var val = el.Attribute(W + "val")?.Value;
        if (val == "none" || val == "nil") return DocxBorderEdge.Nil;
        return ReadBorderEdge(el);
    }

    /// <summary>Layers <paramref name="over"/> on top of <paramref name="under"/>
    /// per OOXML conditional formatting precedence: a non-null edge in
    /// <paramref name="over"/> wins; otherwise the edge from <paramref name="under"/>
    /// is preserved (including <see cref="DocxBorderEdge.Nil"/> sentinels).</summary>
    private static DocxBorders? MergeBorders(DocxBorders? under, DocxBorders? over)
    {
        if (over == null) return under;
        if (under == null) return over;
        return new DocxBorders(
            Top: over.Top ?? under.Top,
            Bottom: over.Bottom ?? under.Bottom,
            Left: over.Left ?? under.Left,
            Right: over.Right ?? under.Right
        );
    }

    private static DocxRun? ReadRun(XElement rElement, bool parentBold, bool parentItalic, float parentFontSize, PdfColor? parentColor, bool parentCaps = false, float parentCharSpacing = 0, string? parentFontName = null, string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null, Dictionary<string, DocxStyleInfo>? styles = null)
    {
        // Textbox content is parsed separately from w:txbxContent paragraphs.
        // Skip host runs that carry textbox payload to avoid duplicate/garbled flow text.
        if (rElement.Descendants(W + "txbxContent").Any())
            return null;

        var rPr = rElement.Element(W + "rPr");
        var bold = parentBold;
        var italic = parentItalic;
        var fontSize = parentFontSize;
        var color = parentColor;
        var caps = parentCaps;
        var underline = false;
        var hasExplicitUnderlineDecl = false;
        var charSpacing = parentCharSpacing;
        var fontName = parentFontName;
        PdfColor? runShading = null;
        float verticalPosition = 0;

        // Resolve character style (rStyle) defaults before reading inline overrides
        string? rStyleVertAlign = null;
        if (rPr != null && styles != null)
        {
            var rStyleId = rPr.Element(W + "rStyle")?.Attribute(W + "val")?.Value;
            if (!string.IsNullOrEmpty(rStyleId) && styles.TryGetValue(rStyleId, out var charStyle))
            {
                if (charStyle.FontSize > 0) fontSize = charStyle.FontSize;
                if (charStyle.Bold) bold = true;
                if (charStyle.Italic) italic = true;
                if (charStyle.Caps) caps = true;
                if (charStyle.Color != null) color = charStyle.Color;
                if (!string.IsNullOrWhiteSpace(charStyle.FontName)) fontName = charStyle.FontName;
                if (charStyle.CharSpacing != 0) charSpacing = charStyle.CharSpacing;
                rStyleVertAlign = charStyle.VerticalAlign;
            }
        }

        if (rPr != null)
        {
            var bEl = rPr.Element(W + "b");
            if (bEl != null)
            {
                var bVal = bEl.Attribute(W + "val")?.Value;
                bold = bVal is not ("0" or "false");
            }
            var iEl = rPr.Element(W + "i");
            if (iEl != null)
            {
                var iVal = iEl.Attribute(W + "val")?.Value;
                italic = iVal is not ("0" or "false");
            }
            var capsEl = rPr.Element(W + "caps");
            if (capsEl != null)
            {
                var capsVal = capsEl.Attribute(W + "val")?.Value;
                caps = capsVal is not ("0" or "false");
            }
            var uEl = rPr.Element(W + "u");
            if (uEl != null)
            {
                hasExplicitUnderlineDecl = true;
                var uVal = uEl.Attribute(W + "val")?.Value;
                if (!string.IsNullOrEmpty(uVal) && uVal != "none")
                    underline = true;
            }
            var sz = rPr.Element(W + "sz")?.Attribute(W + "val")?.Value;
            if (float.TryParse(sz, out var s) && s > 0)
                fontSize = s / 2f; // half-points to points
            var colorEl = rPr.Element(W + "color");
            if (colorEl != null)
            {
                var colorVal = colorEl.Attribute(W + "val")?.Value;
                if (!string.IsNullOrEmpty(colorVal) && colorVal != "auto")
                    color = PdfColor.FromHex(colorVal);
                else
                    color = parentColor; // "auto" resets to paragraph default, overriding character style
            }
            runShading = ReadRunHighlight(rPr.Element(W + "highlight"))
                ?? ReadRunShading(rPr.Element(W + "shd"));
            // Character spacing (w:spacing w:val in twips)
            var spacingEl = rPr.Element(W + "spacing");
            if (spacingEl != null && int.TryParse(spacingEl.Attribute(W + "val")?.Value, out var cs))
                charSpacing = cs / 20f; // twips to points

            fontName = ResolveRunFontName(rPr, parentFontName, defaultLatinFontName, defaultEastAsiaFontName);

            // Vertical position (w:position w:val in half-points)
            var posEl = rPr.Element(W + "position");
            if (posEl != null && float.TryParse(posEl.Attribute(W + "val")?.Value, out var posVal))
                verticalPosition = posVal / 2f; // half-points to points
        }

        // Collect text from <w:t>, <w:tab>, <w:br> elements
        bool isPageBreak = false;
        bool isColumnBreak = false;
        string? footnoteId = null;
        var text = "";
        foreach (var child in rElement.Elements())
        {
            if (child.Name == W + "t")
                text += child.Value;
            else if (child.Name == W + "tab")
                text += "\t";
            else if (child.Name == W + "br")
            {
                var brType = child.Attribute(W + "type")?.Value;
                if (brType == "page")
                    isPageBreak = true;
                else if (brType == "column")
                    isColumnBreak = true;
                else
                    text += "\n";
            }
            else if (child.Name == W + "footnoteReference")
            {
                // Footnote reference mark in the document body
                footnoteId = child.Attribute(W + "id")?.Value;
                if (!string.IsNullOrEmpty(footnoteId))
                    text += footnoteId; // Use id as display number (sequential for normal footnotes)
            }
            else if (child.Name == W + "footnoteRef")
            {
                // Footnote self-reference inside footnote text – skip in body parsing.
                // ReadFootnotes() handles this element separately.
            }
            else if (child.Name == W + "sym")
            {
                var font = child.Attribute(W + "font")?.Value;
                var charHex = child.Attribute(W + "char")?.Value;
                if (int.TryParse(charHex, System.Globalization.NumberStyles.HexNumber,
                    System.Globalization.CultureInfo.InvariantCulture, out var charCode)
                    && charCode <= char.MaxValue)
                {
                    text += font?.Contains("Wingdings", StringComparison.OrdinalIgnoreCase) == true
                        && charCode == 0xF0FC
                            ? "\u2713"
                            : MapBulletChar(((char)charCode).ToString(), font);
                }
            }
        }

        // Handle w:vertAlign for superscript/subscript
        // Inline rPr takes precedence over rStyle-inherited vertAlign
        string? effectiveVertAlign = null;
        if (rPr != null)
        {
            var vertAlignEl = rPr.Element(W + "vertAlign");
            if (vertAlignEl != null)
                effectiveVertAlign = vertAlignEl.Attribute(W + "val")?.Value;
        }
        if (effectiveVertAlign == null) effectiveVertAlign = rStyleVertAlign;
        if (effectiveVertAlign == "superscript")
        {
            verticalPosition = fontSize * 0.33f;
            fontSize *= 2f / 3f;
        }
        else if (effectiveVertAlign == "subscript")
        {
            verticalPosition = -fontSize * 0.2f;
            fontSize *= 2f / 3f;
        }

        if (string.IsNullOrEmpty(text) && !isPageBreak && !isColumnBreak)
            return null;

        if (!string.IsNullOrEmpty(text))
            text = NormalizeRunText(text);

        if (caps && !string.IsNullOrEmpty(text))
            text = text.ToUpperInvariant();

        // Guard against glyph drop: if run contains CJK text but the resolved run font
        // looks like a Latin-only family, use EastAsia default font instead.
        if (!string.IsNullOrEmpty(text)
            && ContainsCjkText(text)
            && !IsKnownEastAsianFont(fontName)
            && !string.IsNullOrWhiteSpace(defaultEastAsiaFontName))
        {
            fontName = defaultEastAsiaFontName;
        }

        // Symmetric guard: w:hint="eastAsia" forces ResolveRunFontName to pick the
        // eastAsia face (e.g. SimSun) even for a pure-Latin run that explicitly
        // names ascii=Arial.  In Word, hint=eastAsia is only meant to disambiguate
        // characters that fall in mixed Unicode ranges — unambiguously Latin text
        // should still render in the ascii font.  Re-prefer the ascii font when
        // the run text contains no CJK characters and an explicit ascii (or hAnsi)
        // attribute is present.
        if (!string.IsNullOrEmpty(text)
            && !ContainsCjkText(text)
            && rPr != null)
        {
            var rFontsLatin = rPr.Element(W + "rFonts");
            var hintLatin = rFontsLatin?.Attribute(W + "hint")?.Value;
            if (string.Equals(hintLatin, "eastAsia", StringComparison.OrdinalIgnoreCase)
                && IsKnownEastAsianFont(fontName))
            {
                var asciiName = rFontsLatin?.Attribute(W + "ascii")?.Value
                               ?? rFontsLatin?.Attribute(W + "hAnsi")?.Value;
                if (!string.IsNullOrWhiteSpace(asciiName) && !IsKnownEastAsianFont(asciiName))
                    fontName = PdfWriter.MaybeFallbackForMissingFont(asciiName);
            }
        }

        // Some documents express weight via the font family itself (e.g. "Montserrat ExtraBold",
        // "Open Sans SemiBold") instead of a <w:b/> element. When FxDocxPdf falls back to its
        // built-in fonts it would otherwise render those runs in regular weight. Detect a bold-ish
        // weight in the family name and promote the run to bold so the visual weight is preserved.
        if (!bold && FontNameImpliesBold(fontName))
            bold = true;
        if (!italic && FontNameImpliesItalic(fontName))
            italic = true;

        // Final guarantee: every run has a non-empty FontName so the PdfWriter font-embedding
        // pipeline can route it through MaybeFallbackForMissingFont (e.g. Avenir → TNR).
        if (string.IsNullOrEmpty(fontName) && !string.IsNullOrEmpty(defaultLatinFontName))
            fontName = PdfWriter.MaybeFallbackForMissingFont(defaultLatinFontName);

        return new DocxRun(text, bold, italic, fontSize, color, isPageBreak, underline, charSpacing, fontName, hasExplicitUnderlineDecl, isColumnBreak, verticalPosition, footnoteId, runShading);
    }

    private static string NormalizeRunText(string text)
    {
        if (text.IndexOfAny(['\u0300', '\u0301', '\u0302', '\u0303', '\u0306', '\u0309', '\u031B', '\u0323']) < 0)
            return text.Normalize(System.Text.NormalizationForm.FormC);

        var normalized = new System.Text.StringBuilder(text.Length);
        foreach (var character in text)
        {
            if (TryComposeVietnameseCharacter(normalized, character))
                continue;
            normalized.Append(character);
        }
        return normalized.ToString().Normalize(System.Text.NormalizationForm.FormC);
    }

    private static bool TryComposeVietnameseCharacter(System.Text.StringBuilder text, char combiningMark)
    {
        if (text.Length == 0)
            return false;

        var previous = text[text.Length - 1];
        var shaped = (previous, combiningMark) switch
        {
            ('a', '\u0306') => 'ă', ('A', '\u0306') => 'Ă',
            ('a', '\u0302') => 'â', ('A', '\u0302') => 'Â',
            ('e', '\u0302') => 'ê', ('E', '\u0302') => 'Ê',
            ('o', '\u0302') => 'ô', ('O', '\u0302') => 'Ô',
            ('o', '\u031B') => 'ơ', ('O', '\u031B') => 'Ơ',
            ('u', '\u031B') => 'ư', ('U', '\u031B') => 'Ư',
            _ => '\0',
        };
        if (shaped != '\0')
        {
            text[text.Length - 1] = shaped;
            return true;
        }

        const string toneMarks = "\u0300\u0301\u0309\u0303\u0323";
        var toneIndex = toneMarks.IndexOf(combiningMark);
        if (toneIndex < 0)
            return false;

        foreach (var compositions in VietnameseToneCompositions)
        {
            if (compositions[0] != previous)
                continue;
            text[text.Length - 1] = compositions[toneIndex + 1];
            return true;
        }
        return false;
    }

    private static PdfColor? ReadRunHighlight(XElement? highlightEl)
    {
        var value = highlightEl?.Attribute(W + "val")?.Value;
        if (string.IsNullOrEmpty(value) || value == "none")
            return null;

        return value switch
        {
            "black" => PdfColor.FromHex("000000"),
            "blue" => PdfColor.FromHex("0000FF"),
            "cyan" => PdfColor.FromHex("00FFFF"),
            "green" => PdfColor.FromHex("00FF00"),
            "magenta" => PdfColor.FromHex("FF00FF"),
            "red" => PdfColor.FromHex("FF0000"),
            "yellow" => PdfColor.FromHex("FFFF00"),
            "white" => PdfColor.FromHex("FFFFFF"),
            "darkBlue" => PdfColor.FromHex("000080"),
            "darkCyan" => PdfColor.FromHex("008080"),
            "darkGreen" => PdfColor.FromHex("008000"),
            "darkMagenta" => PdfColor.FromHex("800080"),
            "darkRed" => PdfColor.FromHex("800000"),
            "darkYellow" => PdfColor.FromHex("808000"),
            "darkGray" => PdfColor.FromHex("808080"),
            "lightGray" => PdfColor.FromHex("C0C0C0"),
            _ => null,
        };
    }

    private static PdfColor? ReadRunShading(XElement? shdEl)
    {
        if (shdEl == null) return null;

        var fill = shdEl.Attribute(W + "fill")?.Value;
        if (string.IsNullOrEmpty(fill) || fill == "auto")
            fill = "FFFFFF";

        var baseColor = PdfColor.FromHex(fill);
        var val = shdEl.Attribute(W + "val")?.Value;
        if (!string.IsNullOrEmpty(val) && val.StartsWith("pct", StringComparison.OrdinalIgnoreCase)
            && int.TryParse(val.Substring(3), out var pct) && pct > 0)
        {
            var amount = Math.Min(100, pct) / 100f;
            return new PdfColor(
                baseColor.R * (1f - amount),
                baseColor.G * (1f - amount),
                baseColor.B * (1f - amount));
        }

        return baseColor;
    }

    private static bool FontNameImpliesBold(string? fontName)
    {
        if (string.IsNullOrEmpty(fontName))
            return false;
        var fn = fontName.ToUpperInvariant();
        // "Bold" covers Bold/ExtraBold/SemiBold/DemiBold/UltraBold; "Black"/"Heavy" are heavier than bold.
        // "Medium" sits between regular and bold; map to bold to better approximate visual weight
        // when only regular/bold weights are available in the fallback font.
        return fn.Contains("BOLD") || fn.Contains("BLACK") || fn.Contains("HEAVY") || fn.Contains("MEDIUM");
    }

    private static bool FontNameImpliesItalic(string? fontName)
    {
        if (string.IsNullOrEmpty(fontName))
            return false;
        var fn = fontName.ToUpperInvariant();
        return fn.Contains("ITALIC") || fn.Contains("OBLIQUE");
    }

    private static string? GetFieldInstructionType(string? instruction)
    {
        if (string.IsNullOrWhiteSpace(instruction))
            return null;

        // Field instructions may include switches, e.g. "PAGE \\* MERGEFORMAT".
        // We only need the first token to determine the field type.
        var normalized = instruction.Trim();
        var firstToken = normalized.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
            .FirstOrDefault();
        if (string.IsNullOrEmpty(firstToken))
            return null;

        firstToken = firstToken.ToUpperInvariant();
        return firstToken is "PAGE" or "NUMPAGES" ? firstToken : null;
    }

    private static bool ContainsCjkText(string text)
    {
        foreach (var ch in text)
        {
            if ((ch >= '\u4E00' && ch <= '\u9FFF')    // CJK Unified Ideographs
                || (ch >= '\u3400' && ch <= '\u4DBF') // CJK Extension A
                || (ch >= '\u3040' && ch <= '\u30FF') // Hiragana / Katakana
                || (ch >= '\uAC00' && ch <= '\uD7AF')) // Hangul syllables
                return true;
        }
        return false;
    }

    private static bool IsKnownEastAsianFont(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName))
            return false;

        var n = fontName.ToLowerInvariant();
        return n.Contains("mingliu")
            || n.Contains("pmingliu")
            || n.Contains("kai")
            || n.Contains("dfkai")
            || n.Contains("bkai")
            || n.Contains("jhenghei")
            || n.Contains("yahei")
            || n.Contains("msjh")
            || n.Contains("msyh")
            || n.Contains("simsun")
            || n.Contains("simhei")
            || n.Contains("黑体")
            || n.Contains("pingfang")
            || n.Contains("heiti")
            || n.Contains("song")
            || n.Contains("宋体")
            || n.Contains("宋體")
            || n.Contains("noto sans cjk")
            || n.Contains("新細明體")
            || n.Contains("新细明体")
            || n.Contains("細明體")
            || n.Contains("细明体")
            || n.Contains("標楷體")
            || n.Contains("标楷体")
            || n.Contains("微軟正黑體")
            || n.Contains("微软正黑体")
            || n.Contains("微軟雅黑")
            || n.Contains("微软雅黑");
    }

    private static string? ResolveRunFontName(XElement rPr, string? parentFontName = null, string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null)
    {
        var rFonts = rPr.Element(W + "rFonts");
        if (rFonts == null)
            return parentFontName;

        // For CJK runs, eastAsia should win (Word commonly sets hint=eastAsia).
        var hint = rFonts.Attribute(W + "hint")?.Value;
        if (string.Equals(hint, "eastAsia", StringComparison.OrdinalIgnoreCase))
        {
            var eastHint = rFonts.Attribute(W + "eastAsia")?.Value;
            if (!string.IsNullOrWhiteSpace(eastHint))
                return eastHint;

            var eastTheme = rFonts.Attribute(W + "eastAsiaTheme")?.Value;
            if (!string.IsNullOrWhiteSpace(eastTheme))
                return defaultEastAsiaFontName ?? parentFontName ?? defaultLatinFontName;
        }

        // Prefer Latin (ascii/hAnsi) explicit fonts over eastAsia.  CJK characters
        // will still be rendered with the correct East Asian font via PdfWriter's
        // per-character font slot assignment fallback.
        var explicitFont = rFonts.Attribute(W + "ascii")?.Value
            ?? rFonts.Attribute(W + "hAnsi")?.Value
            ?? rFonts.Attribute(W + "eastAsia")?.Value
            ?? rFonts.Attribute(W + "cs")?.Value;
        if (!string.IsNullOrWhiteSpace(explicitFont))
            return PdfWriter.MaybeFallbackForMissingFont(explicitFont);

        var hasLatinTheme = !string.IsNullOrWhiteSpace(rFonts.Attribute(W + "asciiTheme")?.Value)
            || !string.IsNullOrWhiteSpace(rFonts.Attribute(W + "hAnsiTheme")?.Value)
            || !string.IsNullOrWhiteSpace(rFonts.Attribute(W + "cstheme")?.Value);

        var hasEastAsiaTheme = !string.IsNullOrWhiteSpace(rFonts.Attribute(W + "eastAsiaTheme")?.Value)
            || (string.Equals(rFonts.Attribute(W + "asciiTheme")?.Value, "minorEastAsia", StringComparison.OrdinalIgnoreCase)
                || string.Equals(rFonts.Attribute(W + "asciiTheme")?.Value, "majorEastAsia", StringComparison.OrdinalIgnoreCase))
            || (string.Equals(rFonts.Attribute(W + "hAnsiTheme")?.Value, "minorEastAsia", StringComparison.OrdinalIgnoreCase)
                || string.Equals(rFonts.Attribute(W + "hAnsiTheme")?.Value, "majorEastAsia", StringComparison.OrdinalIgnoreCase));

        // Prefer Latin theme when available — this sets the preferred font hint
        // for the text block.  CJK codepoints that aren't covered by the Latin
        // font will fall through to the system CJK font via PdfWriter's fallback.
        if (hasLatinTheme)
            return PdfWriter.MaybeFallbackForMissingFont(defaultLatinFontName ?? parentFontName ?? defaultEastAsiaFontName);

        if (hasEastAsiaTheme)
            return PdfWriter.MaybeFallbackForMissingFont(defaultEastAsiaFontName ?? parentFontName ?? defaultLatinFontName);

        return PdfWriter.MaybeFallbackForMissingFont(parentFontName);
    }

    private static PdfColor? ReadRunColor(XElement rPr)
    {
        var colorEl = rPr.Element(W + "color");
        if (colorEl == null) return null;
        var val = colorEl.Attribute(W + "val")?.Value;
        if (string.IsNullOrEmpty(val) || val == "auto") return null;
        return PdfColor.FromHex(val);
    }
}

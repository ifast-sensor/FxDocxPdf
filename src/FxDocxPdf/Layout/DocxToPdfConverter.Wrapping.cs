// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Word wrapping ───────────────────────────────────────────────────

    private static string ExpandTabs(string text, float fontSize, List<DocxTabStop>? tabStops = null, bool useCalibriWidths = true, float currentXOffset = 0f)
    {
        if (!text.Contains('\t'))
            return text;

        // If tab stops define dot leaders, use them
        if (tabStops is { Count: > 0 })
        {
            var sb = new System.Text.StringBuilder();
            var segments = text.Split('\t');
            for (var i = 0; i < segments.Length; i++)
            {
                sb.Append(segments[i]);

                if (i < segments.Length - 1)
                {
                    // Find the next tab stop beyond current text width
                    var currentLineWidth = currentXOffset + EstimateTextWidth(sb.ToString(), fontSize);
                    DocxTabStop? matchedStop = null;
                    foreach (var ts in tabStops)
                    {
                        if (ts.Position > currentLineWidth)
                        {
                            matchedStop = ts;
                            break;
                        }
                    }

                    if (matchedStop != null)
                    {
                        var leaderChar = matchedStop.Leader switch
                        {
                            "dot" => '.',
                            "hyphen" => '-',
                            "underscore" => '_',
                            _ => ' '
                        };
                        // Use Calibri-equivalent scale so the dot count matches
                        // LibreOffice output (Calibri dots are narrower than Helvetica).
                        // The rendered line is compressed via Tz to fit the tab position.
                        var leaderCharWidth = GetTabLeaderCharWidth(leaderChar, fontSize, ContainsCjk(text));
                        // For right/center-aligned tab stops the text after the tab is
                        // pushed back from the stop, so the leader fill must reserve
                        // room for it. For left-aligned tab stops (the default) the
                        // text after the tab starts AT the stop, so the gap is just
                        // tabPos - currentX (no remaining-text subtraction).
                        var remainingTextWidth = (matchedStop.Alignment == "right" || matchedStop.Alignment == "center")
                            ? EstimateTextWidth(i + 1 < segments.Length ? segments[i + 1] : string.Empty, fontSize)
                            : 0f;
                        if (matchedStop.Alignment == "center")
                            remainingTextWidth /= 2f;
                        var gapWidth = matchedStop.Position - currentLineWidth - remainingTextWidth;
                        var fillCount = Math.Max(1, (int)(gapWidth / leaderCharWidth));
                        sb.Append(leaderChar, fillCount);
                    }
                    else
                    {
                        // No matching tab stop; use default spacing
                        sb.Append(' ', 4);
                    }
                }
            }
            return sb.ToString();
        }

        var defaultTabStopPt = s_defaultTabStopPt > 0 ? s_defaultTabStopPt : 36f;
        var spaceWidth = fontSize * GetWrapCharWidth(' ', useCalibriWidths) / 1000f;
        var sb2 = new System.Text.StringBuilder();
        float currentWidth = 0;
        foreach (var ch in text)
        {
            if (ch == '\t')
            {
                var nextStop = (float)(Math.Floor(currentWidth / defaultTabStopPt) + 1) * defaultTabStopPt;
                var gapWidth = Math.Max(spaceWidth, nextStop - currentWidth);
                var spaces = Math.Max(1, (int)Math.Ceiling(gapWidth / spaceWidth));
                sb2.Append(' ', spaces);
                currentWidth += spaces * spaceWidth;
            }
            else
            {
                sb2.Append(ch);
                currentWidth += fontSize * GetWrapCharWidth(ch, useCalibriWidths) / 1000f;
            }
        }
        return sb2.ToString();
    }

    private static float GetTabLeaderCharWidth(char leaderChar, float fontSize, bool cjkContext)
    {
        if (cjkContext && leaderChar == '.')
            return fontSize * 500f / 1000f;

        return fontSize * GetHelveticaCharWidth(leaderChar) / 1000f * 0.725f;
    }

    private static bool IsLargeCjkTitle(DocxParagraph paragraph)
    {
        if (!string.Equals(paragraph.StyleId, "Title", StringComparison.OrdinalIgnoreCase))
            return false;

        foreach (var run in paragraph.Runs)
        {
            if ((run.FontSize > 0 ? run.FontSize : paragraph.FontSize) >= 30f && ContainsCjk(run.Text))
                return true;
        }
        return false;
    }

    private static float GetHeadingBaselineOffset(DocxParagraph paragraph, string? fontName, bool bold)
    {
        if (!bold || string.IsNullOrEmpty(fontName)
            || !fontName.Contains("Calibri", StringComparison.OrdinalIgnoreCase))
            return 0f;

        return paragraph.StyleId is "Heading1" or "Heading2" ? 1.6f : 0f;
    }

    private static bool ContainsCjk(string text)
    {
        foreach (var ch in text)
        {
            if (ch >= '\u2E80' && !char.IsHighSurrogate(ch) && !char.IsLowSurrogate(ch))
                return true;
        }
        return false;
    }

    private static List<string> WordWrap(string text, float firstLineWidth, float subsequentWidth, float fontSize, List<DocxTabStop>? tabStops = null, bool bold = false, float charSpacing = 0, bool useCalibriWidths = true)
    {
        if (string.IsNullOrEmpty(text))
            return [""];

        // When tab stops exceed available width, extend effective line width
        // A purely *leading* tab is a first-line indent (handled positionally by
        // the caller in the simple/multi-format paths) — it should NOT extend
        // the wrap width or the rest of the paragraph would be forced onto a
        // single line. Only treat embedded/trailing tabs as "tab-aligned" content
        // that Word doesn't wrap.
        bool hasDefaultTabs = (tabStops is null or { Count: 0 }) && text.TrimStart('\t').Contains('\t');
        if (tabStops is { Count: > 0 })
        {
            var maxTabPos = tabStops.Max(ts => ts.Position);
            // Scale up to account for Calibri-scaled dot expansion: ExpandTabs
            // produces more dots (for text extraction matching), and those dots
            // render wider in Helvetica. Prevent WordWrap from splitting.
            var expandedWidth = tabStops.Any(ts => ts.Leader is "dot" or "hyphen" or "underscore")
                ? maxTabPos / 0.725f
                : maxTabPos;
            firstLineWidth = Math.Max(firstLineWidth, expandedWidth);
            subsequentWidth = Math.Max(subsequentWidth, expandedWidth);
        }

        text = ExpandTabs(text, fontSize, tabStops, useCalibriWidths);

        // For default tab expansion (no explicit tabStops), extend line width
        // to prevent wrapping of tab-aligned content (Word doesn't wrap these)
        if (hasDefaultTabs)
        {
            var expandedWidth = EstimateWrapTextWidth(text, fontSize, bold, charSpacing, useCalibriWidths);
            firstLineWidth = Math.Max(firstLineWidth, expandedWidth);
            subsequentWidth = Math.Max(subsequentWidth, expandedWidth);
        }

        var lines = new List<string>();
        var paragraphLines = text.Split('\n');

        foreach (var pLine in paragraphLines)
        {
            if (string.IsNullOrEmpty(pLine))
            {
                lines.Add("");
                continue;
            }

            // Preserve leading spaces (e.g., code indentation in <w:br/>-separated blocks)
            var trimmedLine = pLine.TrimStart(' ');
            var leadingSpaceCount = pLine.Length - trimmedLine.Length;
            var words = trimmedLine.Split(' ');
            var currentLine = leadingSpaceCount > 0 ? new string(' ', leadingSpaceCount) : "";
            var maxWidth = lines.Count == 0 ? firstLineWidth : subsequentWidth;

            foreach (var word in words)
            {
                if (currentLine.Length == 0)
                {
                    currentLine = word;
                }
                else if (EstimateWrapTextWidth(currentLine + " " + word, fontSize, bold, charSpacing, useCalibriWidths) <= maxWidth)
                {
                    currentLine += " " + word;
                }
                else
                {
                    var wrapped = false;
                    var wordHasCjk = false;
                    foreach (var wc in word)
                    {
                        if (GetWrapCharWidth(wc, useCalibriWidths) == 1000 && wc >= '\u2E80')
                        {
                            wordHasCjk = true;
                            break;
                        }
                    }

                    if (wordHasCjk && currentLine.Length > 0)
                    {
                        var fillBreak = 0;
                        for (var fi = 1; fi <= word.Length; fi++)
                        {
                            var cand = currentLine + " " + word[..fi];
                            if (EstimateWrapTextWidth(cand, fontSize, bold, charSpacing, useCalibriWidths) > maxWidth)
                                break;
                            var prevCh = word[fi - 1];
                            var nextCh = fi < word.Length ? word[fi] : '\0';
                            if ((GetWrapCharWidth(prevCh, useCalibriWidths) == 1000 ||
                                 (nextCh != '\0' && GetWrapCharWidth(nextCh, useCalibriWidths) == 1000))
                                && (nextCh == '\0' || !IsNoStartChar(nextCh))
                                && !IsNoEndChar(prevCh))
                            {
                                fillBreak = fi;
                            }
                        }
                        if (fillBreak > 0)
                        {
                            lines.Add(currentLine + " " + word[..fillBreak]);
                            currentLine = word[fillBreak..];
                            maxWidth = subsequentWidth;
                            wrapped = true;
                        }
                    }

                    // Try breaking the word at hyphens before wrapping to the next line
                    if (!wrapped && word.Contains('-'))
                    {
                        var parts = word.Split('-');
                        for (var pi = parts.Length - 1; pi >= 1; pi--)
                        {
                            var prefix = string.Join("-", parts.Take(pi)) + "-";
                            var candidate = currentLine.Length > 0 ? currentLine + " " + prefix : prefix;
                            if (EstimateWrapTextWidth(candidate, fontSize, bold, charSpacing, useCalibriWidths) <= maxWidth)
                            {
                                lines.Add(candidate);
                                currentLine = string.Join("-", parts.Skip(pi));
                                maxWidth = subsequentWidth;
                                wrapped = true;
                                break;
                            }
                        }
                    }
                    // When the next word starts with a CJK character and the whole word
                    // doesn't fit, fill the current line with as many leading CJK
                    // characters from that word as possible before breaking. This matches
                    // Word's character-by-character CJK line-breaking (CJK chars are each
                    // individually breakable; they don't need a space boundary).
                    if (!wrapped && currentLine.Length > 0 && word.Length > 0
                        && GetWrapCharWidth(word[0], useCalibriWidths) == 1000)
                    {
                        var fillBreak = 0;
                        for (var fi = 1; fi <= word.Length; fi++)
                        {
                            var cand = currentLine + " " + word[..fi];
                            if (EstimateWrapTextWidth(cand, fontSize, bold, charSpacing, useCalibriWidths) > maxWidth)
                                break;
                            var prevCh = word[fi - 1];
                            var nextCh = fi < word.Length ? word[fi] : '\0';
                            // Only mark a valid break point at a CJK boundary, respecting kinsoku
                            if ((GetWrapCharWidth(prevCh, useCalibriWidths) == 1000 ||
                                 (nextCh != '\0' && GetWrapCharWidth(nextCh, useCalibriWidths) == 1000))
                                && (nextCh == '\0' || !IsNoStartChar(nextCh))
                                && !IsNoEndChar(prevCh))
                            {
                                fillBreak = fi;
                            }
                        }
                        if (fillBreak > 0)
                        {
                            lines.Add(currentLine + " " + word[..fillBreak]);
                            currentLine = word[fillBreak..];
                            maxWidth = subsequentWidth;
                            wrapped = true;
                        }
                    }
                    if (!wrapped)
                    {
                        lines.Add(currentLine);
                        currentLine = word;
                        maxWidth = subsequentWidth;
                    }
                }

                // Break oversized words only at CJK character boundaries
                while (EstimateWrapTextWidth(currentLine, fontSize, bold, charSpacing, useCalibriWidths) > maxWidth && currentLine.Length > 1)
                {
                    // Find the latest CJK or hyphen break point that fits, respecting kinsoku rules
                    var breakAt = -1;
                    for (var ci = 1; ci < currentLine.Length; ci++)
                    {
                        if (EstimateWrapTextWidth(currentLine[..ci], fontSize, bold, charSpacing, useCalibriWidths) > maxWidth)
                            break;
                        // Allow breaking before or after a CJK character
                        if (GetWrapCharWidth(currentLine[ci], useCalibriWidths) == 1000 || GetWrapCharWidth(currentLine[ci - 1], useCalibriWidths) == 1000)
                        {
                            // Kinsoku: don't break before closing/trailing punctuation
                            // (no-start) or after opening/leading punctuation (no-end).
                            if (!IsNoStartChar(currentLine[ci]) && !IsNoEndChar(currentLine[ci - 1]))
                                breakAt = ci;
                        }
                        // Allow breaking after a hyphen (e.g. "020-88888888" → "020-" + "88888888")
                        else if (currentLine[ci - 1] == '-' && ci > 1)
                        {
                            breakAt = ci;
                        }
                    }
                    if (breakAt <= 0) break; // No break point found
                    lines.Add(currentLine[..breakAt]);
                    currentLine = currentLine[breakAt..];
                    maxWidth = subsequentWidth;
                }
            }

            if (currentLine.Length > 0)
                lines.Add(currentLine);
        }

        if (lines.Count == 0)
            lines.Add("");

        return lines;
    }

    /// <summary>
    /// Computes a dynamic wrap-width scale for justified numbered paragraphs.
    /// Heuristics are based on first-line length and punctuation density.
    /// </summary>
    private static float GetDynamicNumberedWrapScale(DocxParagraph paragraph)
    {
        const float baseScale = 0.982f;
        var text = string.Concat(paragraph.Runs.Select(r => r.Text));
        if (string.IsNullOrWhiteSpace(text))
            return baseScale;

        var normalized = text.Replace("\r", "").Trim();
        var firstLine = normalized.Split('\n')[0];
        var firstLineLen = firstLine.Length;
        var totalLen = normalized.Length;

        // Focus on punctuation that tends to produce earlier wraps in reference output.
        var punctCount = normalized.Count(c => c == ',' || c == ';' || c == ':' || c == '/');
        var punctDensity = (float)punctCount / Math.Max(1, totalLen);

        var scale = baseScale;

        if (firstLineLen >= 95)
            scale -= 0.004f;
        if (totalLen >= 140)
            scale -= 0.003f;
        if (punctCount >= 3 && punctDensity >= 0.02f)
            scale -= 0.003f;

        // Keep the adjustment bounded to avoid regressions in other numbered paragraphs.
        return Math.Clamp(scale, 0.972f, 0.986f);
    }

    /// <summary>
    /// Estimates text width using the appropriate font metrics for word-wrap layout.
    /// Uses Calibri widths for Calibri-based documents, Helvetica widths otherwise.
    /// </summary>
    /// <summary>
    /// Returns the ascent offset to apply when a paragraph is placed at the top
    /// of a grid cell with snapToGrid active.  Word centres the glyph within
    /// the cell, so the baseline distance from the cell top is
    /// (lineHeight - glyphHeight)/2 + ascent.  CJK glyphs have ascent ≈ 0.86×fs
    /// and descent ≈ 0.14×fs (per typical East Asian metrics); for non-CJK
    /// fonts we keep the legacy approximation that treats the glyph as fully
    /// above the baseline.
    /// </summary>
    private static float GetGridAscentOffset(float lineHeight, float fontSize, string? fontName)
    {
        if (fontName != null && IsTallCjkFont(fontName))
        {
            // KaiTi/SimSun-family CJK fonts: ascent ≈ 0.86×fs, descent ≈ 0.14×fs.
            // Centred glyph baseline sits at (cellHeight - glyphHeight)/2 + ascent
            // below the cell top.  Other CJK fonts (DFKai-SB, PMingLiU, etc.) have
            // tighter built-in metrics where Word's baseline placement matches the
            // legacy (lineHeight + fontSize)/2 formula.
            return (lineHeight - fontSize) / 2f + fontSize * 0.86f;
        }
        return (lineHeight + fontSize) / 2f;
    }

    private static bool IsTallCjkFont(string fontName)
    {
        return fontName.Contains("KaiTi", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("SimSun", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("SimHei", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("NSimSun", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("FangSong", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("DengXian", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Microsoft YaHei", StringComparison.OrdinalIgnoreCase)
            // Native Chinese aliases for the same families (DOCX often stores the
            // localized name rather than the Latin transliteration).
            || fontName.Contains("宋体", StringComparison.Ordinal)
            || fontName.Contains("黑体", StringComparison.Ordinal)
            || fontName.Contains("楷体", StringComparison.Ordinal)
            || fontName.Contains("仿宋", StringComparison.Ordinal)
            || fontName.Contains("等线", StringComparison.Ordinal)
            || fontName.Contains("微软雅黑", StringComparison.Ordinal);
    }

    /// <summary>
    /// Applies the paragraph's line spacing rule to a font-derived line height.
    /// <c>w:lineRule="atLeast"</c> sets a minimum rather than a fixed height: Word grows
    /// the line to fit the text and only <c>"exact"</c> clamps it.  Honouring a small
    /// <c>w:line</c> as a fixed height collapses every line onto the previous one.
    /// </summary>
    private static float ApplyLineSpacingRule(DocxParagraph para, float naturalLineHeight)
    {
        if (!para.LineSpacingAbsolute || para.LineSpacing <= 0)
            return naturalLineHeight;

        return para.LineSpacingExact
            ? para.LineSpacing
            : Math.Max(para.LineSpacing, naturalLineHeight);
    }

    /// <summary>
    /// Returns the line spacing multiple for a paragraph, falling back to
    /// <paramref name="fallback"/> when <c>LineSpacing</c> holds an absolute height in
    /// points (lineRule="exact"/"atLeast") rather than a multiple of single spacing.
    /// </summary>
    private static float GetLineSpacingMultiple(DocxParagraph para, float fallback)
        => para.LineSpacingAbsolute || para.LineSpacing <= 0 ? fallback : para.LineSpacing;

    /// <summary>
    /// Returns the font metrics factor used for line height calculation.
    /// Serif fonts like Times New Roman have smaller ascent/descent ratios and need a lower factor.
    /// </summary>
    private static float GetFontMetricsFactor(string? fontName)
    {
        // Fall back to the document-level default font name only when it would change
        // the answer (Avenir/AvenirNext via theme minorHAnsi) and the paragraph/run
        // does not specify one explicitly. Themed templates often leave the body
        // paragraph and runs without rFonts, relying on docDefaults; without this
        // fallback the line-height factor stays at 1.17 (Helvetica-ish) and body
        // text accumulates ~0.5px drift per line vs LibreOffice's 1.15 substitute.
        if (string.IsNullOrEmpty(fontName)
            && s_defaultFontName != null
            && s_defaultFontName.Contains("Avenir", StringComparison.OrdinalIgnoreCase))
        {
            return FontMetricsFactorAvenir;
        }
        if (string.IsNullOrEmpty(fontName)
            && s_defaultFontName != null
            && s_defaultFontName.Contains("Franklin Gothic", StringComparison.OrdinalIgnoreCase))
        {
            return FontMetricsFactorFranklinGothic;
        }
        if (fontName != null &&
            (fontName.Contains("Times", StringComparison.OrdinalIgnoreCase) ||
             fontName.Contains("Georgia", StringComparison.OrdinalIgnoreCase)))
            return FontMetricsFactorTimesNewRoman;
        if (fontName != null && fontName.Contains("Avenir", StringComparison.OrdinalIgnoreCase))
            return FontMetricsFactorAvenir;
        if (fontName != null && fontName.Contains("Franklin Gothic", StringComparison.OrdinalIgnoreCase))
            return FontMetricsFactorFranklinGothic;
        if (fontName != null && IsTaiwanKaiFont(fontName))
            return 1.40f;
        return FontMetricsFactor;
    }

    private static float GetCellFirstLineAscentRatio(string? fontName)
    {
        // Returns the ratio of usWinAscent/unitsPerEm for fonts used as the first
        // paragraph of a table cell. LibreOffice places the first cell baseline at
        // rowTop - cellPadding - spacingBefore - fontSize * ascentRatio, using the
        // font's real OS/2 ascent metric rather than the nominal font size.
        // Measured from LibreOffice reference PDFs for each font.
        // Franklin Gothic Book: usWinAscent/unitsPerEm ≈ 1.152 (Class News template).
        if (fontName != null && fontName.Contains("Franklin Gothic Book", StringComparison.OrdinalIgnoreCase))
            return 1.152f;
        // Franklin Gothic Demi: usWinAscent/unitsPerEm ≈ 1.011 (Class News masthead).
        if (fontName != null && fontName.Contains("Franklin Gothic Demi", StringComparison.OrdinalIgnoreCase))
            return 1.011f;
        // Also match theme-resolved Franklin Gothic names (FGB used as minorHAnsi).
        if (string.IsNullOrEmpty(fontName)
            && s_defaultFontName != null
            && s_defaultFontName.Contains("Franklin Gothic Book", StringComparison.OrdinalIgnoreCase))
            return 1.152f;
        if (string.IsNullOrEmpty(fontName)
            && s_defaultFontName != null
            && s_defaultFontName.Contains("Franklin Gothic Demi", StringComparison.OrdinalIgnoreCase))
            return 1.011f;
        return 1.0f;
    }

    private static bool IsTaiwanKaiFont(string? fontName)
    {
        if (string.IsNullOrEmpty(fontName)) return false;
        return fontName.Contains("DFKai", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("標楷體", StringComparison.Ordinal)
            || fontName.Contains("標楷体", StringComparison.Ordinal);
    }

    /// <summary>
    /// Returns the font-aware ascent ratio used to offset the FIRST line of a page
    /// from the top margin (visual glyph top → baseline).  Helvetica/Calibri/Arial use
    /// the legacy 1.075 (matches Helvetica's natural ascent over its em).  Serif fonts
    /// like Times New Roman / Georgia have a smaller visual top-to-baseline distance:
    /// measured against the Word reference PDF for "Template for MSc Thesis.docx"
    /// (TNR Bold 14pt, top margin 36pt, first line bbox y0=36.57 ≈ topMargin),
    /// the effective ratio is ~0.80 at 1.0x line-spacing.  Without this, every line
    /// of TNR body text sits ~3.85pt lower than Word's placement, accumulating
    /// throughout the page.
    ///
    /// At higher line-spacing (e.g., 1.5x w:line=360 lineRule=auto in the same
    /// thesis docx) Word places the first-line baseline LOWER within the first
    /// slot — empirically the glyph-top sits ~1.9pt below the top margin for 14pt
    /// text and ~3.2pt below for 24pt headings, both consistent with a ratio of
    /// ~0.935 instead of 0.80.  We bump the ratio when lineSpacingMul &gt; 1.4.
    /// </summary>
    private static float GetTopOfPageAscentRatio(string? fontName, float lineSpacingMul = 1.0f)
    {
        var name = fontName;
        if (string.IsNullOrEmpty(name)) name = s_defaultFontName;
        if (!string.IsNullOrEmpty(name) &&
            (name!.Contains("Times", StringComparison.OrdinalIgnoreCase) ||
             name.Contains("Georgia", StringComparison.OrdinalIgnoreCase)))
        {
            return lineSpacingMul > 1.4f ? 0.935f : 0.80f;
        }
        return AscentRatio;
    }

    /// <summary>
    /// Helper: resolves the effective lineSpacing multiplier for a paragraph,
    /// preferring the paragraph value, falling back to the document option, and
    /// finally to 1.0.  Returns 0 when the paragraph uses an absolute line height
    /// (lineRule=exact/atLeast) so callers can opt out of multiplier-based logic.
    /// </summary>
    private static float ResolveLineSpacingMul(DocxParagraph paragraph, LayoutSettings options)
    {
        if (paragraph.LineSpacingAbsolute) return 0f;
        var mul = paragraph.LineSpacing > 0 ? paragraph.LineSpacing : options.LineSpacing;
        return mul > 0 ? mul : 1.0f;
    }

    /// <summary>
    /// Returns true when the font name is a well-known CJK (East Asian) font family.
    /// </summary>
    private static bool IsCjkFont(string fontName)
    {
        return fontName.Contains("SimSun", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("SimHei", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("NSimSun", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("FangSong", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("KaiTi", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("MingLiU", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("PMingLiU", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("MS Gothic", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("MS Mincho", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Meiryo", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Malgun", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Batang", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Gulim", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("DengXian", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Microsoft YaHei", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Microsoft JhengHei", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Yu Gothic", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Yu Mincho", StringComparison.OrdinalIgnoreCase)
            // Native Chinese aliases for the same families.
            || fontName.Contains("宋体", StringComparison.Ordinal)
            || fontName.Contains("黑体", StringComparison.Ordinal)
            || fontName.Contains("楷体", StringComparison.Ordinal)
            || fontName.Contains("仿宋", StringComparison.Ordinal)
            || fontName.Contains("等线", StringComparison.Ordinal)
            || fontName.Contains("微软雅黑", StringComparison.Ordinal)
            || fontName.Contains("微软正黑体", StringComparison.Ordinal)
            || fontName.Contains("标楷体", StringComparison.Ordinal);
    }

    /// <summary>
    /// Returns true when the style is a Table of Contents style (TOC1–TOC9).
    /// </summary>
    private static bool IsTocStyle(string? styleId)
    {
        return styleId != null && styleId.Length == 4
            && styleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase)
            && char.IsDigit(styleId[3]);
    }

    /// <summary>
    /// Returns true when the font is a serif family whose Latin glyphs are
    /// noticeably narrower than Helvetica (used for width reduction tuning).
    /// </summary>
    private static bool IsSerifFont(string? fontName)
    {
        if (fontName == null) return false;
        return fontName.Contains("Times", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Georgia", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Cambria", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Palatino", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Garamond", StringComparison.OrdinalIgnoreCase);
    }

    private static bool ShouldUsePreferredFontWidthsForWrap(string? fontName, bool useCalibriWidths)
    {
        return !useCalibriWidths
            && fontName?.Contains("Cambria", StringComparison.OrdinalIgnoreCase) == true;
    }

    /// <summary>
    /// When using Helvetica fallback, applies a kerning/hinting reduction since
    /// Helvetica is wider than most actual document fonts (Times New Roman, PMingLiU, etc.).
    /// </summary>
    private static float EstimateWrapTextWidth(string text, float fontSize, bool bold = false, float charSpacing = 0, bool useCalibriWidths = true)
    {
        if (!string.IsNullOrWhiteSpace(s_preferredWrapFontName)
            && PdfWriter.TryMeasurePreferredFontWidth(s_preferredWrapFontName, text, fontSize, bold, italic: false, charSpacing, out var preferredWidth))
            return preferredWidth;
        if (s_overrideWidths != null && !useCalibriWidths)
            return EstimateOverrideTextWidth(text, fontSize, bold, charSpacing);
        if (useCalibriWidths)
            return EstimateCalibrTextWidth(text, fontSize, bold, charSpacing);
        var rawWidth = EstimateTextWidth(text, fontSize, charSpacing);
        // Bold text in serif fonts (e.g. Times New Roman) is typically ~5% wider
        // than regular weight. Without this, bold keywords fits too easily on a
        // line, causing fewer word-wrap breaks than the reference document.
        // Skip the inflation for wide sans-serif fonts (Franklin Gothic Demi,
        // Montserrat, etc.) - those are already heavy weights whose bold variant
        // is only marginally wider; over-inflating forces spurious wraps when
        // the text would actually fit (e.g. "ready to list?" headings).
        bool hasCjkPre = false;
        foreach (var c in text) if (c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c)) { hasCjkPre = true; break; }
        if (bold && !(s_wideSansSerifFont && !hasCjkPre)) rawWidth *= 1.10f;
        // Helvetica Latin metrics are wider than common CJK-Latin fonts
        // (PMingLiU, SimSun, etc.) which use narrower Latin glyphs.
        // Reduce the Latin portion to better match actual document font wrapping.
        // Must match the unit calculation in EstimateTextWidth (CJK-context spaces = 500).
        bool hasCjk = false;
        foreach (var c in text) if (c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c)) { hasCjk = true; break; }
        float latinUnits = 0;
        float totalUnits = 0;
        for (int i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            if (char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                latinUnits += 500;
                totalUnits += 500;
                i++;
                continue;
            }
            var w = GetHelveticaCharWidth(ch);
            var actual = (hasCjk && ch == ' ') ? 500 : w;
            totalUnits += actual;
            // Exclude CJK fullwidth glyphs and auto-inserted thin spaces (\u2009)
            // from the Latin fraction. Thin spaces are inter-script spacing that
            // doesn't shrink under CJK font Latin-glyph reduction.
            if (!(w == 1000 && ch >= '\u2E80') && ch != '\u2009')
                latinUnits += actual;
        }
        if (latinUnits > 0 && totalUnits > 0)
        {
            var latinFraction = latinUnits / totalUnits;
            // CJK fonts (PMingLiU, SimSun) use much narrower Latin glyphs than
            // Helvetica → 27% reduction (uppercase Latin glyphs in SimSun are
            // typically 500/1000 vs Helvetica's 667-722/1000). Serif fonts
            // (Times New Roman, Georgia) have noticeably narrower Latin glyphs → 10%.
            // Other non-Calibri sans-serif fonts are closer → 8%.
            var serifReduction = s_serifFont ? 0.10f : 0.08f;
            // Wide sans-serif fonts (Franklin Gothic, Montserrat) have Latin glyphs
            // close to Helvetica width; use a small reduction so WordWrap doesn't
            // over-pack lines (which would trigger Tz compression at render time).
            // Apply this for bold weights too: Franklin Gothic Demi Bold is only
            // marginally wider than Demi, so the regular 5% bold reduction works.
            if (s_wideSansSerifFont && !hasCjk)
                serifReduction = 0.04f;
            var reductionFactor = s_taiwanKaiFont ? 0f : (hasCjk ? 0.27f : (bold && !s_wideSansSerifFont ? 0.05f : serifReduction));
            rawWidth *= 1f - latinFraction * reductionFactor;
        }
        return rawWidth;
    }
}

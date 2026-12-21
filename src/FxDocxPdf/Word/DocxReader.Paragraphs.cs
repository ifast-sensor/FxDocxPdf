// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    /// <summary>
    /// Splits a VML style attribute (semicolon-separated name:value pairs) into a
    /// case-insensitive dictionary.
    /// </summary>
    private static Dictionary<string, string> ParseVmlStyle(string? style)
    {
        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(style))
            return values;

        foreach (var declaration in style.Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            var separator = declaration.IndexOf(':');
            if (separator <= 0)
                continue;
            values[declaration[..separator].Trim()] = declaration[(separator + 1)..].Trim();
        }
        return values;
    }

    /// <summary>
    /// Returns the named VML style value in points when it carries a pt suffix, otherwise 0.
    /// </summary>
    private static float ParseVmlPointLength(Dictionary<string, string> style, string name)
    {
        if (!style.TryGetValue(name, out var value) || !value.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
            return 0;
        return float.TryParse(value[..^2], System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out var points) ? points : 0;
    }

    /// <summary>
    /// Reads a single w:p element into a DocxParagraph: resolved paragraph and run properties,
    /// numbering, inline and anchored images, behindDoc anchor shapes (including wpg groups)
    /// and floating text boxes.
    /// </summary>
    private static DocxParagraph? ReadParagraph(XElement pElement, Dictionary<string, DocxStyleInfo> styles,
        Dictionary<string, DocxNumberingDef> numbering, Dictionary<string, string> relationships, ZipArchive archive,
        Dictionary<string, string>? themeColors = null, string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null)
    {
        var runs = new List<DocxRun>();
        var images = new List<DocxImage>();
        var shapes = new List<DocxShape>();

        // Read paragraph properties
        var pPr = pElement.Element(W + "pPr");
        var alignment = "left";
        float spacingBefore = -1;
        float spacingAfter = -1;
        bool spacingAfterExplicit = false;
        bool spacingBeforeExplicit = false;
        float lineSpacing = 0;
        bool lineSpacingAbsolute = false;
        bool lineSpacingExact = false;
        float indentLeft = 0;
        float indentRight = 0;
        float indentFirstLine = 0;
        bool paraHasIndentLeft = false;
        bool paraHasIndentRight = false;
        bool paraHasIndentFirstLine = false;
        // Numbering-level indent captured separately so it can be applied as the
        // lowest-priority fallback (paragraph > style > numbering per OOXML cascade).
        float numLevelIndentLeft = 0;
        float numLevelIndentFirstLine = 0;
        // True when pPr/ind explicitly sets left/start/hanging numerically at the
        // paragraph level (i.e., the user positioned this paragraph rather than
        // inheriting from numbering/style). Word's auto-numbering "suff=tab" only
        // advances body text to the next tab stop when the paragraph does NOT
        // override numbering's indent — explicit ind disables that auto-tab.
        bool paraHasExplicitListIndent = false;
        bool isBulletList = false;
        bool isNumberedList = false;
        bool pageBreakBefore = false;
        bool pageBreakAfter = false;
        bool hasLastRenderedPageBreak = false;
        bool snapToGrid = true;
        int listLevel = 0;
        string? listText = null;
        bool listTextBold = false;
        string? listFontName = null;
        string? listNumFmt = null;
        string listSuff = "tab";
        float? listTabStop = null;
        string? styleId = null;
        bool bold = false;
        bool italic = false;
        bool caps = false;
        float fontSize = 0;
        PdfColor? color = null;
        PdfColor? paragraphShading = null;
        List<DocxTabStop>? tabStops = null;
        DocxBorders? borders = null;
        float charSpacing = 0;
        int firstLineChars = 0;
        bool firstLineCharsExplicit = false;
        bool paragraphMarkUnderline = false;
        string? paragraphMarkFontName = null;
        bool hasExplicitAlignment = false;

        if (pPr != null)
        {
            // Style reference
            styleId = pPr.Element(W + "pStyle")?.Attribute(W + "val")?.Value;

            // Alignment
            var jc = pPr.Element(W + "jc")?.Attribute(W + "val")?.Value;
            if (!string.IsNullOrEmpty(jc))
            {
                alignment = jc;
                hasExplicitAlignment = true;
            }

            // framePr with xAlign overrides alignment (legacy positioned text frame)
            var framePrXAlign = pPr.Element(W + "framePr")?.Attribute(W + "xAlign")?.Value;
            if (!string.IsNullOrEmpty(framePrXAlign))
            {
                alignment = framePrXAlign; // "center", "right", etc.
                hasExplicitAlignment = true;
            }

            // Spacing (in twips: 1/20 of a point)
            var spacing = pPr.Element(W + "spacing");
            if (spacing != null)
            {
                if (int.TryParse(spacing.Attribute(W + "before")?.Value, out var sb))
                {
                    spacingBefore = sb / 20f;
                    spacingBeforeExplicit = true;
                }
                if (int.TryParse(spacing.Attribute(W + "after")?.Value, out var sa))
                {
                    spacingAfter = sa / 20f;
                    spacingAfterExplicit = true;
                }
                if (int.TryParse(spacing.Attribute(W + "line")?.Value, out var sl))
                {
                    var lineRule = spacing.Attribute(W + "lineRule")?.Value;
                    lineSpacingAbsolute = lineRule == "exact" || lineRule == "atLeast";
                    lineSpacingExact = lineRule == "exact";
                    lineSpacing = lineSpacingAbsolute
                        ? sl / 20f   // absolute value in points
                        : sl / 240f; // multiplier (auto: 240 = single spacing)
                }
            }

            // Indentation (in twips); w:start/w:end are bidi-aware equivalents of w:left/w:right
            // Per OOXML 17.3.1.12: w:leftChars overrides w:left; presence of either marks indent as paragraph-set.
            var ind = pPr.Element(W + "ind");
            if (ind != null)
            {
                var leftCharsAttr = ind.Attribute(W + "leftChars") ?? ind.Attribute(W + "startChars");
                var leftAttr = ind.Attribute(W + "left") ?? ind.Attribute(W + "start");
                int leftCharsVal = 0;
                bool hasLeftCharsNonZero = leftCharsAttr != null
                    && int.TryParse(leftCharsAttr.Value, out leftCharsVal)
                    && leftCharsVal != 0;
                int leftTwips = 0;
                bool hasLeftTwips = leftAttr != null && int.TryParse(leftAttr.Value, out leftTwips);
                if (hasLeftTwips)
                {
                    // When both w:left and w:leftChars are present, Word uses the
                    // cached explicit twip value (w:left). Word recalculates leftChars
                    // on save, so the explicit twip measurement is what was last laid out.
                    indentLeft = leftTwips / 20f;
                    paraHasIndentLeft = true;
                    paraHasExplicitListIndent = true;
                }
                else if (hasLeftCharsNonZero)
                {
                    // leftChars=N (non-zero) means N/100 East-Asian character widths.
                    indentLeft = (leftCharsVal / 100f) * 11f;
                    paraHasIndentLeft = true;
                }
                // leftChars="0" alone (no numeric left attribute) does NOT lock the
                // indent. Per OOXML 17.3.1.12, leftChars only suppresses chars-based
                // indent; the numerical left value continues to inherit from style
                // and (as final fallback) from numbering.
                var rightCharsAttr = ind.Attribute(W + "rightChars") ?? ind.Attribute(W + "endChars");
                var rightAttr = ind.Attribute(W + "right") ?? ind.Attribute(W + "end");
                int rightCharsVal = 0;
                bool hasRightCharsNonZero = rightCharsAttr != null
                    && int.TryParse(rightCharsAttr.Value, out rightCharsVal)
                    && rightCharsVal != 0;
                if (hasRightCharsNonZero)
                {
                    indentRight = (rightCharsVal / 100f) * 11f;
                    paraHasIndentRight = true;
                }
                else if (rightAttr != null && int.TryParse(rightAttr.Value, out var ir))
                {
                    indentRight = ir / 20f;
                    paraHasIndentRight = true;
                }
                // rightChars="0" alone: see comment for leftChars="0" above.
                var flAttr = ind.Attribute(W + "firstLine");
                if (flAttr != null && int.TryParse(flAttr.Value, out var fl))
                {
                    indentFirstLine = fl / 20f;
                    paraHasIndentFirstLine = true;
                }
                var hgAttr = ind.Attribute(W + "hanging");
                if (hgAttr != null && int.TryParse(hgAttr.Value, out var hg))
                {
                    indentFirstLine = -hg / 20f;
                    paraHasIndentFirstLine = true;
                    paraHasExplicitListIndent = true;
                }
                var flcAttr = ind.Attribute(W + "firstLineChars");
                if (flcAttr != null && int.TryParse(flcAttr.Value, out var flc))
                {
                    firstLineChars = flc;
                    firstLineCharsExplicit = true;
                }
            }

            // Page break before (respect w:val="false" / w:val="0" to disable)
            var pbBefore = pPr.Element(W + "pageBreakBefore");
            if (pbBefore != null)
            {
                var pbVal = pbBefore.Attribute(W + "val")?.Value;
                if (pbVal is null or not ("0" or "false"))
                    pageBreakBefore = true;
            }

            // Snap to grid (defaults to true; false opts out of document grid)
            if (pPr.Element(W + "snapToGrid")?.Attribute(W + "val")?.Value == "0")
                snapToGrid = false;

            // Numbering (lists)
            var numPr = pPr.Element(W + "numPr");
            if (numPr != null)
            {
                var numId = numPr.Element(W + "numId")?.Attribute(W + "val")?.Value;
                var ilvl = numPr.Element(W + "ilvl")?.Attribute(W + "val")?.Value;
                listLevel = int.TryParse(ilvl, out var lv) ? lv : 0;

                if (!string.IsNullOrEmpty(numId) && numId != "0" && numbering.TryGetValue(numId, out var numDef))
                {
                    if (numDef.Format == "bullet")
                    {
                        isBulletList = true;
                        var lvlDef2 = numDef.Levels.FirstOrDefault(l => l.Ilvl == listLevel) ?? numDef.Levels.FirstOrDefault();
                        listText = MapBulletChar(lvlDef2?.LvlText, lvlDef2?.FontName);
                        listFontName = lvlDef2?.FontName;
                    }
                    else
                    {
                        isNumberedList = true;
                        listText = numDef.FormatListText(listLevel);
                    }

                    // Capture numbering level indentation; apply later as the LOWEST
                    // priority fallback (paragraph > style > numbering per OOXML cascade)
                    var lvlDef = numDef.Levels.FirstOrDefault(l => l.Ilvl == listLevel) ?? numDef.Levels.FirstOrDefault();
                    if (lvlDef != null)
                    {
                        if (lvlDef.Bold) listTextBold = true;
                        if (lvlDef.IndentLeft > 0) numLevelIndentLeft = lvlDef.IndentLeft;
                        if (lvlDef.Hanging > 0) numLevelIndentFirstLine = -lvlDef.Hanging;
                        listNumFmt = lvlDef.NumFmt;
                        listSuff = lvlDef.Suff;
                        listTabStop = lvlDef.TabStop;
                    }
                }
            }

            // Detect list paragraphs by style name (when numPr is on the style, not the paragraph)
            if (!isBulletList && !isNumberedList && !string.IsNullOrEmpty(styleId))
            {
                if (styleId.StartsWith("ListBullet", StringComparison.OrdinalIgnoreCase))
                {
                    isBulletList = true;
                    listText = "\u2022";
                }
                else if (styleId.StartsWith("ListNumber", StringComparison.OrdinalIgnoreCase))
                {
                    isNumberedList = true;
                    listText = "1."; // placeholder; proper counter would require style-level numPr resolution
                }
            }

            // Paragraph shading
            var pShd = pPr.Element(W + "shd");
            if (pShd != null)
            {
                var pFill = pShd.Attribute(W + "fill")?.Value;
                if (!string.IsNullOrEmpty(pFill) && pFill != "auto")
                    paragraphShading = PdfColor.FromHex(pFill);
            }

            // Paragraph borders
            var pBdr = pPr.Element(W + "pBdr");
            if (pBdr != null)
            {
                borders = new DocxBorders(
                    Top: ReadBorderEdge(pBdr.Element(W + "top")),
                    Bottom: ReadBorderEdge(pBdr.Element(W + "bottom")),
                    Left: ReadBorderEdge(pBdr.Element(W + "left")),
                    Right: ReadBorderEdge(pBdr.Element(W + "right"))
                );
            }

            // Tab stops
            var tabsEl = pPr.Element(W + "tabs");
            if (tabsEl != null)
            {
                tabStops = tabsEl.Elements(W + "tab")
                    .Select(t => new DocxTabStop(
                        float.TryParse(t.Attribute(W + "pos")?.Value, out var pos) ? pos / 20f : 0f,
                        t.Attribute(W + "val")?.Value ?? "left",
                        t.Attribute(W + "leader")?.Value ?? "none"))
                    .OrderBy(t => t.Position)
                    .ToList();
            }

            // Paragraph-level run properties (pPr > rPr is for the paragraph mark character,
            // NOT default run formatting; only read font size and charSpacing from it)
            var rPr = pPr.Element(W + "rPr");
            if (rPr != null)
            {
                var sz = rPr.Element(W + "sz")?.Attribute(W + "val")?.Value;
                if (float.TryParse(sz, out var s))
                    fontSize = s / 2f; // half-points to points
                // Paragraph-level character spacing
                var spacingEl2 = rPr.Element(W + "spacing");
                if (spacingEl2 != null && int.TryParse(spacingEl2.Attribute(W + "val")?.Value, out var pcs))
                    charSpacing = pcs / 20f;
                // Paragraph mark underline
                var pMarkU = rPr.Element(W + "u");
                if (pMarkU != null)
                {
                    var pMarkUVal = pMarkU.Attribute(W + "val")?.Value;
                    if (!string.IsNullOrEmpty(pMarkUVal) && pMarkUVal != "none")
                        paragraphMarkUnderline = true;
                }
                // Paragraph mark font name (used for empty paragraph line height)
                var pMarkRFonts = rPr.Element(W + "rFonts");
                if (pMarkRFonts != null)
                {
                    var pMarkFont = pMarkRFonts.Attribute(W + "ascii")?.Value
                                 ?? pMarkRFonts.Attribute(W + "hAnsi")?.Value;
                    if (!string.IsNullOrEmpty(pMarkFont))
                        paragraphMarkFontName = pMarkFont;
                }
            }
        }

        // Apply style defaults (fall back to Normal style if no explicit style)
        var effectiveStyleId = !string.IsNullOrEmpty(styleId) ? styleId : "Normal";
        bool contextualSpacing = false;
        string? paragraphFontName = null;
        bool styleProvidedIndentLeft = false;
        float styleIndentFirstLineForListLabel = 0;
        if (styles.TryGetValue(effectiveStyleId, out var styleInfo))
        {
            if (fontSize == 0) fontSize = styleInfo.FontSize;
            if (!bold) bold = styleInfo.Bold;
            if (!italic) italic = styleInfo.Italic;
            if (!caps) caps = styleInfo.Caps;
            if (color == null) color = styleInfo.Color;
            if (!hasExplicitAlignment && !string.IsNullOrEmpty(styleInfo.Alignment))
                alignment = styleInfo.Alignment;
            if (spacingBefore < 0)
            {
                spacingBefore = styleInfo.SpacingBefore;
                // Treat as explicit when inherited from a non-Normal pStyle —
                // i.e., the document author chose a custom paragraph style
                // (e.g., TableHeading) that defines its own spacing-before.
                // Inherited Normal/docDefault spacing-before stays non-explicit
                // so it can be suppressed at the top of a table cell to match
                // LibreOffice/Word collapse behaviour.
                if (styleInfo.SpacingBefore > 0
                    && !string.IsNullOrEmpty(styleId)
                    && !string.Equals(styleId, "Normal", StringComparison.OrdinalIgnoreCase))
                {
                    spacingBeforeExplicit = true;
                }
            }
            if (spacingAfter < 0) spacingAfter = styleInfo.SpacingAfter;
            if (lineSpacing == 0 && styleInfo.LineSpacing > 0)
            {
                lineSpacing = styleInfo.LineSpacing;
                lineSpacingAbsolute = styleInfo.LineSpacingAbsolute;
                lineSpacingExact = styleInfo.LineSpacingExact;
            }
            contextualSpacing = styleInfo.ContextualSpacing;
            paragraphFontName = styleInfo.FontName;
            if (charSpacing == 0) charSpacing = styleInfo.CharSpacing;

            // Inherit indents per-attribute from style if paragraph didn't set them
            if (!paraHasIndentLeft && styleInfo.HasIndentLeft) { indentLeft = styleInfo.IndentLeft; styleProvidedIndentLeft = true; }
            if (!paraHasIndentRight && styleInfo.HasIndentRight) indentRight = styleInfo.IndentRight;
            if (!paraHasIndentFirstLine && styleInfo.HasIndentFirstLine)
            {
                indentFirstLine = styleInfo.IndentFirstLine;
                styleIndentFirstLineForListLabel = styleInfo.IndentFirstLine;
            }
        }
        // Numbering-level indent. Per OOXML 17.9.3, when a paragraph references a
        // numbering definition (numPr), the numbering's ind overrides any ind
        // inherited from the paragraph's style; only ind set directly on the
        // paragraph overrides numbering. For non-numbered paragraphs, numbering
        // ind is the lowest-priority fallback (only when neither paragraph nor
        // style set the value). Verified against MS Word output for CCU_article
        // TOC3-styled "4.7" entry whose numbering supplies ind left=739
        // hanging=538 and style supplies ind left=141 only — Word renders the
        // label hanging at the numbering's left/hanging slot, not the style's
        // narrow left=141.
        bool paragraphIsNumbered = numLevelIndentLeft > 0 || numLevelIndentFirstLine != 0;
        if (paragraphIsNumbered && !paraHasIndentLeft && numLevelIndentLeft > 0)
            indentLeft = numLevelIndentLeft;
        else if (!paraHasIndentLeft && indentLeft == 0 && numLevelIndentLeft > 0)
            indentLeft = numLevelIndentLeft;
        if (paragraphIsNumbered && !paraHasIndentFirstLine && numLevelIndentFirstLine != 0)
            indentFirstLine = numLevelIndentFirstLine;
        else if (!paraHasIndentFirstLine && indentFirstLine == 0 && numLevelIndentFirstLine != 0
            && !styleProvidedIndentLeft)
            indentFirstLine = numLevelIndentFirstLine;
        // Paragraph mark font overrides style font for line height calculation
        if (!string.IsNullOrEmpty(paragraphMarkFontName))
            paragraphFontName = paragraphMarkFontName;
        // Paragraph-level contextualSpacing overrides style
        if (pPr?.Element(W + "contextualSpacing") != null)
            contextualSpacing = true;
        // keepNext: paragraph-level pPr overrides style; absence of pPr element means use style default
        bool keepNext = styles.TryGetValue(effectiveStyleId, out var kni) && kni.KeepNext;
        if (pPr?.Element(W + "keepNext") is { } knEl)
            keepNext = knEl.Attribute(W + "val")?.Value is not ("0" or "false");
        // Heuristic: a top-level CJK-numbered heading paragraph (e.g. "一、", "（一）") with
        // an explicit spacing-before is structurally a section heading. Word/LibreOffice
        // typically keep such headings with the next body paragraph; if there isn't room
        // for the heading + at least 2 lines of follow-up content, the heading is pushed
        // to the next page. Mark these as keep-with-next so DocxToPdfConverter applies
        // its existing widow/orphan logic.
        if (!keepNext && isNumberedList && listLevel == 0 && spacingBefore > 0
            && listNumFmt is "taiwaneseCountingThousand" or "taiwaneseCounting"
                or "ideographTraditional" or "chineseCounting" or "chineseCountingThousand"
                or "japaneseCounting")
        {
            keepNext = true;
        }
        // autoSpaceDE: auto spacing between Latin text and East Asian text (default true per OOXML)
        bool autoSpaceDE = true;
        if (pPr?.Element(W + "autoSpaceDE")?.Attribute(W + "val")?.Value is "0" or "false")
            autoSpaceDE = false;
        // autoSpaceDN: auto spacing between numbers and East Asian text (default true per OOXML)
        bool autoSpaceDN = true;
        if (pPr?.Element(W + "autoSpaceDN")?.Attribute(W + "val")?.Value is "0" or "false")
            autoSpaceDN = false;
        if (spacingBefore < 0) spacingBefore = 0;
        if (spacingAfter < 0) spacingAfter = 0;

        // Convert character-based first-line indent now that fontSize is resolved
        if (firstLineChars != 0 && indentFirstLine == 0)
        {
            var charSize = fontSize > 0 ? fontSize : 10.5f;
            indentFirstLine = firstLineChars / 100f * charSize;
        }
        // Explicit w:firstLineChars="0" on the paragraph suppresses any inherited
        // POSITIVE first-line indent (from style); it does NOT zero out a hanging
        // indent (negative firstLine) inherited from numbering. Word's cascade
        // treats firstLineChars as the East-Asian recomputation of the chars-based
        // positive indent, but the auto-numbering hanging continues to apply
        // (verified against MS Word output for CJK ListParagraph paragraphs that
        // use <w:ind w:firstLineChars="0"/> with a numbering hanging — the label
        // still hangs at the left margin and the body sits at the indent left).
        // Explicit w:firstLineChars="0" on the paragraph suppresses any inherited
        // POSITIVE first-line indent (from style); it does NOT zero out a hanging
        // indent (negative firstLine) inherited from numbering. Word's cascade
        // treats firstLineChars as the East-Asian recomputation of the chars-based
        // positive indent, but the auto-numbering hanging continues to apply
        // (verified against MS Word output for CJK ListParagraph paragraphs that
        // use <w:ind w:firstLineChars="0"/> with a numbering hanging — the label
        // still hangs at the left margin and the body sits at the indent left).
        if (firstLineCharsExplicit && firstLineChars == 0 && !paraHasIndentFirstLine
            && indentFirstLine > 0)
        {
            // Restore numbering hanging (negative) if any; otherwise zero.
            indentFirstLine = numLevelIndentFirstLine < 0 ? numLevelIndentFirstLine : 0;
            paraHasIndentFirstLine = true;
        }

        // Read runs (with field code tracking)
        int fieldDepth = 0;
        bool inFieldInstr = false; // between begin and separate
        string currentFieldInstr = ""; // accumulated field instruction text
        bool fieldResultEmitted = false; // whether a PAGE/NUMPAGES placeholder was emitted between separate and end
        bool pendingMidParaBreak = false; // page break found with no content runs before it
        foreach (var child in UnwrapSdt(pElement.Elements()))
        {
            if (child.Name == W + "r")
            {
                // Track field codes
                var fldChar = child.Element(W + "fldChar");
                if (fldChar != null)
                {
                    var fldType = fldChar.Attribute(W + "fldCharType")?.Value;
                    if (fldType == "begin") { fieldDepth++; inFieldInstr = true; currentFieldInstr = ""; fieldResultEmitted = false; continue; }
                    if (fldType == "separate") { inFieldInstr = false; fieldResultEmitted = false; continue; }
                    if (fldType == "end")
                    {
                        if (!fieldResultEmitted && fieldDepth > 0)
                            EmitPageFieldPlaceholder(currentFieldInstr, runs, bold, italic, fontSize, color);
                        fieldDepth--;
                        if (fieldDepth <= 0) { fieldDepth = 0; inFieldInstr = false; }
                        currentFieldInstr = "";
                        continue;
                    }
                }
                if (child.Element(W + "instrText") != null)
                {
                    if (inFieldInstr)
                        currentFieldInstr += child.Element(W + "instrText")!.Value;
                    continue;
                }
                // For PAGE/NUMPAGES fields, emit placeholder instead of skipping
                if (fieldDepth > 0 && !inFieldInstr)
                {
                    var fieldType = GetFieldInstructionType(currentFieldInstr);
                    if (fieldType == "PAGE" || fieldType == "NUMPAGES")
                    {
                        var rPr = child.Element(W + "rPr");
                        var fBold = bold; var fItalic = italic; var fSize = fontSize; var fColor = color;
                        if (rPr != null)
                        {
                            if (rPr.Element(W + "b") != null) fBold = true;
                            var sz = rPr.Element(W + "sz")?.Attribute(W + "val")?.Value;
                            if (float.TryParse(sz, out var s) && s > 0) fSize = s / 2f;
                        }
                        EmitPageFieldPlaceholder(currentFieldInstr, runs, fBold, fItalic, fSize, fColor);
                        fieldResultEmitted = true;
                        continue;
                    }
                }

                // Detect lastRenderedPageBreak: Word's hint that a page break occurred
                // at this position in the last rendering pass.  Only honour it when the
                // marker appears before any visible content in the paragraph (i.e. a
                // paragraph-level page break, not a mid-paragraph line break).
                if (!hasLastRenderedPageBreak && runs.Count == 0 && images.Count == 0
                    && child.Element(W + "lastRenderedPageBreak") != null)
                {
                    hasLastRenderedPageBreak = true;
                }

                var run = ReadRun(child, bold, italic, fontSize, color, caps, charSpacing, paragraphFontName, defaultLatinFontName, defaultEastAsiaFontName, styles);
                if (run != null)
                {
                    if (run.IsPageBreak)
                    {
                        if (runs.Count == 0 && images.Count == 0)
                            pendingMidParaBreak = true; // defer: might become pageBreakBefore
                        else
                            pageBreakAfter = true;
                    }
                    else
                        runs.Add(run);
                }

                // Process each drawing owned by this run independently. Drawings owned by
                // nested text box runs are parsed with their containing paragraphs.
                foreach (var runDrawing in child.Descendants(W + "drawing")
                             .Where(candidate => ReferenceEquals(
                                 candidate.Ancestors(W + "r").FirstOrDefault(), child)))
                {
                    if (!runDrawing.Descendants(W + "txbxContent").Any())
                    {
                        var container = runDrawing.Element(WP + "inline") ?? runDrawing.Element(WP + "anchor");
                        var image = ReadImage(container, relationships, archive);
                        if (image != null)
                            images.Add(image);

                        // Check for anchor shapes (filled rectangles without image blip)
                        shapes.AddRange(ReadAnchorShapes(runDrawing, themeColors));
                    }
                    else if (runDrawing.Element(WP + "anchor")?.Element(A + "graphic")
                                 ?.Element(A + "graphicData")?.Element(WPG + "wgp") != null)
                    {
                        // A wpg group keeps its child fills even when one child carries a
                        // text box: the floating text box path skips fill extraction for
                        // groups (anchorHasGroupShape), so the group shapes are read here.
                        shapes.AddRange(ReadAnchorShapes(runDrawing, themeColors));
                    }
                }
            }
            else if (child.Name == W + "fldSimple")
            {
                // Page numbers depend on the final layout. Reuse the same markers as complex fields.
                var instruction = child.Attribute(W + "instr")?.Value ?? string.Empty;
                EmitPageFieldPlaceholder(instruction, runs, bold, italic, fontSize, color);
            }
            else if (child.Name == W + "hyperlink")
            {
                var relationshipId = child.Attribute(R + "id")?.Value;
                var anchor = child.Attribute(W + "anchor")?.Value;
                string? link = null;
                if (!string.IsNullOrWhiteSpace(relationshipId))
                    relationships.TryGetValue(relationshipId!, out link);
                if (link == null && !string.IsNullOrWhiteSpace(anchor))
                    link = "#" + anchor;

                foreach (var r in child.Elements(W + "r"))
                {
                    var run = ReadRun(r, bold, italic, fontSize, color, caps, charSpacing, paragraphFontName, defaultLatinFontName, defaultEastAsiaFontName, styles);
                    if (run != null)
                        runs.Add(run with { Link = link });
                }
            }
            else if (child.Name == M + "oMathPara" || child.Name == M + "oMath")
            {
                // Linearize Office Math (OMML) elements into compact inline text.
                var mathText = LinearizeOmml(child);
                if (!string.IsNullOrEmpty(mathText))
                    runs.Add(new DocxRun(mathText, bold, italic, fontSize, color));
            }
        }

        // Resolve deferred mid-paragraph page break: if content runs followed the
        // break, treat as page-break-before so the content starts on a new page.
        // If no content followed (empty paragraph with only a break run), fall back
        // to page-break-after to preserve the original page transition semantics.
        if (pendingMidParaBreak)
        {
            if (runs.Count > 0 || images.Count > 0)
                pageBreakBefore = true;
            else
                pageBreakAfter = true;
        }

        // Detect section break (sectPr inside pPr)
        DocxPageLayout? sectionBreakLayout = null;
        var sectPr = pPr?.Element(W + "sectPr");
        if (sectPr != null)
            sectionBreakLayout = ParseSectionProperties(sectPr);

        // If paragraph has no runs and no images, represent as empty paragraph for spacing
        return new DocxParagraph(runs, images, alignment, spacingBefore, spacingAfter,
            lineSpacing, lineSpacingAbsolute, lineSpacingExact, indentLeft, indentRight, indentFirstLine,
            isBulletList, isNumberedList, listLevel, listText, listTextBold, styleId,
            bold, italic, fontSize, color, pageBreakBefore, pageBreakAfter, paragraphShading, tabStops,
            sectionBreakLayout, borders, shapes.Count > 0 ? shapes : null,
            ContextualSpacing: contextualSpacing, SnapToGrid: snapToGrid,
            ParagraphMarkUnderline: paragraphMarkUnderline,
            ParagraphFontName: paragraphFontName,
            KeepNext: keepNext,
            AutoSpaceDE: autoSpaceDE,
            AutoSpaceDN: autoSpaceDN,
            HasLastRenderedPageBreak: hasLastRenderedPageBreak,
            ListFontName: listFontName,
            SpacingAfterExplicit: spacingAfterExplicit,
            SpacingBeforeExplicit: spacingBeforeExplicit,
            HasExplicitListIndent: paraHasExplicitListIndent,
            ListSuff: listSuff,
            ListTabStop: listTabStop,
            OutlineLevel: ReadOutlineLevel(pPr),
            StyleIndentFirstLine: styleIndentFirstLineForListLabel);
    }
}

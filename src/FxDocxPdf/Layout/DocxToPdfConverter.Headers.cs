// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Header/footer element rendering ─────────────────────────────────

    /// <summary>
    /// Removes trailing empty paragraphs from a list of elements.
    /// Footer/header content often ends with an empty paragraph that should not
    /// inflate the estimated height (Word ignores these for layout purposes).
    /// </summary>
    private static List<DocxElement> TrimTrailingEmptyParagraphs(List<DocxElement> elements)
    {
        var trimmed = new List<DocxElement>(elements);
        while (trimmed.Count > 0
            && trimmed[^1] is DocxParagraph p
            && p.Runs.Count == 0
            && p.Images.Count == 0)
        {
            trimmed.RemoveAt(trimmed.Count - 1);
        }
        return trimmed;
    }

    /// <summary>
    /// Estimates the total height of a list of elements (paragraphs + tables)
    /// for header/footer sizing calculations.
    /// </summary>
    private static float EstimateElementsHeight(List<DocxElement> elements, LayoutSettings options, bool headerFooter = false)
    {
        const float emuPerPt = 914400f / 72f;
        float totalHeight = 0;
        float lastSpacingAfter = 0;
        var isFirst = true;
        foreach (var element in elements)
        {
            switch (element)
            {
                case DocxParagraph para:
                {
                    // Apply spacing before (with collapsing) for non-first paragraphs
                    if (!isFirst)
                    {
                        var sb = para.SpacingBefore > 0 ? para.SpacingBefore : 0f;
                        var gap = Math.Max(sb, lastSpacingAfter);
                        totalHeight += gap;
                    }

                    var firstRun = headerFooter ? para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text)) : null;
                    var fontSize = firstRun?.FontSize > 0 ? firstRun.FontSize
                        : para.FontSize > 0 ? para.FontSize : options.FontSize;
                    var estFont = headerFooter ? firstRun?.FontName
                        : para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName;
                    var lineHeight = ApplyLineSpacingRule(
                        para,
                        fontSize * GetFontMetricsFactor(estFont) * GetLineSpacingMultiple(para, options.LineSpacing));
                    var usableW = options.PageWidth - options.MarginLeft - options.MarginRight;
                    foreach (var image in para.Images)
                    {
                        if (image.IsAnchor && !image.IsWrapTopBottom) continue;
                        var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
                        var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;
                        if (imgW > usableW) imgH *= usableW / imgW;
                        totalHeight += imgH + 1f;
                    }
                    var text = string.Concat(para.Runs.Select(r => r.Text));
                    if (!string.IsNullOrEmpty(text))
                    {
                        // Header/footer paragraphs wrap at render time; reserve every line.
                        // Floating text-box paragraphs (TextBoxWidth > 0) overlay the page and
                        // must not grow the reserved area, so they keep the one-line estimate.
                        // Page numbers are unknown here, so placeholders resolve as page 1 of 1.
                        var lineCount = headerFooter && para.TextBoxWidth <= 0
                            ? WrapHeaderFooterText(para, ResolvePagePlaceholders(text, 1, 1), options, usableW).Count
                            : 1;
                        totalHeight += lineHeight * lineCount;
                    }
                    else if (para.Images.Count == 0)
                        totalHeight += lineHeight;

                    lastSpacingAfter = para.SpacingAfter >= 0 ? para.SpacingAfter : 0f;
                    isFirst = false;
                    break;
                }
                case DocxTable table:
                {
                    var usableWidth = options.PageWidth - options.MarginLeft - options.MarginRight;
                    var effectiveTableWidth = string.IsNullOrEmpty(table.Alignment) || table.Alignment == "left"
                        ? usableWidth - table.IndentLeft : usableWidth;
                    var colWidths = CalculateTableColumnWidths(table, effectiveTableWidth);
                    var cellPaddingH = (table.CellMarginLeft + table.CellMarginRight) / 2;
                    var cellPaddingV = Math.Max(0f, Math.Max(table.CellMarginTop, table.CellMarginBottom));
                    foreach (var row in table.Rows)
                    {
                        var rowH = CalculateRowHeight(row, colWidths, cellPaddingH, cellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
                        if (row.Height > 0)
                        {
                            if (row.HeightExact)
                                rowH = row.Height;
                            else
                                rowH = Math.Max(rowH, row.Height);
                        }
                        if (!row.HeightExact)
                            rowH = Math.Max(rowH, CalculateRowInlineImageFloorHeight(row, colWidths, cellPaddingH, cellPaddingV));
                        totalHeight += rowH;
                    }
                    lastSpacingAfter = 0;
                    isFirst = false;
                    break;
                }
            }
        }
        return totalHeight;
    }

    /// <summary>
    /// Splits a header/footer paragraph into the lines drawn by
    /// <see cref="RenderHeaderFooterElementsOnPage"/>. Text that fits is kept verbatim
    /// because WordWrap normalizes spacing.
    /// </summary>
    private static List<string> WrapHeaderFooterText(DocxParagraph para, string text, LayoutSettings options, float areaWidth)
    {
        var firstRun = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
        var runFontSize = firstRun?.FontSize > 0 ? firstRun.FontSize : (para.FontSize > 0 ? para.FontSize : options.FontSize);
        var bold = firstRun?.Bold ?? false;
        var useCalibri = options.UseCalibriWidths
            && (string.IsNullOrEmpty(firstRun?.FontName) || firstRun.FontName.Contains("Calibri", StringComparison.OrdinalIgnoreCase));
        s_overrideWidths = GetFontOverrideWidths(firstRun?.FontName);
        var lines = EstimateWrapTextWidth(text, runFontSize, bold, 0, useCalibri) <= areaWidth
            ? [text]
            : WordWrap(text, areaWidth, areaWidth, runFontSize, para.TabStops, bold, useCalibriWidths: useCalibri);
        var result = new List<string>();
        foreach (var line in lines)
        {
            if (EstimateWrapTextWidth(line, runFontSize, bold, 0, useCalibri) <= areaWidth)
            {
                result.Add(line);
                continue;
            }

            var segment = "";
            var elements = System.Globalization.StringInfo.GetTextElementEnumerator(line);
            while (elements.MoveNext())
            {
                var next = elements.GetTextElement();
                if (segment.Length > 0 && Math.Max(
                        EstimateWrapTextWidth(segment + next, runFontSize, bold, 0, useCalibri),
                        EstimateTextWidth(segment + next, runFontSize)) > areaWidth)
                {
                    result.Add(segment);
                    segment = "";
                }
                segment += next;
            }
            if (segment.Length > 0)
                result.Add(segment);
        }
        s_overrideWidths = null;
        return result;
    }

    // Place an anchor once, on the page where its header or footer is active.
    private static void RenderHeaderFooterAnchor(PdfPage page, LayoutSettings options, DocxImage image, float paragraphY)
    {
        const float emuPerPt = 12700f;
        var width = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
        var height = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;
        var left = image.RelativeFromH == "page" ? 0 : options.MarginLeft;
        var top = image.RelativeFromV switch
        {
            "page" => page.Height,
            "margin" => page.Height - options.MarginTop,
            _ => paragraphY
        };
        page.AddImage(image.Content, left + image.OffsetXEmu / emuPerPt,
            top - image.OffsetYEmu / emuPerPt - height, width, height);
    }

    /// <summary>
    /// Renders header/footer elements (paragraphs + tables) directly on a page
    /// at the specified starting Y position, flowing downward.
    /// </summary>
    private static void RenderHeaderFooterElementsOnPage(PdfPage page, LayoutSettings options,
        List<DocxElement> elements, float startY, int pageIndex = 0, int totalPages = 1, int sectionPageNum = -1)
    {
        const float emuPerPt = 914400f / 72f;
        var y = startY;
        float lastSpacingAfter = 0;
        var isFirst = true;

        foreach (var element in elements)
        {
            switch (element)
            {
                case DocxParagraph para:
                {
                    // Apply spacing before (with collapsing) for non-first paragraphs
                    if (!isFirst)
                    {
                        var sb = para.SpacingBefore > 0 ? para.SpacingBefore : 0f;
                        var gap = Math.Max(sb, lastSpacingAfter);
                        y -= gap;
                    }

                    var usableW = options.PageWidth - options.MarginLeft - options.MarginRight;
                    foreach (var image in para.Images)
                    {
                        if (image.IsAnchor && (image.IsBehindDoc || !image.IsWrapTopBottom))
                        {
                            RenderHeaderFooterAnchor(page, options, image, y);
                            continue;
                        }
                        var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
                        var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;

                        if (imgW > usableW) { var s = usableW / imgW; imgW *= s; imgH *= s; }
                        float imgX;
                        if (image.IsWrapTopBottom)
                        {
                            // wrapTopAndBottom: use anchor horizontal offset
                            imgX = (image.RelativeFromH == "margin" ? options.MarginLeft : options.MarginLeft)
                                + image.OffsetXEmu / emuPerPt;
                            // Clamp so image stays in page bounds
                            if (imgX + imgW > options.PageWidth - options.MarginRight)
                                imgX = options.PageWidth - options.MarginRight - imgW;
                            if (imgX < options.MarginLeft)
                                imgX = options.MarginLeft;
                        }
                        else
                        {
                            imgX = para.Alignment switch
                            {
                                "center" => options.MarginLeft + (usableW - imgW) / 2,
                                "right" => options.MarginLeft + usableW - imgW,
                                _ => options.MarginLeft
                            };
                        }
                        page.AddImage(image.Content, imgX, y - imgH, imgW, imgH);
                        y -= imgH + 1f;
                    }
                    // Render text runs (resolve page-number placeholders)
                    var effectivePageNum = sectionPageNum > 0 ? sectionPageNum : (pageIndex + 1);
                    var text = string.Concat(para.Runs.Select(r => r.Text));
                    text = ResolvePagePlaceholders(text, effectivePageNum, totalPages);
                    if (!string.IsNullOrEmpty(text))
                    {
                        var fontSize = para.FontSize > 0 ? para.FontSize : options.FontSize;
                        var firstRun = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
                        var runFontSize = firstRun?.FontSize > 0 ? firstRun.FontSize : fontSize;
                        var lineHeight = ApplyLineSpacingRule(
                            para,
                            runFontSize * GetFontMetricsFactor(firstRun?.FontName)
                                * GetLineSpacingMultiple(para, options.LineSpacing));
                        // Text-box paragraphs carry their own text area; others use the margins.
                        var areaLeft = options.MarginLeft + (para.TextBoxWidth > 0 ? para.IndentLeft : 0);
                        var areaWidth = para.TextBoxWidth > 0 ? para.TextBoxWidth : usableW;
                        var bold = firstRun?.Bold ?? false;
                        foreach (var line in WrapHeaderFooterText(para, text, options, areaWidth))
                        {
                            var textWidth = EstimateTextWidth(line, runFontSize);
                            var textX = para.Alignment switch
                            {
                                "center" => areaLeft + (areaWidth - textWidth) / 2,
                                "right" => areaLeft + areaWidth - textWidth,
                                _ => areaLeft
                            };
                            y -= runFontSize;
                            page.AddText(line, textX, y, runFontSize, firstRun?.Color ?? para.Color,
                                maxWidth: para.TextBoxWidth > 0 ? areaWidth : null,
                                bold: bold, italic: firstRun?.Italic ?? false, preferredFontName: firstRun?.FontName);
                            y -= lineHeight - runFontSize;
                        }
                    }
                    lastSpacingAfter = para.SpacingAfter >= 0 ? para.SpacingAfter : 0f;
                    isFirst = false;
                    break;
                }
                case DocxTable table:
                {
                    y = RenderHeaderFooterTable(page, options, table, y);
                    lastSpacingAfter = 0;
                    isFirst = false;
                    break;
                }
            }
        }
    }

    /// <summary>
    /// Renders a table in header/footer area directly on the page.
    /// </summary>
    private static float RenderHeaderFooterTable(PdfPage page, LayoutSettings options,
        DocxTable table, float startY)
    {
        const float emuPerPt = 914400f / 72f;
        var usableWidth = options.PageWidth - options.MarginLeft - options.MarginRight;
        var effectiveTableWidth = string.IsNullOrEmpty(table.Alignment) || table.Alignment == "left"
            ? usableWidth - table.IndentLeft : usableWidth;
        var cellPaddingH = (table.CellMarginLeft + table.CellMarginRight) / 2;
        var cellPaddingV = Math.Max(table.CellMarginTop, table.CellMarginBottom);
        var colWidths = CalculateTableColumnWidths(table, effectiveTableWidth);
        var colCount = colWidths.Length;

        // Before Word 2013, even an omitted tblInd aligns the first cell's
        // content with the text margin. Modern implicit indents align the border.
        var tableWidth = colWidths.Sum();
        var tableBorderShift = ((table.IndentLeftExplicit || options.LegacyTableIndent) && table.CellMarginLeft > 0)
            ? table.CellMarginLeft : 0f;
        var tableOffsetX = table.Alignment switch
        {
            "center" => options.MarginLeft + (usableWidth - tableWidth) / 2,
            "right" => options.MarginLeft + usableWidth - tableWidth,
            _ => options.MarginLeft + table.IndentLeft - tableBorderShift
        };

        var y = startY;
        foreach (var row in table.Rows)
        {
            var rowHeight = CalculateRowHeight(row, colWidths, cellPaddingH, cellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
            if (row.Height > 0)
            {
                if (row.HeightExact)
                    rowHeight = row.Height;
                else
                    rowHeight = Math.Max(rowHeight, row.Height);
            }
            if (!row.HeightExact)
                rowHeight = Math.Max(rowHeight, CalculateRowInlineImageFloorHeight(row, colWidths, cellPaddingH, cellPaddingV));

            var cellX = tableOffsetX;
            var colIdx = row.GridBefore;
            // Advance cellX past skipped grid columns
            for (var gb = 0; gb < row.GridBefore && gb < colCount; gb++)
                cellX += colWidths[gb];

            for (var ci = 0; ci < row.Cells.Count && colIdx < colCount; ci++)
            {
                var cell = row.Cells[ci];
                var cellWidth = colWidths[colIdx];
                if (cell.GridSpan > 1)
                    for (var s = 1; s < cell.GridSpan && colIdx + s < colCount; s++)
                        cellWidth += colWidths[colIdx + s];
                colIdx += cell.GridSpan;
                if (cell.IsVMergeContinue) { cellX += cellWidth; continue; }

                // Per-cell margin overrides
                var effPaddingLeft = cell.CellMarginLeft >= 0 ? cell.CellMarginLeft : table.CellMarginLeft;
                var effPaddingRight = cell.CellMarginRight >= 0 ? cell.CellMarginRight : table.CellMarginRight;
                var effPaddingTop = cell.CellMarginTop >= 0 ? cell.CellMarginTop : cellPaddingV;
                var effPaddingBottom = cell.CellMarginBottom >= 0 ? cell.CellMarginBottom : cellPaddingV;
                var effPaddingH = (effPaddingLeft + effPaddingRight) / 2;
                var effPaddingV = Math.Max(effPaddingTop, effPaddingBottom);

                // Vertical alignment
                float vAlignOffset = 0;
                if (cell.VerticalAlignment != "top")
                {
                    var contentHeight = CalculateCellContentHeight(cell, cellWidth, effPaddingH, effPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
                    var space = rowHeight - contentHeight;
                    if (space > 0)
                        vAlignOffset = cell.VerticalAlignment == "bottom" ? space : space / 2;
                }

                var textY = y - effPaddingV - vAlignOffset;
                float lastParaSpacingAfter = 0;
                foreach (var para in cell.Paragraphs)
                {
                    // Paragraph spacing before
                    var spBefore = para.SpacingBefore > 0 ? para.SpacingBefore : 0f;
                    if (spBefore > lastParaSpacingAfter)
                        textY -= spBefore - lastParaSpacingAfter;
                    lastParaSpacingAfter = 0;

                    foreach (var image in para.Images)
                    {
                        if (image.IsAnchor)
                        {
                            RenderHeaderFooterAnchor(page, options, image, textY);
                            continue;
                        }
                        var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
                        var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;
                        var maxW = cellWidth - effPaddingLeft - effPaddingRight;
                        if (imgW > maxW) { var s = maxW / imgW; imgW *= s; imgH *= s; }
                        var imageX = cellX + effPaddingLeft + (para.Alignment switch
                        {
                            "center" => (maxW - imgW) / 2f,
                            "right" => maxW - imgW,
                            _ => 0f
                        });
                        page.AddImage(image.Content, imageX, textY - imgH, imgW, imgH);
                        textY -= imgH + 1f;
                    }

                    // Render text
                    var text = AddInterScriptSpacing(string.Concat(para.Runs.Select(r => r.Text)), para.AutoSpaceDE, para.AutoSpaceDN);
                    if (string.IsNullOrEmpty(text)) continue;

                    var fontSize = para.FontSize > 0 ? para.FontSize : options.FontSize;
                    var firstRun = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
                    var runFontSize = firstRun?.FontSize > 0 ? firstRun.FontSize : fontSize;
                    var lineHeight = ApplyLineSpacingRule(
                        para,
                        runFontSize * GetFontMetricsFactor(firstRun?.FontName)
                            * GetLineSpacingMultiple(para, table.StyleLineSpacing > 0 ? table.StyleLineSpacing : options.LineSpacing));
                    var textWidth = cellWidth - effPaddingLeft - effPaddingRight;
                    // Use Calibri widths only when the run font is Calibri-like;
                    // wide sans-serif fonts (e.g. Montserrat) need Helvetica-based estimation.
                    var cellUseCalibri = options.UseCalibriWidths
                        && !IsWideSansSerifFont(firstRun?.FontName);
                    s_overrideWidths = GetFontOverrideWidths(firstRun?.FontName);
                    s_wideSansSerifFont = IsWideSansSerifFont(firstRun?.FontName) && s_overrideWidths == null;
                    s_serifRunInCalibri = cellUseCalibri && IsSerifFont(firstRun?.FontName);
                    var lines = WordWrap(text, textWidth, textWidth, runFontSize, null,
                        firstRun?.Bold ?? false, firstRun?.CharSpacing ?? 0f, cellUseCalibri);

                    foreach (var line in lines)
                    {
                        textY -= runFontSize;
                        var lineTextWidth = EstimateWrapTextWidth(line, runFontSize,
                            firstRun?.Bold ?? false, firstRun?.CharSpacing ?? 0f, cellUseCalibri);
                        var lineX = para.Alignment switch
                        {
                            "center" => cellX + effPaddingLeft + (textWidth - lineTextWidth) / 2,
                            "right" => cellX + effPaddingLeft + textWidth - lineTextWidth,
                            _ => cellX + effPaddingLeft
                        };

                        float? cellMaxWidth = null;
                        var helveticaWidth = EstimateTextWidth(line, runFontSize, firstRun?.CharSpacing ?? 0f);
                        if (helveticaWidth > textWidth)
                            cellMaxWidth = textWidth;

                        page.AddText(line, lineX, textY, runFontSize, firstRun?.Color ?? para.Color,
                            maxWidth: cellMaxWidth, bold: firstRun?.Bold ?? false, italic: firstRun?.Italic ?? false,
                            preferredFontName: firstRun?.FontName);
                        textY -= lineHeight - runFontSize;
                    }
                    s_overrideWidths = null;
                    s_wideSansSerifFont = false;
                    s_serifRunInCalibri = false;

                    // Paragraph spacing after: explicit paragraph/style spacing wins.
                    // When the paragraph's SpacingAfter came from docDefaults only (not
                    // explicit), the table style override (if any) takes precedence per
                    // OOXML cascade order.
                    float spAfter;
                    if (para.SpacingAfterExplicit && para.SpacingAfter >= 0)
                        spAfter = para.SpacingAfter;
                    else if (table.StyleSpacingAfter >= 0)
                        spAfter = table.StyleSpacingAfter;
                    else
                        spAfter = para.SpacingAfter > 0 ? para.SpacingAfter : 0f;
                    textY -= spAfter;
                    lastParaSpacingAfter = spAfter;
                }

                cellX += cellWidth;
            }

            y -= rowHeight;
        }
        return y;
    }
}

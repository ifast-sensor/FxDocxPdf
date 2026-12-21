// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Table rendering ─────────────────────────────────────────────────

    private static void RenderTable(RenderState state, DocxTable table, bool followedByTable)
    {
        var options = state.Options;

        // When a grid-snapped paragraph precedes the table, its final
        // AdvanceY(lineHeight) included the ascent of the *next* line.
        // Tables have no ascent to consume, so pull CurrentY back up.
        if (state.LastGridAscentExcess > 0 && !state.IsTopOfPage && table.CellSpacing <= 0)
        {
            state.CurrentY += state.LastGridAscentExcess;
            state.LastGridAscentExcess = 0;
        }
        else if (table.CellSpacing > 0)
        {
            state.LastGridAscentExcess = 0;
        }

        var usableWidth = state.UsableWidth;
        var effectiveTableWidth = string.IsNullOrEmpty(table.Alignment) || table.Alignment == "left"
            ? usableWidth - table.IndentLeft : usableWidth;
        var cellPaddingH = (table.CellMarginLeft + table.CellMarginRight) / 2;
        var cellPaddingV = Math.Max(0f, Math.Max(table.CellMarginTop, table.CellMarginBottom));
        var cellSpacing = Math.Max(0f, table.CellSpacing);
        var cellInset = cellSpacing > 0 ? cellSpacing / 2f : 0f;

        // Determine column widths
        var colWidths = CalculateTableColumnWidths(table, effectiveTableWidth);
        var colCount = colWidths.Length;

        // Calculate table alignment offset (see RenderTable for tblInd semantics).
        var tableWidth = colWidths.Sum();
        var tableBorderShift = ((table.IndentLeftExplicit || options.LegacyTableIndent) && table.CellMarginLeft > 0)
            ? table.CellMarginLeft : 0f;
        var tableOffsetX = table.Alignment switch
        {
            "center" => options.MarginLeft + (usableWidth - tableWidth) / 2,
            "right" => options.MarginLeft + usableWidth - tableWidth,
            _ => options.MarginLeft + table.IndentLeft - tableBorderShift
        };

        var isFirstRow = true;
        // Pre-calculate row heights for all rows so we can compute vMerge spans
        var rowHeights = new float[table.Rows.Count];
        // Track content-only heights (without trHeight "atLeast" minimum) for
        // page-fit decisions. Word treats trHeight (atLeast) as a visual
        // minimum but allows the row to render at content height when needed
        // to keep the row on the current page.
        var rowContentHeights = new float[table.Rows.Count];
        for (var ri = 0; ri < table.Rows.Count; ri++)
        {
            var r = table.Rows[ri];
            var ch = CalculateRowHeight(r, colWidths, cellPaddingH, cellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
            var rh = ch;
            if (r.Height > 0)
            {
                if (r.HeightExact)
                    rh = r.Height;
                else
                {
                    rh = Math.Max(rh, r.Height);
                }
            }
            rowHeights[ri] = rh;
            rowContentHeights[ri] = ch;
        }

        // Distribute vMerge restart cell heights across all merged rows.
        // CalculateRowHeight excludes vMergeRestart cells, so each row height
        // reflects only its non-merged cell content. This pass ensures the
        // merged cell content fits within the sum of spanned row heights.
        for (var ri = 0; ri < table.Rows.Count; ri++)
        {
            var r = table.Rows[ri];
            var colIdx2 = r.GridBefore;
            for (var ci2 = 0; ci2 < r.Cells.Count && colIdx2 < colCount; ci2++)
            {
                var cell2 = r.Cells[ci2];
                if (cell2.IsVMergeRestart)
                {
                    // Count merged rows and sum their current heights
                    var mergedColIdx2 = colIdx2;
                    var spanCount = 1;
                    for (var mr = ri + 1; mr < table.Rows.Count; mr++)
                    {
                        var nci2 = 0;
                        DocxTableCell? mc = null;
                        for (var nc = 0; nc < table.Rows[mr].Cells.Count; nc++)
                        {
                            if (nci2 == mergedColIdx2) { mc = table.Rows[mr].Cells[nc]; break; }
                            nci2 += table.Rows[mr].Cells[nc].GridSpan;
                            if (nci2 > mergedColIdx2) break;
                        }
                        if (mc is { IsVMergeContinue: true })
                            spanCount++;
                        else
                            break;
                    }

                    if (spanCount > 1)
                    {
                        // Calculate merged cell content height
                        var cellW2 = colWidths[colIdx2];
                        for (var s = 1; s < cell2.GridSpan && colIdx2 + s < colCount; s++)
                            cellW2 += colWidths[colIdx2 + s];
                        var mergedContentHeight = CalculateCellContentHeight(cell2, cellW2, cellPaddingH, cellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);

                        // Sum current heights of all merged rows
                        var currentSum = 0f;
                        for (var mr = ri; mr < ri + spanCount; mr++)
                            currentSum += rowHeights[mr];

                        if (mergedContentHeight > currentSum)
                        {
                            var excess = mergedContentHeight - currentSum;
                            if (cell2.VerticalAlignment is "center" or "bottom")
                            {
                                // Word preserves earlier rows and grows the final row
                                // for centered/bottom-aligned merged labels.
                                rowHeights[ri + spanCount - 1] += excess;
                            }
                            else
                            {
                                // Top-aligned merged content follows the row cadence,
                                // so spread the extra height across the merged rows.
                                var perRow = excess / spanCount;
                                for (var mr = ri; mr < ri + spanCount; mr++)
                                    rowHeights[mr] += perRow;
                            }
                        }
                    }
                }
                colIdx2 += cell2.GridSpan;
            }
        }

        // Identify tblHeader rows (consecutive IsHeader rows at the top of the table)
        var headerCount = table.Rows.TakeWhile(row => row.IsHeader).Count();

        // Keep repeating headings and the first data row together when they fit on a new page.
        if (headerCount > 0 && headerCount < table.Rows.Count
            && !state.IsTopOfPage && state.ColumnCount == 1)
        {
            var firstBlock = rowHeights.Take(headerCount + 1).Sum();
            if (state.CurrentY - firstBlock < options.MarginBottom
                && firstBlock <= options.PageHeight - options.MarginTop - state.BaseMarginBottom)
                state.ForceNewPage();
        }

        // Local function: draw cells + borders for one row then advance Y.
        // Captures: state, options, table, colWidths, colCount, tableOffsetX,
        //           cellPaddingH, cellPaddingV, rowHeights.
        void DrawOneTableRow(DocxTableRow rowArg, int rowIdxArg, float rowHeightArg, bool isLastArg, ref bool isFirstArg)
        {
            var cellX2 = tableOffsetX + cellInset;
            var colIdx3 = rowArg.GridBefore;
            for (var gb = 0; gb < rowArg.GridBefore && gb < colCount; gb++)
                cellX2 += colWidths[gb];

            for (var ci = 0; ci < rowArg.Cells.Count && colIdx3 < colCount; ci++)
            {
                var cell = rowArg.Cells[ci];
                var cellWidth = colWidths[colIdx3];
                if (cell.GridSpan > 1)
                    for (var s = 1; s < cell.GridSpan && colIdx3 + s < colCount; s++)
                        cellWidth += colWidths[colIdx3 + s];
                colIdx3 += cell.GridSpan;
                if (cell.IsVMergeContinue) { cellX2 += cellWidth; continue; }

                var cellDrawWidth = Math.Max(1f, cellWidth - cellSpacing);
                var rowDrawTop = state.CurrentY - cellInset;
                var cellDrawHeight = Math.Max(1f, rowHeightArg - cellSpacing);

                var cellRenderHeight = cellDrawHeight;
                if (cell.IsVMergeRestart)
                {
                    var mergedColIdx = colIdx3 - cell.GridSpan;
                    for (var mr = rowIdxArg + 1; mr < table.Rows.Count; mr++)
                    {
                        var nextRow2 = table.Rows[mr];
                        var nci2 = 0;
                        DocxTableCell? mergedCell = null;
                        for (var nc = 0; nc < nextRow2.Cells.Count; nc++)
                        {
                            if (nci2 == mergedColIdx) { mergedCell = nextRow2.Cells[nc]; break; }
                            nci2 += nextRow2.Cells[nc].GridSpan;
                            if (nci2 > mergedColIdx) break;
                        }
                        if (mergedCell is { IsVMergeContinue: true })
                            cellRenderHeight += rowHeights[mr];
                        else
                            break;
                    }
                }

                if (cell.Shading != null)
                    state.CurrentPage!.AddRectangle(cellX2, rowDrawTop - cellRenderHeight, cellDrawWidth, cellRenderHeight, cell.Shading);

                var effCellLeft = cell.CellMarginLeft >= 0 ? cell.CellMarginLeft : table.CellMarginLeft;
                var effCellRight = cell.CellMarginRight >= 0 ? cell.CellMarginRight : table.CellMarginRight;
                if (!options.SnapToGridInTableCells
                    && cellDrawWidth is >= 22f and <= 36f
                    && effCellLeft + effCellRight > cellDrawWidth * 0.4f)
                {
                    effCellLeft = 0;
                    effCellRight = 0;
                }
                var effCellTop = cell.CellMarginTop >= 0 ? cell.CellMarginTop : cellPaddingV;
                var effCellBottom = cell.CellMarginBottom >= 0 ? cell.CellMarginBottom : cellPaddingV;
                var effCellPaddingV = Math.Max(effCellTop, effCellBottom);

                float vAlignOffset = 0;
                if (cell.VerticalAlignment != "top")
                {
                    var contentHeight = CalculateCellContentHeight(cell, cellDrawWidth, (effCellLeft + effCellRight) / 2, effCellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
                    var space = cellRenderHeight - contentHeight;
                    if (space > 0)
                        vAlignOffset = cell.VerticalAlignment == "bottom" ? space : space / 2;
                }

                var textY2 = rowDrawTop - effCellPaddingV - vAlignOffset;
                var cellParaList = cell.Paragraphs;
                float lastCellSpacingAfter = 0;
                for (var cellParaIdx = 0; cellParaIdx < cellParaList.Count; cellParaIdx++)
                {
                    var para = cellParaList[cellParaIdx];
                    var isFirstCellPara = cellParaIdx == 0;
                    bool applySpacingBefore = (!isFirstCellPara || para.SpacingBeforeExplicit) && para.SpacingBefore > 0;
                    if (applySpacingBefore && para.SpacingBefore > lastCellSpacingAfter)
                        textY2 -= para.SpacingBefore - lastCellSpacingAfter;
                    lastCellSpacingAfter = 0;

                    const float emuPerPt2 = 914400f / 72f;
                    var cellHasInlineImages = false;
                    foreach (var image in para.Images)
                    {
                        if (image.IsAnchor) continue;
                        cellHasInlineImages = true;
                        var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt2 : 100f;
                        var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt2 : 75f;
                        var maxImgW = cellDrawWidth - effCellLeft - effCellRight;
                        if (imgW > maxImgW) { var s = maxImgW / imgW; imgW *= s; imgH *= s; }
                        var imageX = cellX2 + effCellLeft + (para.Alignment switch
                        {
                            "center" => (maxImgW - imgW) / 2f,
                            "right" => maxImgW - imgW,
                            _ => 0f
                        });
                        state.CurrentPage!.AddImage(image.Content, imageX, textY2 - imgH, imgW, imgH);
                        textY2 -= imgH + 1f;
                    }

                    var fontSize = para.FontSize > 0 ? para.FontSize : options.FontSize;
                    var text = AddInterScriptSpacing(string.Concat(para.Runs.Select(r => r.Text)), para.AutoSpaceDE, para.AutoSpaceDN);
                    if (string.IsNullOrEmpty(text))
                    {
                        if (cellHasInlineImages) continue;
                        var emptyRunFont = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName;
                        var emptyMetricsFactor = !options.SnapToGridInTableCells
                            && emptyRunFont != null && IsTallCjkFont(emptyRunFont)
                            ? LegacyWordTableCjkMetricsFactor
                            : GetFontMetricsFactor(emptyRunFont);
                        var emptyLineH = ApplyLineSpacingRule(
                            para,
                            fontSize * emptyMetricsFactor
                                * GetLineSpacingMultiple(para, table.StyleLineSpacing > 0 ? table.StyleLineSpacing : options.LineSpacing));
                        if (options.SnapToGridInTableCells && options.GridLinePitch > 0 && para.SnapToGrid && !(para.LineSpacingAbsolute && para.LineSpacingExact))
                        {
                            var gridPitch = options.GridLinePitch;
                            emptyLineH = Math.Max(gridPitch, MathF.Ceiling(emptyLineH / gridPitch) * gridPitch);
                        }
                        textY2 -= emptyLineH;
                        {
                            float spAfter;
                            if (para.SpacingAfterExplicit && para.SpacingAfter >= 0) spAfter = para.SpacingAfter;
                            else if (table.StyleSpacingAfter >= 0) spAfter = table.StyleSpacingAfter;
                            else spAfter = para.SpacingAfter > 0 ? para.SpacingAfter : 0f;
                            if (spAfter > 0) textY2 -= spAfter;
                            lastCellSpacingAfter = spAfter;
                        }
                        continue;
                    }

                    var dominantRun = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
                    var runFontSize = dominantRun?.FontSize > 0 ? dominantRun.FontSize : fontSize;
                    var effectiveFontSize = runFontSize;
                    var runColor = dominantRun?.Color ?? para.Color;
                    var cellRunBold = dominantRun?.Bold ?? false;
                    var cellRunItalic = dominantRun?.Italic ?? false;
                    var cellRunUnderline = dominantRun?.Underline ?? false;
                    var cellRunCharSpacing = dominantRun?.CharSpacing ?? 0f;
                    var cellRunFontName = dominantRun?.FontName;
                    var cellRunShading = dominantRun?.Shading;
                    var cellLineMetricFs = effectiveFontSize;
                    if (para.FontSize > effectiveFontSize) cellLineMetricFs = para.FontSize;
                    var cellMetricsFactor = !options.SnapToGridInTableCells
                        && cellRunFontName != null && IsTallCjkFont(cellRunFontName)
                        ? LegacyWordTableCjkMetricsFactor
                        : GetFontMetricsFactor(cellRunFontName);
                    var cellLineSpacingMul = GetLineSpacingMultiple(
                        para, table.StyleLineSpacing > 0 ? table.StyleLineSpacing : options.LineSpacing);
                    var lineHeight = ApplyLineSpacingRule(para, cellLineMetricFs * cellMetricsFactor * cellLineSpacingMul);
                    if (options.SnapToGridInTableCells && options.GridLinePitch > 0 && para.SnapToGrid && !IsTaiwanKaiFont(cellRunFontName) && !(para.LineSpacingAbsolute && para.LineSpacingExact))
                    {
                        var gridPitch = options.GridLinePitch;
                        lineHeight = Math.Max(gridPitch, MathF.Ceiling(lineHeight / gridPitch) * gridPitch);
                    }

                    var textWidth = cellDrawWidth - effCellLeft - effCellRight;
                    var legacyNarrowCjkTolerance = !options.SnapToGridInTableCells
                        && cellDrawWidth is >= 22f and <= 36f
                        && ContainsCjk(text)
                        ? effectiveFontSize * 0.4f
                        : 0f;
                    var wrapWidth = textWidth + 0.5f + legacyNarrowCjkTolerance;
                    var cellUseCalibri = options.UseCalibriWidths && !IsWideSansSerifFont(cellRunFontName) && !IsTaiwanKaiFont(cellRunFontName);
                    s_overrideWidths = GetFontOverrideWidths(cellRunFontName);
                    s_wideSansSerifFont = IsWideSansSerifFont(cellRunFontName) && s_overrideWidths == null;
                    s_taiwanKaiFont = IsTaiwanKaiFont(cellRunFontName);
                    s_serifRunInCalibri = cellUseCalibri && IsSerifFont(cellRunFontName);
                    var lines = WordWrap(text, wrapWidth, wrapWidth, effectiveFontSize, null, cellRunBold, cellRunCharSpacing, cellUseCalibri);

                    // For the first line of the first cell paragraph, place the baseline
                    // using the font's actual usWinAscent ratio rather than the nominal
                    // font size. This matches LibreOffice's cell baseline placement.
                    var firstLineAscRatio = isFirstCellPara ? GetCellFirstLineAscentRatio(cellRunFontName) : 1.0f;
                    foreach (var line in lines)
                    {
                        textY2 -= effectiveFontSize * firstLineAscRatio;
                        firstLineAscRatio = 1.0f;
                        if (textY2 < rowDrawTop - cellRenderHeight + effCellPaddingV) break;
                        var lineTextWidth = EstimateWrapTextWidth(line, effectiveFontSize, cellRunBold, cellRunCharSpacing, cellUseCalibri);
                        var alignmentTextWidth = lineTextWidth;
                        if (para.Alignment is "center" or "right"
                            && PdfWriter.TryMeasurePreferredFontWidth(cellRunFontName, line, effectiveFontSize,
                                cellRunBold, cellRunItalic, cellRunCharSpacing, out var measuredWidth))
                        {
                            alignmentTextWidth = measuredWidth;
                        }
                        var lineRenderX = para.Alignment switch
                        {
                            "center" => cellX2 + effCellLeft + (textWidth - alignmentTextWidth) / 2,
                            "right" => cellX2 + effCellLeft + textWidth - alignmentTextWidth,
                            _ => cellX2 + effCellLeft
                        };
                        float? cellMaxWidth = null;
                        var helveticaWidth = EstimateTextWidth(line, effectiveFontSize, cellRunCharSpacing);
                        if (helveticaWidth > textWidth) cellMaxWidth = textWidth;
                        float cellWordSpacing = 0;
                        if (para.Alignment == "both" && line != lines[^1])
                        {
                            var spaceCount = line.Count(c => c == ' ');
                            if (spaceCount > 0)
                            {
                                var extraSpace = textWidth - lineTextWidth;
                                if (extraSpace > 0) cellWordSpacing = extraSpace / spaceCount;
                            }
                        }
                        if (cellRunShading != null)
                        {
                            var shadingWidth = lineTextWidth + cellWordSpacing * line.Count(character => character == ' ');
                            if (cellMaxWidth.HasValue)
                                shadingWidth = Math.Min(shadingWidth, cellMaxWidth.Value);
                            var padX = Math.Max(0.7f, effectiveFontSize * 0.08f);
                            state.CurrentPage!.AddRectangle(lineRenderX - padX,
                                textY2 - effectiveFontSize * 0.24f,
                                shadingWidth + padX * 2,
                                effectiveFontSize * 1.18f,
                                cellRunShading);
                        }
                        state.CurrentPage!.AddText(line, lineRenderX, textY2,
                            effectiveFontSize, runColor, maxWidth: cellMaxWidth,
                            bold: cellRunBold, italic: cellRunItalic,
                            underline: cellRunUnderline,
                            charSpacing: cellRunCharSpacing,
                            wordSpacing: cellWordSpacing,
                            preferredFontName: cellRunFontName);
                        if (line.Length > 0 && line[0] == '\u25A1')
                            AddFormCheckboxOverlay(state.CurrentPage!, lineRenderX,
                                textY2, effectiveFontSize, runColor);
                        textY2 -= lineHeight - effectiveFontSize;
                    }
                    s_overrideWidths = null;
                    s_wideSansSerifFont = false;
                    s_taiwanKaiFont = false;
                    s_serifRunInCalibri = false;

                    {
                        float spAfter;
                        if (para.SpacingAfterExplicit && para.SpacingAfter >= 0) spAfter = para.SpacingAfter;
                        else if (table.StyleSpacingAfter >= 0) spAfter = table.StyleSpacingAfter;
                        else spAfter = para.SpacingAfter > 0 ? para.SpacingAfter : 0f;
                        if (spAfter > 0) textY2 -= spAfter;
                        lastCellSpacingAfter = spAfter;
                    }
                }

                cellX2 += cellWidth;
            }

            // Draw per-cell borders
            {
                var rowTop2 = state.CurrentY - cellInset;
                var rowBottom2 = state.CurrentY - rowHeightArg + cellInset;
                var bx2 = tableOffsetX + cellInset;
                var bci2 = 0;
                var deferredRights2 = new List<(float X, float Top, float Bottom, DocxBorderEdge Border)>();

                foreach (var cell in rowArg.Cells)
                {
                    if (bci2 >= colWidths.Length) break;
                    var bCellWidth = colWidths[bci2];
                    if (cell.GridSpan > 1)
                        for (var g = 1; g < cell.GridSpan && bci2 + g < colWidths.Length; g++)
                            bCellWidth += colWidths[bci2 + g];
                    bCellWidth = Math.Max(1f, bCellWidth - cellSpacing);

                    var cellGridEnd = bci2 + (cell.GridSpan > 1 ? cell.GridSpan : 1);
                    var isFirstCell2 = bci2 == 0;
                    var isLastCell2 = cellGridEnd >= colCount;
                    var borders2 = cell.Borders;

                    var suppressTop2 = cell.IsVMergeContinue;
                    var suppressBottom2 = false;
                    if (cell.IsVMergeRestart || cell.IsVMergeContinue)
                    {
                        var nextRowIdx2 = rowIdxArg + 1;
                        if (nextRowIdx2 < table.Rows.Count)
                        {
                            var nci3 = 0;
                            foreach (var nc in table.Rows[nextRowIdx2].Cells)
                            {
                                if (nci3 == bci2) { suppressBottom2 = nc.IsVMergeContinue; break; }
                                nci3 += nc.GridSpan;
                                if (nci3 > bci2) break;
                            }
                        }
                    }

                    static DocxBorderEdge? ResolveEdge(DocxBorderEdge? cellEdge, DocxBorderEdge? tableEdge)
                    {
                        if (cellEdge == null) return tableEdge;
                        if (cellEdge.Width <= 0f) return null;
                        return cellEdge;
                    }
                    DocxBorderEdge? topBorder2, bottomBorder2, leftBorder2, rightBorder2;
                    if (borders2 != null)
                    {
                        topBorder2 = suppressTop2 ? null : ResolveEdge(borders2.Top, table.HasBorders ? (isFirstArg ? table.BorderTop : table.BorderInsideH) : null);
                        bottomBorder2 = suppressBottom2 ? null : ResolveEdge(borders2.Bottom, table.HasBorders ? (isLastArg ? table.BorderBottom : table.BorderInsideH) : null);
                        leftBorder2 = ResolveEdge(borders2.Left, table.HasBorders ? (isFirstCell2 ? table.BorderLeft : table.BorderInsideV) : null);
                        rightBorder2 = ResolveEdge(borders2.Right, table.HasBorders ? (isLastCell2 ? table.BorderRight : table.BorderInsideV) : null);
                    }
                    else if (table.HasBorders)
                    {
                        topBorder2 = suppressTop2 ? null : (isFirstArg ? table.BorderTop : table.BorderInsideH);
                        bottomBorder2 = suppressBottom2 ? null : (isLastArg ? table.BorderBottom : table.BorderInsideH);
                        leftBorder2 = isFirstCell2 ? table.BorderLeft : table.BorderInsideV;
                        rightBorder2 = isLastCell2 ? table.BorderRight : table.BorderInsideV;
                    }
                    else
                    {
                        topBorder2 = bottomBorder2 = leftBorder2 = rightBorder2 = null;
                    }

                    // Paint borders last so opaque images cannot cover their cell edges.
                    if (topBorder2 != null)
                        state.CurrentPage!.AddOverlayLine(bx2, rowTop2, bx2 + bCellWidth, rowTop2, topBorder2.Color, topBorder2.Width);
                    if (bottomBorder2 != null)
                        state.CurrentPage!.AddOverlayLine(bx2, rowBottom2, bx2 + bCellWidth, rowBottom2, bottomBorder2.Color, bottomBorder2.Width);
                    if (leftBorder2 != null)
                        state.CurrentPage!.AddOverlayLine(bx2, rowTop2, bx2, rowBottom2, leftBorder2.Color, leftBorder2.Width);
                    if (rightBorder2 != null)
                        deferredRights2.Add((bx2 + bCellWidth, rowTop2, rowBottom2, rightBorder2));

                    bx2 += bCellWidth;
                    bci2 += cell.GridSpan > 1 ? cell.GridSpan : 1;
                }
                foreach (var (rx, rt, rb, rborder) in deferredRights2)
                    state.CurrentPage!.AddOverlayLine(rx, rt, rx, rb, rborder.Color, rborder.Width);
            }

            isFirstArg = false;
            state.AdvanceY(rowHeightArg);
        }

        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var rowHeight = rowHeights[rowIndex];
            var isLastRow = rowIndex == table.Rows.Count - 1;

            // Defensive floor for image-heavy rows: ensure inline image extents
            // are always respected, even when upstream row-height hints are small.
            if (!row.HeightExact)
                rowHeight = Math.Max(rowHeight, CalculateRowInlineImageFloorHeight(row, colWidths, cellPaddingH, cellPaddingV));

            state.EnsurePage();

            // Check if row fits on current page.
            // For non-exact-height rows, trHeight acts as an "atLeast" minimum;
            // Word allows the row to shrink to content height in order to keep
            // it on the current page when the visual minimum would force a
            // new page. Mirror that behavior so single tall template rows
            // (like newsletter sidebars) don't get pushed to a blank page.
            if (state.CurrentY - rowHeight < options.MarginBottom)
            {
                var contentOnly = rowContentHeights[rowIndex];
                if (!row.HeightExact)
                    contentOnly = Math.Max(contentOnly, CalculateRowInlineImageFloorHeight(row, colWidths, cellPaddingH, cellPaddingV));
                if (!row.HeightExact && row.Height > 0
                    && contentOnly < rowHeight
                    && state.CurrentY - contentOnly >= options.MarginBottom)
                {
                    rowHeight = contentOnly;
                }
                else
                {
                    state.RenderPageFootnotes();
                    state.CurrentPageFootnoteIds.Clear();
                    state.FootnoteReservedHeight = 0;
                    options.MarginBottom = state.BaseMarginBottom;
                    state.CurrentPage = state.Doc.AddPage(options.PageWidth, options.PageHeight);
                    state.CurrentY = options.PageHeight - options.MarginTop;
                    isFirstRow = true; // new page: draw top border again
                    // Do not repeat a header while still inside the header block.
                    for (var hri = 0; hri < headerCount && rowIndex >= headerCount; hri++)
                    {
                        var hrow = table.Rows[hri];
                        var hrowHeight = rowHeights[hri];
                        if (!hrow.HeightExact)
                            hrowHeight = Math.Max(hrowHeight, CalculateRowInlineImageFloorHeight(hrow, colWidths, cellPaddingH, cellPaddingV));
                        DrawOneTableRow(hrow, hri, hrowHeight, false, ref isFirstRow);
                    }
                }
            }

            DrawOneTableRow(row, rowIndex, rowHeight, isLastRow, ref isFirstRow);
        }

        // After table, add spacing to prevent the next paragraph's text from
        // overlapping with table cell content.  Table cells position the first
        // text baseline at (cellTop - fontSize), leaving only
        // (lineHeight - fontSize + cellPaddingV) between the last baseline and
        // the row bottom.  For text-only rows the gap can be as small as ~1 pt,
        // while image-heavy rows naturally provide a large gap.  Compute the
        // natural gap for the last row and add a deficit only when needed.
        if (table.Rows.Count > 0)
        {
            var lastRowIdx = table.Rows.Count - 1;
            var lastRow = table.Rows[lastRowIdx];
            var lastRowHeight = rowHeights[lastRowIdx];
            float maxTextContentH = 0;
            var colIdx2 = lastRow.GridBefore;
            for (var ci = 0; ci < lastRow.Cells.Count && colIdx2 < colWidths.Length; ci++)
            {
                var cell = lastRow.Cells[ci];
                var span = cell.GridSpan;
                var cw = colWidths[colIdx2];
                for (var s = 1; s < span && colIdx2 + s < colWidths.Length; s++)
                    cw += colWidths[colIdx2 + s];
                colIdx2 += span;
                if (!cell.IsVMergeContinue)
                {
                    // Only consider cells that contain visible text –
                    // image-only cells do not contribute a text baseline
                    // near the row bottom and should not shrink the gap.
                    var hasText = false;
                    foreach (var p in cell.Paragraphs)
                        foreach (var r in p.Runs)
                            if (!string.IsNullOrEmpty(r.Text)) { hasText = true; break; }
                    if (hasText)
                    {
                        var ch = CalculateCellContentHeight(cell, cw, cellPaddingH, cellPaddingV, options, table.StyleLineSpacing, table.StyleSpacingAfter);
                        maxTextContentH = Math.Max(maxTextContentH, ch);
                    }
                }
            }
            // naturalGap: distance from the tallest *text* cell's content
            // to the row bottom (rowHeight - textContentHeight + cellPaddingV).
            // Image-only cells are excluded so they don't mask a tight text fit.
            var naturalGap = lastRowHeight - maxTextContentH + cellPaddingV;
            // The next paragraph draws text at the baseline (state.CurrentY) and
            // the visual top extends upward by ~fontSize*0.6 (font ascent).  Use
            // fontSize*0.8 as the floor so the text visual top clears the table
            // bottom border with a small gap (~2 pt), matching Word behaviour.
            var minimumPostTableGap = options.SnapToGridInTableCells
                ? options.FontSize * 0.8f
                : options.FontSize * 1.25f;
            var postTableGap = Math.Max(minimumPostTableGap, options.FontSize - naturalGap);
            if (!followedByTable) state.AdvanceY(postTableGap);
        }
        else
        {
            state.AdvanceY(2f);
        }

        // Reset spacing context after table so the next paragraph's SpacingBefore
        // is not collapsed with the pre-table paragraph's SpacingAfter.
        state.LastSpacingAfter = 0;
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    private static void AddFormCheckboxOverlay(PdfPage page, float x,
        float baselineY, float fontSize, PdfColor? color)
    {
        var boxSize = fontSize * 0.72f;
        var left = x + fontSize * 0.08f;
        var bottom = baselineY + fontSize * 0.08f;
        var right = left + boxSize;
        var top = bottom + boxSize;
        var stroke = Math.Max(0.45f, fontSize * 0.06f);
        var boxColor = color ?? PdfColor.Black;

        page.AddOverlayRectangle(x, baselineY - fontSize * 0.18f,
            fontSize, fontSize * 1.15f, PdfColor.White);
        page.AddOverlayLine(left, bottom, right, bottom, boxColor, stroke);
        page.AddOverlayLine(right, bottom, right, top, boxColor, stroke);
        page.AddOverlayLine(right, top, left, top, boxColor, stroke);
        page.AddOverlayLine(left, top, left, bottom, boxColor, stroke);
    }

    private static float[] CalculateTableColumnWidths(DocxTable table, float usableWidth)
    {
        if (table.ColumnWidths.Count > 0)
        {
            var widths = table.ColumnWidths.ToArray();
            var total = widths.Sum();
            if (total <= 0)
            {
                // No valid widths, distribute evenly
                var maxCols = table.Rows.Count > 0 ? table.Rows.Max(r => r.Cells.Count) : 1;
                var cw = usableWidth / maxCols;
                var res = new float[maxCols];
                Array.Fill(res, cw);
                return res;
            }
            // Use actual DOCX widths; scale down proportionally only when they exceed
            // the usable width by more than a small tolerance. Word lets modestly
            // overflowing tables extend past the right margin instead of shrinking
            // declared column widths (e.g. layouts that intentionally overhang the
            // text area to bleed an image past the margin).
            if (total > usableWidth * 1.05f)
            {
                var scale = usableWidth / total;
                for (var i = 0; i < widths.Length; i++)
                    widths[i] *= scale;
            }
            return widths;
        }

        // Determine from cell count
        var maxCols2 = table.Rows.Count > 0 ? table.Rows.Max(r => r.Cells.Count) : 1;
        var colWidth = usableWidth / maxCols2;
        var result = new float[maxCols2];
        Array.Fill(result, colWidth);
        return result;
    }

    private static float CalculateCellContentHeight(DocxTableCell cell, float cellWidth, float cellPaddingH, float cellPaddingV, LayoutSettings options, float styleLineSpacing = -1, float styleSpacingAfter = -1)
    {
        // Honor cell-level top/bottom margin overrides so the calculated
        // content height matches the renderer's effective padding (which
        // uses Math.Max of the cell's own top/bottom margins). Without
        // this, cells with explicit larger margins underestimate height
        // and trigger spurious end-of-cell clipping.
        var effCellTop = cell.CellMarginTop >= 0 ? cell.CellMarginTop : cellPaddingV;
        var effCellBottom = cell.CellMarginBottom >= 0 ? cell.CellMarginBottom : cellPaddingV;
        var effCellPaddingV = Math.Max(effCellTop, effCellBottom);
        // Mirror the renderer's effective horizontal margins: cell-level overrides
        // take priority over the table-level cellPaddingH.  Using only cellPaddingH
        // here (as before) gave a wider textWidth than the renderer actually uses for
        // cells that carry an explicit CellMarginRight/Left, causing the wrap count —
        // and therefore the content height — to be under-estimated.
        var effCellLeft  = cell.CellMarginLeft  >= 0 ? cell.CellMarginLeft  : cellPaddingH;
        var effCellRight = cell.CellMarginRight >= 0 ? cell.CellMarginRight : cellPaddingH;
        if (!options.SnapToGridInTableCells
            && cellWidth is >= 22f and <= 36f
            && effCellLeft + effCellRight > cellWidth * 0.4f)
        {
            effCellLeft = 0;
            effCellRight = 0;
        }
        var cellHeight = effCellPaddingV * 2;
        var cellParas = cell.Paragraphs;
        float lastCellSpacingAfter = 0;
        for (var pi = 0; pi < cellParas.Count; pi++)
        {
            var para = cellParas[pi];
            var isFirstPara = pi == 0;

            // Skip SpacingBefore for the first paragraph in a cell when it is
            // inherited from Normal/docDefault; apply it when explicitly defined
            // by the paragraph or its non-Normal pStyle (e.g. TableHeading).
            bool applySpacingBefore = (!isFirstPara || para.SpacingBeforeExplicit)
                && para.SpacingBefore > 0;
            if (applySpacingBefore && para.SpacingBefore > lastCellSpacingAfter)
                cellHeight += para.SpacingBefore - lastCellSpacingAfter;
            lastCellSpacingAfter = 0;

            const float emuPerPt = 914400f / 72f;
            var hasInlineImages = false;
            foreach (var image in para.Images)
            {
                if (image.IsAnchor) continue;
                hasInlineImages = true;
                var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
                var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;
                var maxImgW = cellWidth - effCellLeft - effCellRight;
                if (imgW > maxImgW)
                    imgH *= maxImgW / imgW;
                cellHeight += imgH + 1f;
            }

            var fontSize = para.FontSize > 0 ? para.FontSize : options.FontSize;
            var dominantRun = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
            var runFontSize = dominantRun?.FontSize > 0 ? dominantRun.FontSize : fontSize;
            var runCharSpacing = dominantRun?.CharSpacing ?? 0f;
            var runBold = dominantRun?.Bold ?? false;
            // Word's line height includes the paragraph mark font size from pPr/rPr/sz —
            // when the mark is larger than the run text, the line grows accordingly.
            var lineMetricFs = runFontSize;
            if (para.FontSize > runFontSize) lineMetricFs = para.FontSize;
            var cellMetricsFactor = !options.SnapToGridInTableCells
                && dominantRun?.FontName != null && IsTallCjkFont(dominantRun.FontName)
                ? LegacyWordTableCjkMetricsFactor
                : GetFontMetricsFactor(dominantRun?.FontName);
            var cellLineSpacingMul = GetLineSpacingMultiple(
                para, styleLineSpacing > 0 ? styleLineSpacing : options.LineSpacing);
            var lineHeight = ApplyLineSpacingRule(para, lineMetricFs * cellMetricsFactor * cellLineSpacingMul);

            // Snap line height to document grid when active (CJK line grid)
            if (options.SnapToGridInTableCells && options.GridLinePitch > 0 && para.SnapToGrid && !IsTaiwanKaiFont(dominantRun?.FontName) && !(para.LineSpacingAbsolute && para.LineSpacingExact))
            {
                var gridPitch = options.GridLinePitch;
                lineHeight = Math.Max(gridPitch, MathF.Ceiling(lineHeight / gridPitch) * gridPitch);
            }

            var textWidth = cellWidth - effCellLeft - effCellRight;
            var text = AddInterScriptSpacing(string.Concat(para.Runs.Select(r => r.Text)), para.AutoSpaceDE, para.AutoSpaceDN);

            // Apply SpacingAfter for all paragraphs (explicit paragraph/style wins; table style overrides docDefaults)
            float ResolveSpAfter(DocxParagraph p)
            {
                if (p.SpacingAfterExplicit && p.SpacingAfter >= 0) return p.SpacingAfter;
                if (styleSpacingAfter >= 0) return styleSpacingAfter;
                return p.SpacingAfter > 0 ? p.SpacingAfter : 0f;
            }

            if (string.IsNullOrEmpty(text))
            {
                // Only add line height when no inline images were rendered
                // (inline images already account for the paragraph's vertical space)
                if (!hasInlineImages)
                    cellHeight += lineHeight;
                var emptyAfter = ResolveSpAfter(para);
                if (emptyAfter > 0)
                    cellHeight += emptyAfter;
                lastCellSpacingAfter = emptyAfter;
                continue;
            }

            // Use Calibri widths only when the run font is Calibri-like;
            // wide sans-serif fonts (e.g. Montserrat) need Helvetica-based estimation.
            var cellUseCalibri = options.UseCalibriWidths
                && !IsWideSansSerifFont(dominantRun?.FontName)
                && !IsTaiwanKaiFont(dominantRun?.FontName);
            s_overrideWidths = GetFontOverrideWidths(dominantRun?.FontName);
            s_wideSansSerifFont = IsWideSansSerifFont(dominantRun?.FontName) && s_overrideWidths == null;
            s_taiwanKaiFont = IsTaiwanKaiFont(dominantRun?.FontName);
            s_serifRunInCalibri = cellUseCalibri && !s_serifFont && IsSerifFont(dominantRun?.FontName);
            var legacyNarrowCjkTolerance = !options.SnapToGridInTableCells
                && cellWidth is >= 22f and <= 36f
                && ContainsCjk(text)
                ? runFontSize * 0.4f
                : 0f;
            var lines = WordWrap(text, textWidth + legacyNarrowCjkTolerance,
                textWidth + legacyNarrowCjkTolerance, runFontSize, null, runBold,
                runCharSpacing, cellUseCalibri);
            s_overrideWidths = null;
            s_wideSansSerifFont = false;
            s_taiwanKaiFont = false;
            s_serifRunInCalibri = false;
            // Mirror the renderer's first-line ascent drop: the baseline of the
            // first text line in a cell is placed at (cellTop - effPaddingV - ascRatio*fontSize)
            // rather than the normal (cellTop - effPaddingV - fontSize), so the
            // extra (ascRatio - 1) * fontSize must be included in the height budget.
            if (isFirstPara)
            {
                var ascRatio = GetCellFirstLineAscentRatio(dominantRun?.FontName);
                if (ascRatio > 1.0f)
                    cellHeight += (ascRatio - 1.0f) * runFontSize;
            }
            cellHeight += lines.Count * lineHeight;
            var textAfter = ResolveSpAfter(para);
            if (textAfter > 0)
                cellHeight += textAfter;
            lastCellSpacingAfter = textAfter;
        }
        return cellHeight;
    }

    private static float CalculateRowHeight(DocxTableRow row, float[] colWidths, float cellPaddingH, float cellPaddingV, LayoutSettings options, float styleLineSpacing = -1, float styleSpacingAfter = -1)
    {
        // Use table style line spacing for minimum row height
        // (tables often define single spacing via style, e.g. TableGrid line=240).
        var minLineSpacing = options.LineSpacing;
        if (styleLineSpacing > 0)
            minLineSpacing = styleLineSpacing;
        else if (row.Cells.Count > 0 && row.Cells[0].Paragraphs.Count > 0)
        {
            var firstPara = row.Cells[0].Paragraphs[0];
            if (firstPara.LineSpacing > 0 && !firstPara.LineSpacingAbsolute)
                minLineSpacing = firstPara.LineSpacing;
        }
        var maxHeight = 0f;

        var colIdx = row.GridBefore;
        for (var cellIdx = 0; cellIdx < row.Cells.Count && colIdx < colWidths.Length; cellIdx++)
        {
            var cell = row.Cells[cellIdx];
            var span = cell.GridSpan;

            var cellWidth = colWidths[colIdx];
            for (var s = 1; s < span && colIdx + s < colWidths.Length; s++)
                cellWidth += colWidths[colIdx + s];

            colIdx += span;

            if (cell.IsVMergeContinue || cell.IsVMergeRestart)
                continue;

            var cellHeight = CalculateCellContentHeight(cell, cellWidth, cellPaddingH, cellPaddingV, options, styleLineSpacing, styleSpacingAfter);
            maxHeight = Math.Max(maxHeight, cellHeight);
        }

        return maxHeight > 0
            ? maxHeight
            : options.FontSize * FontMetricsFactor * minLineSpacing + cellPaddingV * 2;
    }

    private static float CalculateRowInlineImageFloorHeight(DocxTableRow row, float[] colWidths, float cellPaddingH, float cellPaddingV)
    {
        const float emuPerPt = 914400f / 72f;
        var maxHeight = 0f;
        var colIdx = row.GridBefore;

        for (var cellIdx = 0; cellIdx < row.Cells.Count && colIdx < colWidths.Length; cellIdx++)
        {
            var cell = row.Cells[cellIdx];
            var span = Math.Max(1, cell.GridSpan);

            var cellWidth = colWidths[colIdx];
            for (var s = 1; s < span && colIdx + s < colWidths.Length; s++)
                cellWidth += colWidths[colIdx + s];

            colIdx += span;

            if (cell.IsVMergeContinue)
                continue;

            var cellImageHeight = 0f;
            foreach (var para in cell.Paragraphs)
            {
                foreach (var image in para.Images)
                {
                    if (image.IsAnchor)
                        continue;

                    var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 100f;
                    var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 75f;
                    var maxImgW = Math.Max(1f, cellWidth - cellPaddingH * 2);
                    if (imgW > maxImgW)
                        imgH *= maxImgW / imgW;

                    cellImageHeight += imgH + 1f;
                }
            }

            if (cellImageHeight > 0)
                maxHeight = Math.Max(maxHeight, cellImageHeight + cellPaddingV * 2);
        }

        return maxHeight;
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static DocxTable? ReadTable(XElement tblElement, Dictionary<string, DocxStyleInfo> styles,
        Dictionary<string, DocxNumberingDef> numbering, Dictionary<string, string> relationships, ZipArchive archive,
        string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null,
        Dictionary<string, DocxTableStyleInfo>? tableStyles = null)
    {
        var rows = new List<DocxTableRow>();

        // Read table properties (borders, column widths)
        var tblPr = tblElement.Element(W + "tblPr");
        var tblGrid = tblElement.Element(W + "tblGrid");
        var columnWidths = new List<float>();

        // Read table-level cell margins
        float cellMarginLeft = 5.4f, cellMarginRight = 5.4f, cellMarginTop = 0f, cellMarginBottom = 0f;
        float cellSpacing = 0f;
        var tableAlignment = "left";
        var tblJc = tblPr?.Element(W + "jc")?.Attribute(W + "val")?.Value;
        if (!string.IsNullOrEmpty(tblJc))
            tableAlignment = tblJc;
        var tblCellSpacingEl = tblPr?.Element(W + "tblCellSpacing");
        if (tblCellSpacingEl != null
            && int.TryParse(tblCellSpacingEl.Attribute(W + "w")?.Value, out var tcs)
            && tcs > 0)
        {
            cellSpacing = tcs / 20f;
        }
        // Table indent (tblInd)
        float tableIndentLeft = 0;
        bool tableIndentExplicit = false;
        var tblIndEl = tblPr?.Element(W + "tblInd");
        if (tblIndEl != null && int.TryParse(tblIndEl.Attribute(W + "w")?.Value, out var tblIndW))
        {
            tableIndentLeft = tblIndW / 20f;
            tableIndentExplicit = true;
        }
        var tblCellMar = tblPr?.Element(W + "tblCellMar");
        if (tblCellMar != null)
        {
            if (int.TryParse(tblCellMar.Element(W + "left")?.Attribute(W + "w")?.Value, out var ml))
                cellMarginLeft = ml / 20f;
            if (int.TryParse(tblCellMar.Element(W + "right")?.Attribute(W + "w")?.Value, out var mr))
                cellMarginRight = mr / 20f;
            if (int.TryParse(tblCellMar.Element(W + "top")?.Attribute(W + "w")?.Value, out var mt))
                cellMarginTop = mt / 20f;
            if (int.TryParse(tblCellMar.Element(W + "bottom")?.Attribute(W + "w")?.Value, out var mb))
                cellMarginBottom = mb / 20f;
        }

        // Resolve table style
        var tblStyleVal = tblPr?.Element(W + "tblStyle")?.Attribute(W + "val")?.Value;
        DocxTableStyleInfo? tblStyleInfo = null;
        if (!string.IsNullOrEmpty(tblStyleVal) && tableStyles != null)
            tableStyles.TryGetValue(tblStyleVal, out tblStyleInfo);

        // Apply style-level cell margins (if not explicitly set on the table)
        if (tblCellMar == null && tblStyleInfo != null)
        {
            if (tblStyleInfo.CellMarginLeft >= 0) cellMarginLeft = tblStyleInfo.CellMarginLeft;
            if (tblStyleInfo.CellMarginRight >= 0) cellMarginRight = tblStyleInfo.CellMarginRight;
            if (tblStyleInfo.CellMarginTop >= 0) cellMarginTop = tblStyleInfo.CellMarginTop;
            if (tblStyleInfo.CellMarginBottom >= 0) cellMarginBottom = tblStyleInfo.CellMarginBottom;
        }

        // Detect whether the table has visible borders
        var hasBorders = tblStyleInfo?.HasBorders ?? false;
        if (!string.IsNullOrEmpty(tblStyleVal) && tblStyleVal.Contains("Grid", StringComparison.OrdinalIgnoreCase))
            hasBorders = true;
        var tblBorders = tblPr?.Element(W + "tblBorders");
        if (tblBorders != null)
        {
            // Explicit tblBorders overrides style-level default
            hasBorders = false;
            foreach (var side in new[] { "top", "bottom", "left", "right", "insideH", "insideV" })
            {
                var val = tblBorders.Element(W + side)?.Attribute(W + "val")?.Value;
                if (!string.IsNullOrEmpty(val) && val != "none" && val != "nil")
                    hasBorders = true;
            }
        }

        // Read tblLook for banding
        var tblLook = tblPr?.Element(W + "tblLook");
        var noHBand = tblLook?.Attribute(W + "noHBand")?.Value == "1";
        var firstRowLook = tblLook?.Attribute(W + "firstRow")?.Value == "1";
        var firstColLook = tblLook?.Attribute(W + "firstColumn")?.Value == "1";
        if (tblGrid != null)
        {
            foreach (var col in tblGrid.Elements(W + "gridCol"))
            {
                if (int.TryParse(col.Attribute(W + "w")?.Value, out var w))
                    columnWidths.Add(w / 20f); // twips to points
                else
                    columnWidths.Add(72f); // default 1 inch
            }
        }

        var rowIndex = 0;
        foreach (var tr in tblElement.Elements(W + "tr"))
        {
            var cells = new List<DocxTableCell>();

            // Read row height from trPr
            float rowHeight = 0;
            bool rowHeightExact = false;
            int gridBefore = 0;
            var trPr = tr.Element(W + "trPr");
            var trHeightEl = trPr?.Element(W + "trHeight");
            if (trHeightEl != null && int.TryParse(trHeightEl.Attribute(W + "val")?.Value, out var rh))
            {
                var heightRule = trHeightEl.Attribute(W + "hRule")?.Value;
                rowHeightExact = heightRule == "exact";
                // OOXML: absent hRule defaults to "atLeast" — apply all non-zero row heights.
                if (rowHeightExact || heightRule == "atLeast" || heightRule == null)
                    rowHeight = rh / 20f; // twips to points
            }

            // Parse gridBefore: number of grid columns to skip before first cell
            var gridBeforeEl = trPr?.Element(W + "gridBefore");
            if (gridBeforeEl != null && int.TryParse(gridBeforeEl.Attribute(W + "val")?.Value, out var gbVal))
                gridBefore = gbVal;

            // Parse tblHeader: marks this row as a repeating header row
            var isHeaderRow = trPr?.Element(W + "tblHeader") != null;

            int cellIdx = 0;
            foreach (var tc in UnwrapSdt(tr.Elements()).Where(e => e.Name == W + "tc"))
            {
                var cellParagraphs = new List<DocxParagraph>();
                foreach (var child in UnwrapSdt(tc.Elements()))
                {
                    if (child.Name == W + "p")
                    {
                        var para = ReadParagraph(child, styles, numbering, relationships, archive, null, defaultLatinFontName, defaultEastAsiaFontName);
                        if (para != null)
                            cellParagraphs.Add(para);
                    }
                    else if (child.Name == W + "tbl")
                    {
                        // Flatten nested table: join each row's cell text into a single paragraph
                        foreach (var nestedTr in child.Elements(W + "tr"))
                        {
                            var rowRuns = new List<DocxRun>();
                            foreach (var nestedTc in nestedTr.Elements(W + "tc"))
                            {
                                foreach (var nestedP in nestedTc.Elements(W + "p"))
                                {
                                    var para = ReadParagraph(nestedP, styles, numbering, relationships, archive, null, defaultLatinFontName, defaultEastAsiaFontName);
                                    if (para != null)
                                    {
                                        if (rowRuns.Count > 0)
                                            rowRuns.Add(new DocxRun(" "));
                                        rowRuns.AddRange(para.Runs);
                                    }
                                }
                            }
                            if (rowRuns.Count > 0)
                                cellParagraphs.Add(new DocxParagraph(rowRuns, []));
                        }
                    }
                }

                // Read cell properties
                var tcPr = tc.Element(W + "tcPr");
                float cellWidth = 0;
                int gridSpan = 1;
                PdfColor? shading = null;
                DocxBorders? cellBorders = null;
                bool isVMergeContinue = false;
                bool isVMergeRestart = false;
                string verticalAlignment = "top";
                float tcMarTop = -1f;
                float tcMarBottom = -1f;
                float tcMarLeft = -1f;
                float tcMarRight = -1f;

                if (tcPr != null)
                {
                    // Detect vertical merge continuation
                    var vMergeEl = tcPr.Element(W + "vMerge");
                    if (vMergeEl != null)
                    {
                        var vMergeVal = vMergeEl.Attribute(W + "val")?.Value;
                        // vMerge with no val or val!="restart" means continuation
                        if (string.IsNullOrEmpty(vMergeVal) || vMergeVal != "restart")
                            isVMergeContinue = true;
                        else
                            isVMergeRestart = true;
                    }
                    var wEl = tcPr.Element(W + "tcW");
                    if (wEl != null && int.TryParse(wEl.Attribute(W + "w")?.Value, out var cw))
                        cellWidth = cw / 20f;

                    var gsEl = tcPr.Element(W + "gridSpan");
                    if (gsEl != null && int.TryParse(gsEl.Attribute(W + "val")?.Value, out var gs))
                        gridSpan = gs;

                    var shdEl = tcPr.Element(W + "shd");
                    if (shdEl != null)
                    {
                        var fill = shdEl.Attribute(W + "fill")?.Value;
                        if (!string.IsNullOrEmpty(fill) && fill != "auto")
                            shading = PdfColor.FromHex(fill);
                    }

                    var tcBorders = tcPr.Element(W + "tcBorders");
                    if (tcBorders != null)
                    {
                        // Use AllowNil here so an explicit w:val="nil"/"none" at the cell
                        // level produces the Width=0 sentinel that suppresses the inherited
                        // table-level border (instead of being indistinguishable from "edge
                        // not specified", which would let the table border win).
                        cellBorders = new DocxBorders(
                            Top: ReadBorderEdgeAllowNil(tcBorders.Element(W + "top")),
                            Bottom: ReadBorderEdgeAllowNil(tcBorders.Element(W + "bottom")),
                            Left: ReadBorderEdgeAllowNil(tcBorders.Element(W + "left")),
                            Right: ReadBorderEdgeAllowNil(tcBorders.Element(W + "right"))
                        );
                    }

                    var vAlignEl = tcPr.Element(W + "vAlign");
                    if (vAlignEl != null)
                    {
                        var va = vAlignEl.Attribute(W + "val")?.Value;
                        if (!string.IsNullOrEmpty(va))
                            verticalAlignment = va;
                    }

                    // Per-cell margins (tcMar)
                    var tcMarEl = tcPr.Element(W + "tcMar");
                    if (tcMarEl != null)
                    {
                        var topEl = tcMarEl.Element(W + "top");
                        if (topEl != null && int.TryParse(topEl.Attribute(W + "w")?.Value, out var mt))
                            tcMarTop = mt / 20f;
                        var bottomEl = tcMarEl.Element(W + "bottom");
                        if (bottomEl != null && int.TryParse(bottomEl.Attribute(W + "w")?.Value, out var mb))
                            tcMarBottom = mb / 20f;
                        var leftEl = tcMarEl.Element(W + "left") ?? tcMarEl.Element(W + "start");
                        if (leftEl != null && int.TryParse(leftEl.Attribute(W + "w")?.Value, out var ml))
                            tcMarLeft = ml / 20f;
                        var rightEl = tcMarEl.Element(W + "right") ?? tcMarEl.Element(W + "end");
                        if (rightEl != null && int.TryParse(rightEl.Attribute(W + "w")?.Value, out var mr))
                            tcMarRight = mr / 20f;
                    }
                }

                // Apply table style: band shading and conditional formatting borders
                if (tblStyleInfo != null)
                {
                    var isFirstRow = firstRowLook && rowIndex == 0;
                    var isFirstCol = firstColLook && cellIdx == 0;
                    // Determine band: rows after the (optional) header alternate band1 (odd) / band2 (even).
                    int bandIndex = -1;
                    if (!noHBand && !isFirstRow)
                        bandIndex = firstRowLook ? rowIndex - 1 : rowIndex;
                    var isBand1Horz = bandIndex >= 0 && bandIndex % 2 == 0;
                    var isBand2Horz = bandIndex >= 0 && bandIndex % 2 == 1;

                    if (shading == null && bandIndex >= 0)
                    {
                        if (isBand1Horz && tblStyleInfo.Band1HorzShading != null)
                            shading = tblStyleInfo.Band1HorzShading;
                        else if (isBand2Horz && tblStyleInfo.Band2HorzShading != null)
                            shading = tblStyleInfo.Band2HorzShading;
                    }
                    if (cellBorders == null)
                    {
                        // Per OOXML precedence (low->high): wholeTable, bands, firstCol/lastCol,
                        // firstRow/lastRow.  firstRow wins over firstCol on the top-left cell.
                        // We layer band borders first, then overlay firstCol/firstRow on top.
                        DocxBorders? layered = null;
                        if (isBand1Horz && tblStyleInfo.Band1HorzBorders != null)
                            layered = tblStyleInfo.Band1HorzBorders;
                        else if (isBand2Horz && tblStyleInfo.Band2HorzBorders != null)
                            layered = tblStyleInfo.Band2HorzBorders;

                        if (isFirstRow && tblStyleInfo.FirstRowBorders != null)
                            layered = MergeBorders(layered, tblStyleInfo.FirstRowBorders);
                        else if (isFirstCol && tblStyleInfo.FirstColBorders != null)
                            layered = MergeBorders(layered, tblStyleInfo.FirstColBorders);

                        cellBorders = layered;
                    }
                }

                cells.Add(new DocxTableCell(cellParagraphs, cellWidth, gridSpan, shading, cellBorders, isVMergeContinue, isVMergeRestart, verticalAlignment,
                    tcMarTop, tcMarBottom, tcMarLeft, tcMarRight));
                cellIdx++;
            }

            // Infer gridBefore when not explicitly set: if the row has fewer cells
            // than grid columns and the first cell's width matches a later grid column
            if (gridBefore == 0 && columnWidths.Count > 0 && cells.Count > 0)
            {
                var totalSpan = 0;
                foreach (var c in cells) totalSpan += c.GridSpan;
                if (totalSpan < columnWidths.Count && cells[0].Width > 0)
                {
                    // First cell's width doesn't match gridCol[0]: scan for matching column
                    if (Math.Abs(columnWidths[0] - cells[0].Width) > 2f)
                    {
                        for (int gi = 1; gi < columnWidths.Count; gi++)
                        {
                            if (Math.Abs(columnWidths[gi] - cells[0].Width) < 2f)
                            {
                                gridBefore = gi;
                                break;
                            }
                        }
                    }
                }
            }

            rows.Add(new DocxTableRow(cells, rowHeight, rowHeightExact, gridBefore, isHeaderRow));
            rowIndex++;
        }

        // Resolve table-level border edges (style then explicit override)
        DocxBorderEdge? finalBorderTop = tblStyleInfo?.BorderTop;
        DocxBorderEdge? finalBorderBottom = tblStyleInfo?.BorderBottom;
        DocxBorderEdge? finalBorderLeft = tblStyleInfo?.BorderLeft;
        DocxBorderEdge? finalBorderRight = tblStyleInfo?.BorderRight;
        DocxBorderEdge? finalInsideH = tblStyleInfo?.BorderInsideH;
        DocxBorderEdge? finalInsideV = tblStyleInfo?.BorderInsideV;
        if (tblBorders != null)
        {
            var ot = ReadBorderEdge(tblBorders.Element(W + "top"));
            var ob = ReadBorderEdge(tblBorders.Element(W + "bottom"));
            var ol = ReadBorderEdge(tblBorders.Element(W + "left"));
            var or2 = ReadBorderEdge(tblBorders.Element(W + "right"));
            var oih = ReadBorderEdge(tblBorders.Element(W + "insideH"));
            var oiv = ReadBorderEdge(tblBorders.Element(W + "insideV"));
            if (ot != null) finalBorderTop = ot;
            if (ob != null) finalBorderBottom = ob;
            if (ol != null) finalBorderLeft = ol;
            if (or2 != null) finalBorderRight = or2;
            if (oih != null) finalInsideH = oih;
            if (oiv != null) finalInsideV = oiv;
        }

        return new DocxTable(rows, columnWidths, hasBorders, cellMarginLeft, cellMarginRight, cellMarginTop, cellMarginBottom, tableAlignment,
            finalInsideH, finalInsideV, finalBorderTop, finalBorderBottom, finalBorderLeft, finalBorderRight,
            StyleLineSpacing: tblStyleInfo?.ParagraphLineSpacing ?? -1,
            StyleSpacingAfter: tblStyleInfo?.ParagraphSpacingAfter ?? -1,
            IndentLeft: tableIndentLeft,
            IndentLeftExplicit: tableIndentExplicit,
            CellSpacing: cellSpacing);
    }
}

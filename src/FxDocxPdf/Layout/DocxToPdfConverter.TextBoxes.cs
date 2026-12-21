// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    /// <summary>
    /// Renders floating text boxes at their absolute positions on the page the host
    /// paragraph started on.  wrapNone boxes do not affect the normal document flow;
    /// page- or margin-anchored wrapTopAndBottom boxes register their band as a
    /// <see cref="RenderState.WrapObstacles"/> entry so the flow resumes below the box.
    /// </summary>
    private static void RenderFloatingTextBoxes(RenderState state, List<DocxFloatingTextBox> boxes,
        DocxParagraph hostParagraph, float paragraphY)
    {
        // A host paragraph that ends with a page break has already moved the flow to
        // the next page; anchor the boxes to the page the paragraph started on.
        var page = state.LastParagraphPage ?? state.CurrentPage;
        if (page == null) return;
        var options = state.Options;
        var hostPageIdx = -1;
        for (int i = 0; i < state.Doc.Pages.Count; i++)
        {
            if (state.Doc.Pages[i] == page) { hostPageIdx = i; break; }
        }
        if (hostPageIdx < 0) return;

        var hostFontSize = hostParagraph.FontSize > 0 ? hostParagraph.FontSize : options.FontSize;
        var hostRun = hostParagraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
        if (hostRun?.FontSize > 0)
            hostFontSize = hostRun.FontSize;
        var hostFontName = hostRun?.FontName ?? hostParagraph.ParagraphFontName;
        var hostLineTopY = paragraphY + hostFontSize * GetTopOfPageAscentRatio(
            hostFontName, ResolveLineSpacingMul(hostParagraph, options));

        foreach (var box in boxes)
        {
            // Convert DOCX coordinates (origin top-left) to PDF (origin bottom-left)
            var usableW = options.PageWidth - options.MarginLeft - options.MarginRight;

            // A text box inside a wpg group is aligned by the whole group frame; its own
            // rectangle is then offset inside that frame.
            var frameWidth = box.AnchorWidthPt > 0 ? box.AnchorWidthPt : box.WidthPt;
            var frameHeight = box.AnchorHeightPt > 0 ? box.AnchorHeightPt : box.HeightPt;

            // Horizontal positioning with alignment support
            float boxLeft;
            if (box.HAlign != null)
            {
                var refWidth = box.HRelativeFrom == "page" ? options.PageWidth : usableW;
                var refLeft = box.HRelativeFrom == "page" ? 0f : options.MarginLeft;
                boxLeft = box.HAlign switch
                {
                    "center" => refLeft + (refWidth - frameWidth) / 2,
                    "right" => refLeft + refWidth - frameWidth,
                    _ => refLeft // left
                };
            }
            else if (box.HPct != null)
            {
                var onPage = box.HRelativeFrom == "page";
                var refLeft = onPage ? 0f : options.MarginLeft;
                var refWidth = onPage ? options.PageWidth : usableW;
                boxLeft = refLeft + (float)box.HPct.Value * refWidth;
            }
            else
            {
                boxLeft = box.HRelativeFrom == "page"
                    ? box.XPt
                    : options.MarginLeft + box.XPt;
            }

            // Vertical positioning with cross-page support
            var targetPage = page;
            float boxTop;
            if (box.VAlign != null)
            {
                var refHeight = box.VRelativeFrom == "page" ? options.PageHeight
                    : options.PageHeight - options.MarginTop - options.MarginBottom;
                var refTop = box.VRelativeFrom == "page" ? options.PageHeight
                    : options.PageHeight - options.MarginTop;
                boxTop = box.VAlign switch
                {
                    "center" => refTop - (refHeight - frameHeight) / 2,
                    "bottom" => refTop - refHeight + frameHeight,
                    _ => refTop // top
                };
            }
            else if (box.VRelativeFrom is "paragraph" or "line")
            {
                // Compute position in continuous document space to handle cross-page textboxes
                var contentHeight = options.PageHeight - options.MarginTop - options.MarginBottom;
                var contentTop = options.PageHeight - options.MarginTop;
                var anchorReferenceY = box.AnchorAtParagraphTop
                    ? state.CurrentParagraphTopY
                    : box.VRelativeFrom == "paragraph" ? hostLineTopY : paragraphY;
                var hostDistFromTop = contentTop - anchorReferenceY;
                var continuousY = hostPageIdx * contentHeight + hostDistFromTop + box.YPt;
                if (continuousY < 0) continuousY = 0;
                var targetIdx = (int)(continuousY / contentHeight);
                if (targetIdx >= state.Doc.Pages.Count)
                    targetIdx = state.Doc.Pages.Count - 1;
                var offsetInPage = continuousY - targetIdx * contentHeight;
                boxTop = contentTop - offsetInPage;
                targetPage = state.Doc.Pages[targetIdx];
            }
            else if (box.VRelativeFrom == "page")
            {
                boxTop = options.PageHeight - box.YPt;
            }
            else // margin
            {
                boxTop = options.PageHeight - options.MarginTop - box.YPt;
            }

            // Move from the group frame's top-left to this text box's own rectangle.
            boxLeft += box.ChildOffsetXPt;
            boxTop -= box.ChildOffsetYPt;

            // wrapTopAndBottom: text may not flow beside the box (LibreOffice's
            // WrapTextMode_NONE claims both margins in sw/source/core/text/txtfly.cxx).
            // Record the band as an obstacle so every following paragraph start on
            // that page checks its own first line against it, and move the flow
            // below the band right away using the host paragraph's metrics.
            if (box.IsWrapTopBottom)
            {
                state.WrapObstacles ??= new List<(PdfPage Page, float TopY, float BottomY)>();
                state.WrapObstacles.Add((targetPage, boxTop, boxTop - box.HeightPt));
                var nextLineHeight = state.LastLineHeight > 0
                    ? state.LastLineHeight
                    : hostFontSize * GetFontMetricsFactor(hostFontName);
                var nextAscent = options.GridLinePitch > 0 && hostParagraph.SnapToGrid
                    ? GetGridAscentOffset(nextLineHeight, hostFontSize, hostFontName)
                    : hostFontSize * GetTopOfPageAscentRatio(hostFontName, ResolveLineSpacingMul(hostParagraph, options));
                state.AvoidWrapObstacles(nextAscent, Math.Max(0f, nextLineHeight - nextAscent));
            }

            // Render fill background if present
            if (box.FillColor is { } fill)
            {
                targetPage.AddRectangle(boxLeft, boxTop - box.HeightPt, box.WidthPt, box.HeightPt, fill);
            }

            // Render border if present
            if (box.Border is { } tb)
            {
                var tbLeft = boxLeft;
                var tbRight = tbLeft + box.WidthPt;
                var tbTop = boxTop;
                var tbBottom = tbTop - box.HeightPt;
                targetPage.AddLine(tbLeft, tbTop, tbRight, tbTop, tb.Color, tb.LineWidth);
                targetPage.AddLine(tbLeft, tbBottom, tbRight, tbBottom, tb.Color, tb.LineWidth);
                targetPage.AddLine(tbLeft, tbTop, tbLeft, tbBottom, tb.Color, tb.LineWidth);
                targetPage.AddLine(tbRight, tbTop, tbRight, tbBottom, tb.Color, tb.LineWidth);
            }

            // Render text content at absolute position.
            // Offset baseline down from boxTop by the first line's font size + top inset
            // so text sits inside the textbox boundary, not on its edge.
            var firstFontSize = box.Paragraphs.FirstOrDefault()?.FontSize ?? 0;
            if (box.Paragraphs.Count > 0)
            {
                var firstRunsMax = box.Paragraphs[0].Runs.Where(r => r.FontSize > 0).Select(r => r.FontSize).DefaultIfEmpty(0f).Max();
                if (firstRunsMax > firstFontSize) firstFontSize = firstRunsMax;
            }
            if (firstFontSize <= 0) firstFontSize = options.FontSize;
            var topInset = box.TopInsetPt;
            var currentY = boxTop - firstFontSize * 0.8f - topInset;
            foreach (var para in box.Paragraphs)
            {
                // Use paragraph font size, but prefer run-level size when larger (runs may override inherited style size)
                var fontSize = para.FontSize > 0 ? para.FontSize : options.FontSize;
                if (para.Runs.Count > 0)
                {
                    var maxRunFs = para.Runs.Where(r => r.FontSize > 0).Select(r => r.FontSize).DefaultIfEmpty(0f).Max();
                    if (maxRunFs > fontSize) fontSize = maxRunFs;
                }
                var paraRunFont = para.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName;
                var lineSpacingMul = GetLineSpacingMultiple(para, options.LineSpacing);
                var lineHeight = ApplyLineSpacingRule(
                    para, fontSize * GetFontMetricsFactor(paraRunFont) * lineSpacingMul);

                if (para.Runs.Count == 0)
                {
                    if (para.Images.Count > 0)
                    {
                        const float emuPerPoint = 914400f / 72f;
                        foreach (var image in para.Images.Where(image => !image.IsAnchor))
                        {
                            var imageWidth = image.WidthEmu > 0 ? image.WidthEmu / emuPerPoint : 100f;
                            var imageHeight = image.HeightEmu > 0 ? image.HeightEmu / emuPerPoint : 75f;
                            var maxImageWidth = Math.Max(1f, box.WidthPt - box.LeftInsetPt * 2);
                            if (imageWidth > maxImageWidth)
                            {
                                var scale = maxImageWidth / imageWidth;
                                imageWidth *= scale;
                                imageHeight *= scale;
                            }
                            var imageX = boxLeft + box.LeftInsetPt;
                            if (para.Alignment == "center")
                                imageX += (maxImageWidth - imageWidth) / 2;
                            else if (para.Alignment == "right")
                                imageX += maxImageWidth - imageWidth;
                            targetPage.AddImage(image.Content, imageX,
                                boxTop - box.TopInsetPt - imageHeight, imageWidth, imageHeight);
                        }
                        currentY = boxTop - box.TopInsetPt - para.Images
                            .Where(image => !image.IsAnchor)
                            .Sum(image => image.HeightEmu > 0 ? image.HeightEmu / emuPerPoint : 75f) - 1f;
                        continue;
                    }
                    currentY -= lineHeight;
                    continue;
                }

                // Simple text rendering at absolute position
                var fullText = string.Concat(para.Runs.Select(r => r.Text));
                if (string.IsNullOrWhiteSpace(fullText))
                {
                    currentY -= lineHeight;
                    continue;
                }

                // Use the first run's formatting as representative
                var color = para.Color ?? para.Runs.FirstOrDefault()?.Color;
                var bold = para.Bold || (para.Runs.FirstOrDefault()?.Bold ?? false);
                var italic = para.Italic || (para.Runs.FirstOrDefault()?.Italic ?? false);

                // Wrap text within the box width (minus left/right insets)
                var leftInset = box.LeftInsetPt;
                var textAreaWidth = (box.WidthPt > 0 ? box.WidthPt : state.UsableWidth) - box.TextRectTrimPt;
                var maxWidth = textAreaWidth - leftInset - (box.RightInsetPt ?? leftInset);
                if (maxWidth < 10) maxWidth = box.WidthPt > 0 ? box.WidthPt : state.UsableWidth;
                // Use Calibri widths only when the text box paragraph actually uses Calibri;
                // other fonts (e.g. Century Gothic) have different glyph widths.
                var boxUseCalibri = options.UseCalibriWidths
                    && (string.IsNullOrEmpty(paraRunFont) || paraRunFont.Contains("Calibri", StringComparison.OrdinalIgnoreCase));
                s_overrideWidths = GetFontOverrideWidths(paraRunFont);
                var lines = WordWrap(fullText, maxWidth, maxWidth, fontSize,
                    para.TabStops, useCalibriWidths: boxUseCalibri);
                s_overrideWidths = null;

                foreach (var line in lines)
                {
                    var x = boxLeft + leftInset;
                    if (para.Alignment == "center")
                    {
                        // Use Helvetica widths for positioning: PDF renders with Helvetica,
                        // so Calibri estimates can misalign center/right text.
                        var textWidth = EstimateWrapTextWidth(line, fontSize, bold, 0, useCalibriWidths: false);
                        x = boxLeft + leftInset + (maxWidth - textWidth) / 2;
                    }
                    else if (para.Alignment == "right")
                    {
                        var textWidth = EstimateWrapTextWidth(line, fontSize, bold, 0, useCalibriWidths: false);
                        x = boxLeft + leftInset + maxWidth - textWidth;
                    }
                    targetPage.AddText(line, x, currentY, fontSize, color, bold: bold, italic: italic, preferredFontName: paraRunFont);
                    currentY -= lineHeight;
                }
            }
        }
    }

    /// <summary>
    /// Renders connector lines (straightConnector1, line shapes) as absolute-positioned lines.
    /// </summary>
    private static void RenderConnectorLines(RenderState state, List<DocxConnectorLine> lines, float paragraphY)
    {
        var page = state.CurrentPage;
        if (page == null) return;
        var options = state.Options;
        var hostPageIdx = -1;
        for (int i = 0; i < state.Doc.Pages.Count; i++)
        {
            if (state.Doc.Pages[i] == page) { hostPageIdx = i; break; }
        }
        if (hostPageIdx < 0) return;

        var contentHeight = options.PageHeight - options.MarginTop - options.MarginBottom;
        var contentTop = options.PageHeight - options.MarginTop;

        foreach (var conn in lines)
        {
            // Convert DOCX coords to PDF coords
            float pdfX1, pdfY1, pdfX2, pdfY2;

            if (conn.HRelativeFrom == "page")
            {
                pdfX1 = conn.X1Pt;
                pdfX2 = conn.X2Pt;
            }
            else // column or margin
            {
                pdfX1 = options.MarginLeft + conn.X1Pt;
                pdfX2 = options.MarginLeft + conn.X2Pt;
            }

            var targetPage = page;
            if (conn.VRelativeFrom is "paragraph" or "line")
            {
                var hostDistFromTop = contentTop - paragraphY;
                var cy1 = hostPageIdx * contentHeight + hostDistFromTop + conn.Y1Pt;
                var cy2 = hostPageIdx * contentHeight + hostDistFromTop + conn.Y2Pt;
                var targetIdx1 = (int)(cy1 / contentHeight);
                if (targetIdx1 >= state.Doc.Pages.Count) targetIdx1 = state.Doc.Pages.Count - 1;
                if (targetIdx1 < 0) targetIdx1 = 0;
                pdfY1 = contentTop - (cy1 - targetIdx1 * contentHeight);
                pdfY2 = contentTop - (cy2 - targetIdx1 * contentHeight);
                targetPage = state.Doc.Pages[targetIdx1];
            }
            else if (conn.VRelativeFrom == "page")
            {
                pdfY1 = options.PageHeight - conn.Y1Pt;
                pdfY2 = options.PageHeight - conn.Y2Pt;
            }
            else // margin
            {
                pdfY1 = contentTop - conn.Y1Pt;
                pdfY2 = contentTop - conn.Y2Pt;
            }

            targetPage.AddLine(pdfX1, pdfY1, pdfX2, pdfY2, conn.Color, conn.LineWidthPt, conn.DashPattern);

            // Render arrow heads as small filled triangles
            if (conn.HasTailArrow)
            {
                RenderArrowHead(targetPage, pdfX1, pdfY1, pdfX2, pdfY2, conn.LineWidthPt, conn.Color);
            }
            if (conn.HasHeadArrow)
            {
                RenderArrowHead(targetPage, pdfX2, pdfY2, pdfX1, pdfY1, conn.LineWidthPt, conn.Color);
            }
        }
    }

    /// <summary>Renders a filled triangle arrow head at (toX, toY) pointing from (fromX, fromY).</summary>
    private static void RenderArrowHead(PdfPage page, float fromX, float fromY, float toX, float toY, float lineWidth, PdfColor color)
    {
        var arrowLen = Math.Max(lineWidth * 4, 6f);
        var arrowHalfW = arrowLen * 0.4f;
        var dx = toX - fromX;
        var dy = toY - fromY;
        var len = (float)Math.Sqrt(dx * dx + dy * dy);
        if (len < 0.01f) return;
        var ux = dx / len;
        var uy = dy / len;
        // Perpendicular
        var px = -uy;
        var py = ux;
        // Triangle points: tip at (toX,toY), base offset back along the line
        var bx = toX - ux * arrowLen;
        var by = toY - uy * arrowLen;
        var points = new List<PdfPoint>
        {
            new PdfPoint(toX, toY),
            new PdfPoint(bx + px * arrowHalfW, by + py * arrowHalfW),
            new PdfPoint(bx - px * arrowHalfW, by - py * arrowHalfW)
        };
        page.AddPolygon(points, color);
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Paragraph rendering ─────────────────────────────────────────────

    private static void RenderParagraph(RenderState state, DocxParagraph paragraph, bool followedByTable = false,
        DocxParagraph? nextParagraph = null)
    {
        // Handle page break before
        if (paragraph.HasPageBreakBefore)
            state.ForceNewPage();

        var options = state.Options;
        var fontSize = paragraph.FontSize > 0 ? paragraph.FontSize : options.FontSize;
        // Font metrics factor: single-spaced line height ≈ fontSize × FontMetricsFactor
        // Use font-specific factor based on the dominant run font, falling back to
        // the paragraph mark font (pPr/rPr/rFonts) for empty paragraphs.
        var paraFontName = paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName
                        ?? paragraph.ParagraphFontName;
        var metricsFactor = GetFontMetricsFactor(paraFontName);
        // CJK fonts have taller ascent+descent ratios.  Apply the CJK-specific
        // factor for TOC paragraphs (TOC1-9) using auto line spacing so that the
        // table of contents page-break position matches the reference.  Limited
        // to TOC styles to avoid cumulative height growth in body text pages.
        if (paragraph.LineSpacing <= 0 && paraFontName != null && IsCjkFont(paraFontName)
            && IsTocStyle(paragraph.StyleId))
            metricsFactor = FontMetricsFactorCJK;
        var lineSpacingMul = GetLineSpacingMultiple(paragraph, options.LineSpacing);
        // Use maximum run font size for line height when runs specify larger sizes
        // than the paragraph default (e.g. title text with run-level sz=48 but no
        // paragraph-level font size). Prevents text overlap on hard line breaks.
        // Word ignores font size of empty runs and tab-only runs (no glyphs that
        // contribute vertical metrics).  Without this, a leading 14pt `<w:tab/>`
        // run inflates a visible 12pt body line by ~17%.  Whitespace runs (real
        // spaces) DO contribute — Word renders space glyphs at the run's font
        // size, so they keep their full vertical metrics.
        var effectiveFs = fontSize;
        foreach (var run in paragraph.Runs)
        {
            var runFs = run.FontSize > 0 ? run.FontSize : fontSize;
            if (runFs <= effectiveFs) continue;
            var rt = run.Text;
            bool tabOnly = !string.IsNullOrEmpty(rt);
            if (tabOnly)
            {
                for (int ci = 0; ci < rt.Length; ci++)
                {
                    if (rt[ci] != '\t') { tabOnly = false; break; }
                }
            }
            if (string.IsNullOrEmpty(rt) || tabOnly) continue;
            effectiveFs = runFs;
        }
        var lineHeight = ApplyLineSpacingRule(paragraph, effectiveFs * metricsFactor * lineSpacingMul);

        var isLargeCjkTitle = IsLargeCjkTitle(paragraph);
        var isCenteredCjkGridHeading = state.IsTopOfPage
            && paragraph.Alignment == "center"
            && fontSize >= 14f
            && paragraph.Runs.Sum(run => run.Text.Length) <= 12
            && paragraph.Runs.Any(run => ContainsCjk(run.Text));
        if (isLargeCjkTitle && !paragraph.LineSpacingAbsolute)
            lineHeight = Math.Max(lineHeight, fontSize * 1.47f);

        // Snap to document grid when active (CJK line grid)
        if (options.GridLinePitch > 0 && paragraph.SnapToGrid)
        {
            var gridPitch = options.GridLinePitch;
            if (paragraph.LineSpacing == 0)
            {
                // Auto-spaced: snap natural line height up to a multiple of the
                // grid pitch, matching Word's snap-to-grid behaviour.  For CJK
                // fonts, the natural line height (fontSize × CJK metrics factor)
                // can push 14pt body text or 18pt headings into 2 grid cells —
                // Word centres the glyph within that taller cell, producing the
                // characteristic generous spacing seen in CJK documents.
                var maxFs = fontSize;
                foreach (var run in paragraph.Runs)
                {
                    var runFs = run.FontSize > 0 ? run.FontSize : fontSize;
                    if (runFs > maxFs) maxFs = runFs;
                }
                var gridFontName = paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName
                                ?? paragraph.ParagraphFontName;
                // Only KaiTi/SimSun-family fonts are reliably "tall" enough to
                // need the CJK metrics factor when deciding snap-to-grid cell
                // count.  Taiwan/HK fonts (DFKai-SB, PMingLiU, Microsoft JhengHei)
                // and Yu/Meiryo Japanese fonts have tighter built-in line metrics
                // and only need the raw font size for the snap calculation —
                // applying the 1.29 factor to them spuriously doubles cells in
                // documents like nthu_article.docx.
                var isTallCjk = gridFontName != null && IsTallCjkFont(gridFontName);
                if (isTallCjk)
                {
                    var natural = maxFs * FontMetricsFactorCJK;
                    lineHeight = Math.Max(gridPitch, MathF.Ceiling(natural / gridPitch) * gridPitch);
                }
                else
                {
                    // Pre-existing rule: snap to a single grid cell for fonts
                    // that fit, otherwise keep the natural line height (multiple
                    // cells but without the CJK 1.29 inflation).
                    if (MathF.Ceiling(maxFs / gridPitch) > 1)
                        lineHeight = Math.Max(gridPitch, lineHeight);
                    else
                        lineHeight = gridPitch;
                }
            }
            else if (!paragraph.LineSpacingAbsolute)
            {
                // In CJK document-grid layouts, explicit auto line spacing is
                // applied against the grid pitch, not the raw font metrics.
                // Example: w:line="360" (1.5x) with linePitch=312 twips is
                // 15.6pt * 1.5 = 23.4pt in LibreOffice/Word output.
                lineHeight = Math.Max(lineHeight, gridPitch * paragraph.LineSpacing);
                if (isLargeCjkTitle || isCenteredCjkGridHeading)
                {
                    var naturalTitleHeight = fontSize * FontMetricsFactorCJK;
                    lineHeight = Math.Max(lineHeight,
                        MathF.Ceiling(naturalTitleHeight / gridPitch) * gridPitch);
                }
            }
            else if (paragraph.LineSpacingAbsolute && !paragraph.LineSpacingExact)
            {
                // Snap atLeast line spacing to the nearest grid line.
                // Exact line spacing (lineRule="exact") is honoured as-is.
                lineHeight = Math.Max(gridPitch, MathF.Ceiling(lineHeight / gridPitch) * gridPitch);
            }
        }

        // Apply spacing before with collapsing: the space between adjacent
        // paragraphs is max(spacingAfter_prev, spacingBefore_current), matching
        // Word/LibreOffice behavior.  Since spacingAfter was already applied by
        // the previous paragraph, only add the excess (if any).
        var spacingBefore = paragraph.SpacingBefore > 0 ? paragraph.SpacingBefore : 0;
        // Word/LibreOffice apply explicit pStyle SpacingBefore on the very first
        // paragraph of the document (e.g. Invoice ContactInfo with w:before=520),
        // but suppress it on first-paragraph-after-page/section-break to avoid
        // cascading layout shifts in long multi-section documents.
        bool isVeryFirstParagraph = state.IsTopOfPage && !state.HasRenderedAnyContent;
        if (isLargeCjkTitle && isVeryFirstParagraph)
            spacingBefore += 30f;
        if (spacingBefore > 0 && (!state.IsTopOfPage || paragraph.ForceSpacingBefore
            || (isVeryFirstParagraph && paragraph.SpacingBeforeExplicit)))
        {
            var extraBefore = options.CollapseParagraphSpacing
                && !(paragraph.Runs.Count == 0 && paragraph.Images.Count == 0 && paragraph.Borders != null)
                ? spacingBefore - state.LastSpacingAfter
                : spacingBefore;
            if (extraBefore > 0)
            {
                if (isVeryFirstParagraph)
                    state.CurrentY -= extraBefore;
                else
                    state.AdvanceY(extraBefore);
            }
        }

        // Word saves lastRenderedPageBreak as cached pagination, not as an
        // authoring page-break directive. Use it only as a keep-together hint:
        // when the current paragraph would not fit in the remaining page space,
        // move the whole paragraph to the next page. If it still fits, ignore the
        // stale hint so documents opened/saved with different pagination do not
        // get spurious page breaks.
        if (paragraph.HasLastRenderedPageBreak && state.CurrentPage != null && !state.IsTopOfPage)
        {
            if (state.SuppressNextLastRenderedPageBreak)
            {
                state.SuppressNextLastRenderedPageBreak = false;
            }
            else if (ShouldHonorLastRenderedPageBreak(paragraph, state, fontSize, lineHeight))
            {
                state.ForceNewPage();
            }
        }

        // Detect "line-spacer" host paragraphs: empty paragraphs whose only visual
        // content is a small wrapNone floating textbox that visually fits within a
        // single line of the paragraph and is anchored at ~0 vertical offset.  In
        // Word these paragraphs DO consume their line height (the textbox occupies
        // the empty line).  Larger floating overlays are handled by the
        // isFloatingAnchorOnlyParagraph branch below, where the line height is
        // suppressed because the overlay is positioned absolutely.
        var isLineSpacerAnchorHost =
            paragraph.Runs.Count == 0
            && paragraph.Images.Count == 0
            && paragraph.Shading == null
            && (paragraph.Shapes == null || paragraph.Shapes.Count == 0)
            && (paragraph.ConnectorLines == null || paragraph.ConnectorLines.Count == 0)
            && paragraph.FloatingTextBoxes is { Count: > 0 }
            && paragraph.FloatingTextBoxes.All(b =>
                Math.Abs(b.YPt) <= lineHeight
                && b.HeightPt <= lineHeight * 1.5f);

        // Handle empty paragraphs before EnsurePage — they don't produce visible content
        // and should not force a new page (avoids spurious trailing pages).
        if (paragraph.Runs.Count == 0 && paragraph.Images.Count == 0 && paragraph.Shading == null
            && (paragraph.Shapes == null || paragraph.Shapes.Count == 0)
            && ((paragraph.FloatingTextBoxes == null || paragraph.FloatingTextBoxes.Count == 0) || isLineSpacerAnchorHost)
            && (paragraph.ConnectorLines == null || paragraph.ConnectorLines.Count == 0))
        {

            // Record start position so floating textboxes anchored to this
            // empty paragraph use the correct Y (before advancing by lineHeight).
            // Word's vRelativeFrom="paragraph" measures from the line-box top,
            // while state.CurrentY is the next baseline. Offset upward by
            // (lineHeight - fontSize) to approximate the paragraph top.
            var baselineToTopOffset = lineHeight - fontSize;
            if (baselineToTopOffset < 0) baselineToTopOffset = 0;
            state.LastParagraphStartY = state.CurrentY + baselineToTopOffset;

            var emptyBorderWidth = paragraph.Borders?.Bottom?.Width ?? 0f;
            var totalEmptyAdvance = Math.Max(0f, lineHeight - emptyBorderWidth);
            var spacingAfterEmpty = paragraph.SpacingAfter >= 0 ? paragraph.SpacingAfter : 0f;
            totalEmptyAdvance += spacingAfterEmpty;

            if (state.CurrentPage != null)
            {
                // At top of page, add an ascent offset for the paragraph mark so
                // that empty paragraphs consume the same initial space as non-empty
                // ones.  Without this, a leading empty paragraph's height starts
                // directly at the margin instead of being offset by the mark's
                // ascent, causing subsequent content to sit too high.
                if (state.IsTopOfPage)
                {
                    var emptyAscentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                        ? GetGridAscentOffset(lineHeight, fontSize, paraFontName)
                        : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
                    state.AdvanceY(emptyAscentOffset);
                }
                var emptyLineAscent = options.GridLinePitch > 0 && paragraph.SnapToGrid
                    ? GetGridAscentOffset(lineHeight, fontSize, paraFontName)
                    : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
                state.AvoidWrapObstacles(emptyLineAscent, Math.Max(0f, totalEmptyAdvance - emptyLineAscent));
                RenderParagraphBorders(state, paragraph, state.CurrentY, state.CurrentY, isEmptyParagraph: true);
                state.AdvanceY(totalEmptyAdvance);
                // If the empty paragraph pushed past the bottom margin, accumulate
                // the overflow as pending vertical space for the next page so that
                // spacing from empty paragraphs is preserved across page breaks.
                if (state.CurrentY < state.Options.MarginBottom)
                {
                    var overflow = state.Options.MarginBottom - state.CurrentY;
                    state.PendingVerticalSpace += overflow;
                    state.CurrentY = state.Options.MarginBottom;
                }
            }
            else
            {
                // No page yet — accumulate as pending space
                state.PendingVerticalSpace += totalEmptyAdvance;
            }
            state.LastLineHeight = lineHeight;
            state.LastFontSize = fontSize;
            state.LastSpacingAfter = spacingAfterEmpty;
            state.LastParagraphWasEmpty = true;
            if (options.GridLinePitch > 0 && paragraph.SnapToGrid && !(paragraph.LineSpacingAbsolute && paragraph.LineSpacingExact))
            {
                state.LastGridFirstLineAscent = GetGridAscentOffset(lineHeight, fontSize, paraFontName);
                state.LastGridAscentExcess = 0;
            }
            else
            {
                state.LastGridAscentExcess = 0;
                state.LastGridFirstLineAscent = 0;
            }
            if (paragraph.HasPageBreakAfter)
                state.ForceNewPage();
            return;
        }

        // Ghost paragraph: wrapNone textbox flow paragraph that advances Y for layout
        // but doesn't render visible text (the floating overlay handles visual rendering).
        if (paragraph.IsTextBoxFlow)
        {
            state.EnsurePage();
            if (state.IsTopOfPage)
            {
                var ghostAscentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                    ? GetGridAscentOffset(lineHeight, fontSize, paraFontName)
                    : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
                state.AdvanceY(ghostAscentOffset);
            }
            state.LastParagraphStartY = state.CurrentY;

            // Compute how many lines the text would occupy and advance Y accordingly
            var fullText = string.Concat(paragraph.Runs.Select(r => r.Text));
            if (!string.IsNullOrEmpty(fullText))
            {
                var ghostAvailableWidth = paragraph.TextBoxWidth > 0 ? paragraph.TextBoxWidth : state.UsableWidth;
                var lines = WordWrap(fullText, ghostAvailableWidth, ghostAvailableWidth, fontSize,
                    paragraph.TabStops, useCalibriWidths: options.UseCalibriWidths);
                state.AdvanceY(lines.Count * lineHeight);
            }
            else
            {
                state.AdvanceY(lineHeight);
            }
            var spacingAfterGhost = paragraph.SpacingAfter >= 0 ? paragraph.SpacingAfter : 0f;
            state.AdvanceY(spacingAfterGhost);
            state.LastSpacingAfter = spacingAfterGhost;
            return;
        }

        state.EnsurePage();

        // Paragraphs that host only behindDoc images render the images for
        // deferred drawing but still consume vertical space based on the
        // paragraph mark's font size (matching Word's behaviour).
        if (paragraph.Runs.Count == 0
            && paragraph.Images.Count > 0 && paragraph.Images.All(img => img.IsBehindDoc)
            && (paragraph.Shapes == null || paragraph.Shapes.Count == 0))
        {
            // Capture paragraph-top Y before the ascent offset so behindDoc
            // images anchored at positionV=0 relativeFrom="paragraph" align with
            // the actual top of the paragraph (i.e., the top margin when this is
            // the first paragraph on the page), not the text baseline.
            var paragraphTopY = state.CurrentY;
            // At top of page, apply the ascent offset so the first line's visual
            // top aligns with the top margin (matching the empty-paragraph branch
            // above).  Without this the paragraph mark "line" would straddle the
            // margin and following paragraphs would sit too high on the page.
            if (state.IsTopOfPage)
            {
                var ascentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                    ? GetGridAscentOffset(lineHeight, fontSize, paraFontName)
                    : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
                state.AdvanceY(ascentOffset);
            }
            var baselineToTopOffset = lineHeight - fontSize;
            if (baselineToTopOffset < 0) baselineToTopOffset = 0;
            state.LastParagraphStartY = paragraphTopY + baselineToTopOffset;
            var savedY = state.CurrentY;
            state.CurrentY = paragraphTopY;
            foreach (var image in paragraph.Images)
                RenderImage(state, image, paragraph.Alignment);
            state.CurrentY = savedY;
            var sa = paragraph.SpacingAfter >= 0 ? paragraph.SpacingAfter : 0f;
            state.AdvanceY(lineHeight + sa);
            state.LastLineHeight = lineHeight;
            state.LastFontSize = fontSize;
            state.LastSpacingAfter = sa;
            state.LastParagraphWasEmpty = true;
            if (paragraph.HasPageBreakAfter)
                state.ForceNewPage();
            return;
        }

        // At top of page, offset by font ascent so text visual top aligns with margin.
        // When a document grid is active, center the text within the first grid cell
        // so the baseline position matches LibreOffice's CJK line grid placement.
        var wasTopOfPage = state.IsTopOfPage;
        float currentGridAscent = 0f;
        if (options.GridLinePitch > 0 && paragraph.SnapToGrid)
        {
            currentGridAscent = GetGridAscentOffset(lineHeight, fontSize, paraFontName);
        }
        // Capture the paragraph TOP (line-box top) before the ascent advance so
        // anchored images using positionV relativeFrom="paragraph" can be placed
        // relative to the paragraph's visual top edge — Word measures these
        // anchors from the line-box top, not the baseline.
        state.CurrentParagraphTopY = state.CurrentY;
        // Skip top-of-page ascent offset for shape-only paragraphs (behindDoc drawing
        // groups anchored absolutely). They have no baseline to place and should not
        // push following content down — matches Word/LibreOffice behaviour.
        var isShapeOnlyTopPage = paragraph.Shapes is { Count: > 0 } && paragraph.Images.Count == 0 && paragraph.Runs.Count == 0;
        if (state.IsTopOfPage && !isShapeOnlyTopPage)
        {
            var ascentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                ? currentGridAscent
                : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
            state.AdvanceY(ascentOffset);
        }

        // Grid-snapped paragraphs centre each line in its grid cell.  When the
        // ascent of this paragraph differs from the previous one (typically
        // different font sizes sharing the same cell height), the previous
        // paragraph's final AdvanceY(lineHeight) lands at lastCellTop + lineHeight
        // + lastAscent — i.e., we are `lastAscent` past the new cell top.  Adjust
        // by (newAscent - lastAscent) so this paragraph's first line baseline lands
        // at newCellTop + newAscent.
        // Scoped to KaiTi/SimSun-family CJK fonts: those use the new
        // descent-aware ascent formula and benefit from this compensation.
        // Other fonts (Latin, Taiwan/HK CJK) use the legacy ascent formula whose
        // baseline placement is already correct without compensation, and where
        // applying it accumulates errors across mixed-size paragraphs separated
        // by spacing (e.g., nthu_article).
        if (!wasTopOfPage && options.GridLinePitch > 0 && paragraph.SnapToGrid
            && state.LastGridFirstLineAscent > 0 && currentGridAscent > 0
            && paraFontName != null && IsTallCjkFont(paraFontName))
        {
            state.AdvanceY(currentGridAscent - state.LastGridFirstLineAscent);
        }

        // When a paragraph's auto line height exceeds the previous paragraph's line
        // height DUE TO A LARGER FONT, the baseline distance must match the larger
        // value to prevent text overlap (e.g., 36pt text following a 16pt
        // paragraph).  Skip this compensation when the previous paragraph was empty,
        // as empty paragraphs have no visible content that could overlap.
        // Also skip when only the line-spacing multiplier changed (same/smaller
        // font): the natural line-box already accommodates the new spacing and
        // adding more would over-pad the gap (Word does NOT add this leading on a
        // pure line-spacing change — e.g., a 14pt body paragraph at line=276 (1.15x)
        // followed by another 14pt list paragraph at line=360 (1.5x)).
        // Compute the previous paragraph's effective font size (max of
        // LastFontSize tracker; falls back to current effectiveFs when unknown).
        var lastEffFsForGate = state.LastFontSize;
        var currEffFsForGate = fontSize;
        foreach (var run in paragraph.Runs)
        {
            var runFs = run.FontSize > 0 ? run.FontSize : fontSize;
            if (runFs > currEffFsForGate) currEffFsForGate = runFs;
        }
        if (!wasTopOfPage && !paragraph.LineSpacingAbsolute && state.LastLineHeight > 0
            && lineHeight > state.LastLineHeight && !state.LastParagraphWasEmpty
            && currEffFsForGate > lastEffFsForGate + 0.01f)
        {
            state.AdvanceY(lineHeight - state.LastLineHeight);
        }
        // Mirror compensation when the next paragraph's font SHRINKS: Word places
        // the new baseline closer to the previous one because each line slot's
        // baseline sits ~54% down its own slot — so the baseline-to-baseline
        // distance at a paragraph boundary is roughly
        //   prevLineHeight * (1 - r) + currLineHeight * r   (r ≈ 0.541)
        // rather than the full prevLineHeight that AdvanceY(lineHeight) at the
        // end of the previous paragraph applied.  The required additional shift
        // is therefore (currLineHeight - prevLineHeight) * r — negative for
        // shrink.  Verified against "Template for MSc Thesis.docx" page 2 where
        // a 14pt → 12pt list-paragraph transition needs a ~-1.9pt correction.
        // Gated symmetrically with the grow case above to limit scope.
        else if (!wasTopOfPage && !paragraph.LineSpacingAbsolute && state.LastLineHeight > 0
            && lineHeight < state.LastLineHeight && !state.LastParagraphWasEmpty
            && currEffFsForGate < lastEffFsForGate - 0.01f)
        {
            state.AdvanceY((lineHeight - state.LastLineHeight) * 0.541f);
        }

        // Keep the first line out of any wrapTopAndBottom band on this page.  Move the
        // captured paragraph top by the same amount so paragraph-relative anchors
        // stay attached to the line that actually starts the paragraph.
        var firstLineAscent = currentGridAscent > 0
            ? currentGridAscent
            : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
        if (paragraph.Borders?.Top is { } topBorder)
            state.AdvanceY(topBorder.Space + topBorder.Width * (topBorder.Style == "double" ? 3f : 1f));
        var yBeforeObstacles = state.CurrentY;
        var changedFlowContext = state.AvoidWrapObstacles(
            firstLineAscent, Math.Max(0f, lineHeight - firstLineAscent));
        state.CurrentParagraphTopY = changedFlowContext
            ? state.CurrentY + firstLineAscent
            : state.CurrentParagraphTopY - (yBeforeObstacles - state.CurrentY);

        // Track paragraph start position for borders and floating textboxes
        var paragraphStartY = state.CurrentY;
        state.LastParagraphStartY = paragraphStartY;

        // Calculate available width considering indentation
        var indentLeft = paragraph.IndentLeft;
        var indentRight = paragraph.IndentRight;
        var availableWidth = state.UsableWidth - indentLeft - indentRight;
        var x = options.MarginLeft + indentLeft;

        // Prevent orphaned list labels: if the first text line won't fit on
        // this page, force a new page before rendering the label so the
        // number/bullet stays together with its content.
        if ((paragraph.IsBulletList || paragraph.IsNumberedList) && paragraph.ListText != null
            && state.CurrentPage != null && !state.IsTopOfPage
            && state.CurrentY - lineHeight < state.Options.MarginBottom)
        {
            state.ForceNewPage();
            state.EnsurePage();
            var ascentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                ? GetGridAscentOffset(lineHeight, fontSize, paraFontName)
                : fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options));
            state.AdvanceY(ascentOffset);
            paragraphStartY = state.CurrentY;
            state.LastParagraphStartY = paragraphStartY;
        }

        // Render list bullet/number
        float listLabelOverflow = 0f;
        if ((paragraph.IsBulletList || paragraph.IsNumberedList) && paragraph.ListText != null)
        {
            // Use the paragraph's first run font so the list label shares the same
            // embedded font slot as the body text, keeping identical ascent metrics
            // and preventing text-extraction Y-offset splits. If the numbering level
            // declares an explicit symbol font (Wingdings/Symbol etc.), prefer it so
            // codepoints like U+27A2 (mapped from Wingdings F0D8) render with the
            // correct outlined arrowhead glyph rather than a fallback emoji-symbol
            // font's heavier filled glyph.
            var listFont = !string.IsNullOrEmpty(paragraph.ListFontName)
                ? paragraph.ListFontName
                : paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName;

            if (paragraph.IndentFirstLine < 0)
            {
                // Hanging indent from DOCX: number at outdented position, body text at indentLeft
                var numberX = options.MarginLeft + paragraph.IndentLeft + paragraph.IndentFirstLine;
                bool suffIsTab = !string.Equals(paragraph.ListSuff, "nothing", StringComparison.OrdinalIgnoreCase)
                              && !string.Equals(paragraph.ListSuff, "space", StringComparison.OrdinalIgnoreCase);
                bool autoTabAfterLabel = !paragraph.HasExplicitListIndent && suffIsTab;
                state.CurrentPage!.AddText(paragraph.ListText, numberX, state.CurrentY, fontSize, preferredFontName: listFont, bold: paragraph.ListTextBold);
                // If the rendered list label would overflow the hanging-indent slot
                // and overlap the body text, mirror Word's behaviour: advance the body
                // to max(label_end, num_tab_pos). The num-aligned tab override only
                // applies when the label is actually wider than the indent slot.
                var labelWidth = EstimateTextWidth(paragraph.ListText, fontSize);
                var labelEnd = numberX + labelWidth;
                var bodyX = options.MarginLeft + paragraph.IndentLeft;
                // Use a tolerance: EstimateTextWidth (Helvetica metrics) over-estimates
                // CJK/Calibri-rendered ASCII digits by ~10% (digit width 556 vs ~500),
                // so a 2pt floor avoids falsely triggering the num-tab snap for labels
                // that fit the indent slot in actual rendered metrics (e.g. "5、","8、").
                //
                // Additionally, when the paragraph did NOT explicitly set its own
                // pPr/ind (left/hanging) — i.e., it inherits the list indent from the
                // numbering definition or paragraph style — Word always applies the
                // auto-numbering suffix tab: after the level text, body text snaps to
                // the next default tab stop greater than labelEnd. This produces the
                // characteristic "label  body" gap seen in CJK numbered lists like
                // "五、 目次" where the label fits inside the indent slot but Word
                // still inserts a tab gap.
                //
                // OOXML w:suff overrides this: "space" or "nothing" suppress the
                // auto-tab, making body text follow the level number immediately.
                if (labelEnd > bodyX + 2f || autoTabAfterLabel)
                {
                    var target = labelEnd;
                    if (paragraph.ListTabStop.HasValue)
                    {
                        var tabbedX = options.MarginLeft + paragraph.ListTabStop.Value;
                        if (tabbedX > labelEnd)
                            target = tabbedX;
                    }
                    // Word's tab-suffix on auto-numbering: after the level text, a tab
                    // advances to the numbering level's explicit "num" tab. Ordinary
                    // paragraph tab stops only affect explicit tabs in paragraph text.
                    // Word does not fall back to document-level default tab stops here;
                    // without a num tab, body text follows the rendered label.
                    // (Verified against Word for Microsoft 365 output: a CJK numbered
                    // list paragraph "%1、" with japaneseCounting and ind left=510
                    // hanging=510 renders "一、判断题" with the body flush against the
                    // level text rather than snapping to the next 21pt default stop.)
                    listLabelOverflow = target - bodyX;
                }
            }
            else
            {
                // Fallback: hardcoded list indent when no hanging indent is specified
                if (paragraph.IndentLeft > 0)
                {
                    // Style already provides left indentation (e.g. ListParagraph)
                    // Place the label to the left of the text body without reducing available width
                    var numberX = options.MarginLeft + Math.Max(0, paragraph.IndentLeft - 18f);
                    state.CurrentPage!.AddText(paragraph.ListText, numberX, state.CurrentY, fontSize, preferredFontName: listFont, bold: paragraph.ListTextBold);
                    // x and availableWidth remain unchanged (indentLeft already accounts for list)
                }
                else
                {
                    var listIndent = 18f * (paragraph.ListLevel + 1);
                    state.CurrentPage!.AddText(paragraph.ListText, x + listIndent - 12f, state.CurrentY, fontSize, preferredFontName: listFont, bold: paragraph.ListTextBold);
                    x += listIndent;
                    availableWidth -= listIndent;
                }
            }
        }

        // First line indent. Hanging indent (IndentFirstLine < 0) outdents the first
        // line to the left of the body text, except when the paragraph already renders
        // a bullet/number at that outdented position (handled above) — in which case
        // the body first line stays at x.
        var hasListLabel = (paragraph.IsBulletList || paragraph.IsNumberedList) && paragraph.ListText != null;
        var effectiveFirstLineIndent = hasListLabel && paragraph.IndentFirstLine < 0
            ? 0f
            : paragraph.IndentFirstLine;
        var firstLineX = x + effectiveFirstLineIndent;
        var firstLineWidth = availableWidth - effectiveFirstLineIndent;

        // If the rendered list label overflowed its hanging-indent slot, push the
        // first-line body text right to mirror Word's auto-numbered tab behaviour.
        if (listLabelOverflow > 0f)
        {
            firstLineX += listLabelOverflow;
            firstLineWidth -= listLabelOverflow;
        }

        // For justified text (jc="both"), use the natural Calibri width for wrapping.
        // The per-character Calibri width table provides sufficient accuracy for
        // line-break matching without additional width reduction.
        // Add small CJK tolerance: CJK fonts may render fullwidth characters
        // slightly narrower than the 1000-unit estimate, preventing unnecessary wraps.
        var wrapFirstLineWidth = firstLineWidth + 0.5f;
        var wrapAvailableWidth = availableWidth + 0.5f;

        // Numbered justified paragraphs in DOCX references tend to wrap slightly
        // earlier than our baseline estimation. Apply a tiny, localized reduction
        // so long lines (like affidavit items 1/2/3) break closer to reference.
        if (paragraph.Alignment == "both" && paragraph.IsNumberedList)
        {
            var numberedBothWrapScale = GetDynamicNumberedWrapScale(paragraph);
            wrapFirstLineWidth *= numberedBothWrapScale;
            wrapAvailableWidth *= numberedBothWrapScale;
        }

        if (followedByTable && paragraph.LineSpacingExact && paragraph.LineSpacing > 0
            && paragraph.SpacingAfter <= 0 && paragraph.Images.Count == 0)
        {
            var headingText = AddInterScriptSpacing(string.Concat(paragraph.Runs.Select(r => r.Text)), paragraph.AutoSpaceDE, paragraph.AutoSpaceDN);
            if (!string.IsNullOrWhiteSpace(headingText))
            {
                var headingUseCalibri = options.UseCalibriWidths
                    && !IsWideSansSerifFont(paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text))?.FontName);
                var headingLines = WordWrap(headingText, wrapFirstLineWidth, wrapAvailableWidth, fontSize,
                    paragraph.TabStops, useCalibriWidths: headingUseCalibri);
                if (headingLines.Count == 1)
                    lineHeight = Math.Min(lineHeight, Math.Max(2f, fontSize * 0.25f));
            }
        }

        // Render images first (inline images), defer wrapTopAndBottom to after text
        List<DocxImage>? deferredWrapTBImages = null;
        float deferredImagesTotalHeight = 0;
        foreach (var image in paragraph.Images)
        {
            if (image.IsWrapTopBottom)
            {
                deferredWrapTBImages ??= new List<DocxImage>();
                deferredWrapTBImages.Add(image);
                const float emuPt = 914400f / 72f;
                var imgH = image.HeightEmu > 0 ? image.HeightEmu / emuPt : 150f;
                var imgW = image.WidthEmu > 0 ? image.WidthEmu / emuPt : 200f;
                if (imgW > state.UsableWidth) imgH *= state.UsableWidth / imgW;
                deferredImagesTotalHeight += imgH + 1f;
                continue;
            }
            var inlineImageOffset = paragraph.Runs.Count == 0 && !image.IsAnchor
                ? fontSize * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options))
                : 0f;
            RenderImage(state, image, paragraph.Alignment, inlineImageOffset);
        }

        // Proactive page break: if text + deferred wrapTopAndBottom images
        // won't fit on the current page, break before rendering anything.
        if (deferredWrapTBImages != null && state.CurrentPage != null && !state.IsTopOfPage)
        {
            var neededHeight = lineHeight + deferredImagesTotalHeight;
            if (state.CurrentY - neededHeight < state.Options.MarginBottom)
                state.ForceNewPage();
        }

        // Render anchor shapes (filled rectangles behind text)
        if (paragraph.Shapes is { Count: > 0 })
        {
            foreach (var shape in paragraph.Shapes)
            {
                RenderShape(state, shape);
            }
        }

        // Render paragraph background shading
        if (paragraph.Shading != null)
        {
            var shadingHeight = lineHeight;
            if (paragraph.Runs.Count > 0)
            {
                var fullText = string.Concat(paragraph.Runs.Select(r => r.Text));
                if (!string.IsNullOrEmpty(fullText))
                {
                    var shadingLines = WordWrap(fullText, wrapFirstLineWidth, wrapAvailableWidth, effectiveFs, paragraph.TabStops, useCalibriWidths: options.UseCalibriWidths);
                    shadingHeight = shadingLines.Count * lineHeight;
                }
            }
            var shadingTop = paragraphStartY + firstLineAscent;
            if (nextParagraph?.Shading != null && paragraph.Borders == null && nextParagraph.Borders == null
                && paragraph.IndentLeft == nextParagraph.IndentLeft && paragraph.IndentRight == nextParagraph.IndentRight
                && !paragraph.HasPageBreakAfter && paragraph.SectionBreak == null && !nextParagraph.HasPageBreakBefore)
            {
                var after = Math.Max(0f, paragraph.SpacingAfter);
                var before = Math.Max(0f, nextParagraph.SpacingBefore);
                var gap = options.CollapseParagraphSpacing ? Math.Max(after, before) : after + before;
                if (paragraphStartY - shadingHeight - gap >= options.MarginBottom + lineHeight)
                    shadingHeight += gap;
            }
            // Word's borderless paragraph shading extends 1.5pt past the text area.
            var shadingPadding = paragraph.Borders == null ? 1.5f : 0f;
            state.CurrentPage!.AddRectangle(x - shadingPadding, shadingTop - shadingHeight,
                availableWidth + shadingPadding * 2, shadingHeight, paragraph.Shading);
        }

        // If paragraph has no text runs, still account for spacing
        if (paragraph.Runs.Count == 0)
        {
            // Only add line height when no inline images were rendered
            // (inline images advance Y themselves via RenderImage).
            // Skip line height for paragraphs that exist solely to host anchor shapes
            // (e.g. behind-doc drawing groups); they are positioned absolutely and
            // should not push subsequent content down.
            // Also skip for paragraphs that only contain behindDoc images — these are
            // rendered behind the document at absolute positions and should not push
            // subsequent content down.
            var isShapeOnlyParagraph = paragraph.Shapes is { Count: > 0 } && paragraph.Images.Count == 0;
            var isBehindDocOnlyParagraph = paragraph.Images.Count > 0 && paragraph.Images.All(img => img.IsBehindDoc);
            // Paragraphs whose only visual content is wrapNone floating textboxes and/or
            // connector lines (anchored shapes that are absolutely positioned overlays)
            // should not consume a line height in the main flow, matching Word's behaviour.
            // A wrapTopAndBottom box is not an overlay: its empty host paragraph still
            // occupies its own line above the box.
            var isFloatingAnchorOnlyParagraph =
                paragraph.Runs.Count == 0
                && paragraph.Images.Count == 0
                && (paragraph.Shapes is null || paragraph.Shapes.Count == 0)
                && paragraph.FloatingTextBoxes?.Any(box => box.IsWrapTopBottom) != true
                && ((paragraph.FloatingTextBoxes is { Count: > 0 })
                    || (paragraph.ConnectorLines is { Count: > 0 }));
            // Paragraphs whose only visual content is wrapNone anchor images
            // (overlay-positioned, like a section opener with a hero image and an
            // anchored decorative shape) should not consume a line height in the
            // main flow. Word treats these images as absolute overlays anchored to
            // the paragraph mark; the paragraph mark itself does not push following
            // content (e.g., the next table/heading) downward.
            var isWrapNoneAnchorOverlayOnlyParagraph =
                paragraph.Runs.Count == 0
                && paragraph.Images.Count > 0
                && paragraph.Images.All(img => img.IsAnchor && !img.IsWrapTopBottom)
                && (paragraph.Shapes is null || paragraph.Shapes.Count == 0);
            // Mixed "ObjectAnchor"-style host paragraph: empty paragraph carrying both
            // wrapNone anchor image(s) AND anchor shape(s) (e.g. hero photo + behindDoc
            // background rectangle on a section opener page). The anchor content is
            // absolutely positioned, but the paragraph mark still consumes one font
            // ascent of vertical space before subsequent flow content (e.g. a table).
            var isObjectAnchorHostParagraph =
                paragraph.Runs.Count == 0
                && paragraph.Images.Count > 0
                && paragraph.Images.All(img => img.IsAnchor && !img.IsWrapTopBottom)
                && paragraph.Shapes is { Count: > 0 };
            if (!isShapeOnlyParagraph && !isBehindDocOnlyParagraph && !isFloatingAnchorOnlyParagraph && !isWrapNoneAnchorOverlayOnlyParagraph && !isObjectAnchorHostParagraph && (paragraph.Images.Count == 0 || !paragraph.Images.Any(img => !img.IsAnchor || img.IsWrapTopBottom)))
                state.AdvanceY(lineHeight);
            else if (isObjectAnchorHostParagraph)
            {
                // Advance by ~lineHeight + an additional half-ascent to land the
                // following table at Word's measured top. Empirically converges
                // the section-opener layout (hero photo + behindDoc background
                // rectangle anchored on a 10pt ObjectAnchor mark) to LibreOffice
                // and Word output for MODERN LIVING-style templates.
                state.AdvanceY(fontSize * 1.43f);
            }

            // Render wrapTopAndBottom images even for empty paragraphs
            foreach (var image in paragraph.Images)
            {
                if (image.IsWrapTopBottom)
                    RenderImage(state, image, paragraph.Alignment);
            }

            // Apply spacing after
            var spacingAfterEmpty = paragraph.SpacingAfter >= 0 ? paragraph.SpacingAfter : 0f;
            state.AdvanceY(spacingAfterEmpty);
            state.LastSpacingAfter = spacingAfterEmpty;
            state.LastParagraphWasEmpty = true;

            // Handle page break after (even for empty paragraphs)
            if (paragraph.HasPageBreakAfter)
                state.ForceNewPage();
            return;
        }

        // Check if runs have varying formatting
        // Merge consecutive runs with identical formatting to reduce text extraction artifacts
        var mergedRuns = MergeConsecutiveRuns(paragraph.Runs, fontSize);

        // Detect column breaks in runs
        var hasColumnBreak = mergedRuns.Any(r => r.IsColumnBreak);

        // If the first run is a column break, advance to next column BEFORE
        // rendering the paragraph text so the content appears in the correct column.
        var columnBreakHandledAtStart = false;
        if (hasColumnBreak && state.ColumnCount > 1
            && mergedRuns.Count > 0 && mergedRuns[0].IsColumnBreak)
        {
            // Remove the leading column-break run so it isn't processed again
            mergedRuns = mergedRuns.Skip(1).ToList();
            if (!state.AdvanceToNextColumn())
                state.ForceNewPage();
            columnBreakHandledAtStart = true;

            // Recalculate layout variables since margins changed after column advance
            availableWidth = state.UsableWidth - indentLeft - indentRight;
            x = options.MarginLeft + indentLeft;
            firstLineX = x + effectiveFirstLineIndent;
            firstLineWidth = availableWidth - effectiveFirstLineIndent;
            wrapFirstLineWidth = firstLineWidth;
            wrapAvailableWidth = availableWidth;
        }

        // Suppress underline on trailing whitespace-only runs when the paragraph
        // already has underline context (paragraph mark underline or any preceding
        // run with explicit <w:u> declaration). In such cases the underlined spaces
        // are paragraph mark formatting artifacts, not intentional form-fill lines.
        // Also suppress for justified paragraphs that have other non-whitespace text:
        // Word collapses trailing whitespace at the end of justified paragraphs, so
        // the underline of those spaces is not rendered.
        if (mergedRuns.Count >= 2)
        {
            var lastRun = mergedRuns[^1];
            if (lastRun.Underline && !string.IsNullOrEmpty(lastRun.Text) && string.IsNullOrWhiteSpace(lastRun.Text))
            {
                var hasUnderlineContext = paragraph.ParagraphMarkUnderline
                    || mergedRuns.Take(mergedRuns.Count - 1).Any(r =>
                        !string.IsNullOrWhiteSpace(r.Text) && r.HasExplicitUnderlineDecl);
                var isJustifiedWithText = paragraph.Alignment == "both"
                    && mergedRuns.Take(mergedRuns.Count - 1).Any(r => !string.IsNullOrWhiteSpace(r.Text));
                if (hasUnderlineContext || isJustifiedWithText)
                {
                    mergedRuns[^1] = lastRun with { Underline = false };
                }
            }
        }

        var hasVaryingFormat = mergedRuns.Any(r => r.Text.Contains('\t'));
        if (mergedRuns.Count > 1)
        {
            var firstRun = mergedRuns[0];
            var firstRunFontSize = firstRun.FontSize > 0 ? firstRun.FontSize : fontSize;
            var firstRunColor = firstRun.Color;
            var firstRunBold = firstRun.Bold;
            var firstRunItalic = firstRun.Italic;
            var firstRunUnderline = firstRun.Underline;
            var firstRunCharSpacing = firstRun.CharSpacing;
            var firstRunFontName = firstRun.FontName;
            var firstRunVertPos = firstRun.VerticalPosition;
            var firstRunShading = firstRun.Shading;

            hasVaryingFormat |= mergedRuns.Any(r =>
            {
                var rFontSize = r.FontSize > 0 ? r.FontSize : fontSize;
                return Math.Abs(rFontSize - firstRunFontSize) > 0.01f
                    || r.Color != firstRunColor
                    || r.Bold != firstRunBold
                    || r.Italic != firstRunItalic
                    || r.Underline != firstRunUnderline
                    || Math.Abs(r.CharSpacing - firstRunCharSpacing) > 0.01f
                    || !string.Equals(r.FontName, firstRunFontName, StringComparison.OrdinalIgnoreCase)
                        || r.Shading != firstRunShading
                    || Math.Abs(r.VerticalPosition - firstRunVertPos) > 0.01f;
            });
        }

        var paragraphBaselineOffset = wasTopOfPage && currentGridAscent == 0 && effectiveFs > fontSize
            ? (effectiveFs - fontSize) * GetTopOfPageAscentRatio(paraFontName, ResolveLineSpacingMul(paragraph, options))
            : 0f;
        if (hasVaryingFormat)
        {
            // Render each run individually on the same line
            RenderMultiFormatRuns(state, new DocxParagraph(mergedRuns, paragraph.Images, paragraph.Alignment,
                paragraph.SpacingBefore, paragraph.SpacingAfter, paragraph.LineSpacing, paragraph.LineSpacingAbsolute,
                paragraph.LineSpacingExact, paragraph.IndentLeft, paragraph.IndentRight, paragraph.IndentFirstLine,
                paragraph.IsBulletList, paragraph.IsNumberedList, paragraph.ListLevel, paragraph.ListText,
                paragraph.ListTextBold, paragraph.StyleId, paragraph.Bold, paragraph.Italic, paragraph.FontSize, paragraph.Color,
                paragraph.HasPageBreakBefore, paragraph.HasPageBreakAfter, paragraph.Shading, paragraph.TabStops,
                paragraph.SectionBreak, paragraph.Borders) { ListFontName = paragraph.ListFontName },
                x, firstLineX, wrapAvailableWidth, wrapFirstLineWidth, fontSize, lineHeight, paragraphBaselineOffset);

        }
        else
        {
            // Simple path: all runs share the same formatting
            var fullText = AddInterScriptSpacing(string.Concat(mergedRuns.Select(r => r.Text)), paragraph.AutoSpaceDE, paragraph.AutoSpaceDN);
            var dominantRun = mergedRuns.FirstOrDefault(r => !string.IsNullOrEmpty(r.Text));
            var runFontSize = dominantRun?.FontSize > 0 ? dominantRun.FontSize : fontSize;
            var runColor = dominantRun?.Color ?? paragraph.Color;
            var runBold = dominantRun?.Bold ?? false;
            var runItalic = dominantRun?.Italic ?? false;
            var runUnderline = dominantRun?.Underline ?? false;
            var runCharSpacing = dominantRun?.CharSpacing ?? 0f;
            var runFontName = dominantRun?.FontName;
            var runShading = dominantRun?.Shading;

            // Use Calibri widths only when the run font is Calibri-like;
            // wide sans-serif fonts (e.g. Montserrat) need Helvetica-based estimation.
            var paraUseCalibri = options.UseCalibriWidths
                && !IsWideSansSerifFont(runFontName);
            s_overrideWidths = GetFontOverrideWidths(runFontName);
            s_preferredWrapFontName = (paragraph.LineSpacingExact && IsSerifFont(runFontName))
                || ShouldUsePreferredFontWidthsForWrap(runFontName, paraUseCalibri)
                ? runFontName
                : null;
            s_wideSansSerifFont = IsWideSansSerifFont(runFontName) && s_overrideWidths == null;
            // NOTE: do NOT gate on !s_serifFont — when document default IS a serif (e.g. Times,
            // or Avenir-substituted-to-Times) a serif run still needs the Times-widths estimator
            // path to wrap correctly. Without this, the Calibri-default narrow widths apply
            // and lines fit too much text per row.
            s_serifRunInCalibri = paraUseCalibri && IsSerifFont(runFontName);
            // CJK fonts (KaiTi, SimSun, ...) render Latin/digit glyphs at half-width
            // (~500/1000), but EstimateCalibrTextWidth uses Calibri's wider Latin
            // widths (e.g. 'S'=549, '0'=507). For CJK runs in Calibri-default docs
            // this overestimates lines containing Latin/digits, pushing the trailing
            // CJK glyph to the next line. Add a wrap-budget tolerance proportional
            // to the actual Latin/digit character count (~50/1000 em per char), so
            // line-break decisions match Word; renderer-side widths are unaffected.
            // A flat tolerance is too generous for paragraphs with no/few Latin
            // chars (it would let several CJK glyphs leak past the right margin).
            var cjkLatinTolerance = 0f;
            if (paraUseCalibri && runFontName != null && IsCjkFont(runFontName))
            {
                int latinCount = 0;
                foreach (var c in fullText)
                {
                    if (c < '\u2E80' && c > ' ' && c != '\u2009')
                        latinCount++;
                }
                cjkLatinTolerance = latinCount * runFontSize * 110f / 1000f;
            }
            var titleWrapTolerance = isLargeCjkTitle ? runFontSize * 0.55f : 0f;
            var exactWrapTolerance = paragraph.LineSpacingExact ? runFontSize : 0f;
            var lines = WordWrap(fullText, wrapFirstLineWidth + cjkLatinTolerance + titleWrapTolerance + exactWrapTolerance, wrapAvailableWidth + cjkLatinTolerance + titleWrapTolerance + exactWrapTolerance, runFontSize, paragraph.TabStops, runBold, runCharSpacing, paraUseCalibri);
            // Keep s_overrideWidths set during the rendering loop so that
            // EstimateWrapTextWidth uses the same font metrics as WordWrap,
            // ensuring accurate justified text spacing and Tz compression.

            // If paragraph has leader tab stops, apply maxWidth so the Tz operator
            // compresses the extra-dot text to fit the intended tab position.
            float? tabLeaderMaxWidth = null;
            if (paragraph.TabStops?.Any(ts => ts.Leader is "dot" or "hyphen" or "underscore") == true)
            {
                tabLeaderMaxWidth = paragraph.TabStops.Max(ts => ts.Position);
            }

            for (var i = 0; i < lines.Count; i++)
            {
                // Proactive page break: break when the text's descenders would
                // clip below the bottom margin.
                var pageBreakThreshold = runFontSize * (GetFontMetricsFactor(runFontName) - 1f);
                if (state.CurrentPage != null && !state.IsTopOfPage
                    && state.CurrentY - pageBreakThreshold < state.Options.MarginBottom)
                {
                    state.ForceNewPage();
                }
                state.EnsurePage();
                var lineAscentOffset = options.GridLinePitch > 0 && paragraph.SnapToGrid
                    ? GetGridAscentOffset(lineHeight, runFontSize, runFontName)
                    : runFontSize * GetTopOfPageAscentRatio(runFontName, ResolveLineSpacingMul(paragraph, options));
                if (state.IsTopOfPage)
                    state.AdvanceY(lineAscentOffset);
                // Wrapped lines must also stay out of wrapTopAndBottom bands.
                state.AvoidWrapObstacles(lineAscentOffset, Math.Max(0f, lineHeight - lineAscentOffset));

                var line = lines[i];
                var lineX = i == 0 ? firstLineX : x;
                var lineW = i == 0 ? firstLineWidth : availableWidth;

                // Leading whitespace from a `<w:tab/>` at paragraph start was
                // expanded to spaces by ExpandTabs inside WordWrap. For
                // justified paragraphs the per-space word-spacing stretch
                // would then inflate what is meant to be a fixed first-line
                // tab indent, producing an oversized indent and packing more
                // text onto line 0 (e.g. the simple-path "matter presented"
                // declaration paragraph in IIT MSc thesis template).
                // Convert the leading whitespace into a positional advance so
                // it renders at its intended fixed width.
                if (paragraph.Alignment == "both" && i == 0
                    && line.Length > 0 && line[0] == ' '
                    && mergedRuns.Count > 0
                    && !string.IsNullOrEmpty(mergedRuns[0].Text)
                    && mergedRuns[0].Text[0] == '\t')
                {
                    int leadCount = 0;
                    while (leadCount < line.Length && line[leadCount] == ' ') leadCount++;
                    if (leadCount < line.Length)
                    {
                        var leadSpaceW = runFontSize * GetWrapCharWidth(' ', paraUseCalibri) / 1000f;
                        lineX += leadCount * leadSpaceW;
                        lineW -= leadCount * leadSpaceW;
                        line = line.Substring(leadCount);
                    }
                }

                // Use Tz compression to fit Helvetica text into Calibri-width lines\n only when text actually exceeds available width
                var renderMaxWidth = tabLeaderMaxWidth;
                // For center/right alignment, use Helvetica widths for positioning
                // so the rendered text aligns correctly with the margin edge.
                var isCenterRight = paragraph.Alignment is "center" or "right";
                var alignUseCalibri = isCenterRight ? false : paraUseCalibri;
                var textWidth = EstimateWrapTextWidth(line, runFontSize, runBold, runCharSpacing, alignUseCalibri);
                if (isCenterRight
                    && PdfWriter.TryMeasurePreferredFontWidth(runFontName, line, runFontSize, runBold, runItalic, runCharSpacing, out var measuredWidth))
                    textWidth = measuredWidth;
                // Only apply Tz for non-tab-leader lines when text significantly overflows
                if (renderMaxWidth == null && textWidth > lineW)
                    renderMaxWidth = lineW;
                var effectiveWidth = renderMaxWidth.HasValue ? Math.Min(textWidth, renderMaxWidth.Value) : textWidth;
                var renderX = paragraph.Alignment switch
                {
                    "center" => lineX + (lineW - effectiveWidth) / 2,
                    "right" => lineX + lineW - effectiveWidth,
                    _ => lineX
                };

                // Calculate word spacing for justified text (alignment="both")
                // Apply to all lines except the last line of the paragraph
                float wordSpacing = 0;
                if (paragraph.Alignment == "both" && i < lines.Count - 1)
                {
                    var spaceCount = line.Count(c => c == ' ');
                    if (spaceCount > 0)
                    {
                        // Estimate already accounts for serif/bold combinations
                        // accurately; no additional inversion needed for justified
                        // word-spacing computation.
                        var realTextWidth = textWidth;
                        var extraSpace = lineW - realTextWidth;
                        if (extraSpace > 0)
                            wordSpacing = extraSpace / spaceCount;
                    }
                }
                // For justified paragraphs, always cap rendered width to lineW via
                // Tz so any wrap-time estimate error compresses instead of
                // overflowing the right margin (applies to last line too — in case
                // the algorithm packed one extra word due to undercounting).
                if (paragraph.Alignment == "both" && renderMaxWidth == null)
                    renderMaxWidth = lineW;

                var renderY = state.CurrentY + GetHeadingBaselineOffset(paragraph, runFontName, runBold);
                renderY -= paragraphBaselineOffset;

                if (runShading != null)
                {
                    var shadingWidth = textWidth + wordSpacing * line.Count(c => c == ' ');
                    if (renderMaxWidth.HasValue)
                        shadingWidth = Math.Min(shadingWidth, renderMaxWidth.Value);
                    var padX = Math.Max(0.7f, runFontSize * 0.08f);
                    state.CurrentPage!.AddRectangle(renderX - padX, renderY - runFontSize * 0.24f,
                        shadingWidth + padX * 2, runFontSize * 1.18f, runShading);
                }

                state.CurrentPage!.AddText(line, renderX, renderY, runFontSize, runColor, maxWidth: renderMaxWidth, bold: runBold, italic: runItalic, underline: runUnderline, charSpacing: runCharSpacing, wordSpacing: wordSpacing, preferredFontName: runFontName);
                state.AdvanceY(lineHeight);
            }
            s_overrideWidths = null;
            s_preferredWrapFontName = null;
            s_wideSansSerifFont = false;
            s_serifRunInCalibri = false;
        }

        // (Previously: hard cap to lineHeight for exact line spacing. Removed —
        // wrapping is now governed by the right-edge check during run rendering,
        // and the overflow-tolerance heuristic prevents spurious multi-line wraps
        // for short equation/overlay paragraphs.)
        RenderParagraphBorders(state, paragraph, paragraphStartY + firstLineAscent, state.CurrentY + firstLineAscent);
        if (paragraph.Borders?.Bottom is { } bottomBorder)
            state.AdvanceY(bottomBorder.Space + bottomBorder.Width * (bottomBorder.Style == "double" ? 3f : 1f));

        // Render text box border (outline rectangle around text box content)
        if (paragraph.TextBoxBorder is { } tb && state.CurrentPage != null)
        {
            var tbLeft = tb.BoxXPt;
            var tbRight = tbLeft + tb.BoxWidthPt;
            // The anchor positionV offset is relative to the paragraph's position (top margin for first paragraph)
            var tbTop = options.PageHeight - options.MarginTop - tb.VerticalOffsetPt;
            var tbBottom = tbTop - tb.BoxHeightPt;
            state.CurrentPage.AddLine(tbLeft, tbTop, tbRight, tbTop, tb.Color, tb.LineWidth);
            state.CurrentPage.AddLine(tbLeft, tbBottom, tbRight, tbBottom, tb.Color, tb.LineWidth);
            state.CurrentPage.AddLine(tbLeft, tbTop, tbLeft, tbBottom, tb.Color, tb.LineWidth);
            state.CurrentPage.AddLine(tbRight, tbTop, tbRight, tbBottom, tb.Color, tb.LineWidth);
        }

        // Render deferred wrapTopAndBottom images (after text, before spacing)
        if (deferredWrapTBImages != null)
        {
            foreach (var image in deferredWrapTBImages)
                RenderImage(state, image, paragraph.Alignment);
        }

        // Apply spacing after
        var spacingAfter = paragraph.SpacingAfter >= 0 ? paragraph.SpacingAfter : 0f;
        state.AdvanceY(spacingAfter);
        state.LastSpacingAfter = spacingAfter;

        state.LastLineHeight = lineHeight;
        state.LastFontSize = currEffFsForGate;
        state.LastParagraphWasEmpty = false;

        // When grid snapping is active, the AdvanceY(lineHeight) after the last
        // text line includes both the descent of the current line and the ascent
        // of the *next* line. Tables do not consume that ascent, so record the
        // excess so RenderTable can compensate.
        if (options.GridLinePitch > 0 && paragraph.SnapToGrid && !(paragraph.LineSpacingAbsolute && paragraph.LineSpacingExact))
        {
            state.LastGridAscentExcess = GetGridAscentOffset(lineHeight, fontSize, paraFontName);
            state.LastGridFirstLineAscent = currentGridAscent;
        }
        else
        {
            state.LastGridAscentExcess = 0;
            state.LastGridFirstLineAscent = 0;
        }

        // Handle page break after
        if (paragraph.HasPageBreakAfter)
            state.ForceNewPage();

        // Handle column break at end: advance to next column
        // (only when column break was NOT already handled at the start)
        if (hasColumnBreak && !columnBreakHandledAtStart && state.ColumnCount > 1)
        {
            if (!state.AdvanceToNextColumn())
                state.ForceNewPage();
        }

    }

    /// <summary>
    /// Draws the paragraph's <c>w:pBdr</c> borders around the box that spans
    /// <paramref name="paragraphTop"/> to <paramref name="paragraphBottom"/> on the
    /// current page.  Empty paragraphs drop the top and bottom border spacing.
    /// </summary>
    private static void RenderParagraphBorders(RenderState state, DocxParagraph paragraph, float paragraphTop, float paragraphBottom,
        bool isEmptyParagraph = false)
    {
        if (paragraph.Borders == null || state.CurrentPage == null)
            return;

        var borders = paragraph.Borders;
        var paragraphLeft = state.Options.MarginLeft + paragraph.IndentLeft;
        var paragraphRight = state.Options.MarginLeft + state.UsableWidth - paragraph.IndentRight;
        var topSpace = isEmptyParagraph ? 0f : borders.Top?.Space ?? 0f;
        var bottomSpace = isEmptyParagraph ? 0f : borders.Bottom?.Space ?? 0f;

        if (borders.Top != null)
            DrawHorizontalBorder(borders.Top, paragraphTop + topSpace, 1f);
        if (borders.Bottom != null)
            DrawHorizontalBorder(borders.Bottom, paragraphBottom - bottomSpace, -1f);
        if (borders.Left != null)
            state.CurrentPage.AddLine(paragraphLeft - borders.Left.Space, paragraphTop + borders.Left.Space,
                paragraphLeft - borders.Left.Space, paragraphBottom - borders.Left.Space, borders.Left.Color, borders.Left.Width);
        if (borders.Right != null)
            state.CurrentPage.AddLine(paragraphRight + borders.Right.Space, paragraphTop + borders.Right.Space,
                paragraphRight + borders.Right.Space, paragraphBottom - borders.Right.Space, borders.Right.Color, borders.Right.Width);

        void DrawHorizontalBorder(DocxBorderEdge border, float y, float outward)
        {
            state.CurrentPage.AddLine(paragraphLeft - border.Space, y, paragraphRight + border.Space, y,
                border.Color, border.Width);
            if (border.Style == "double")
                state.CurrentPage.AddLine(paragraphLeft - border.Space, y + outward * border.Width * 2,
                    paragraphRight + border.Space, y + outward * border.Width * 2, border.Color, border.Width);
        }
    }
}

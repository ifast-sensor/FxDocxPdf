// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    /// <summary>
    /// Merges consecutive runs that have identical formatting (font size, color, bold, underline)
    /// to reduce separate AddText calls and improve text extraction quality.
    /// </summary>
    private static List<DocxRun> MergeConsecutiveRuns(List<DocxRun> runs, float defaultFontSize)
    {
        if (runs.Count <= 1) return runs;
        var result = new List<DocxRun>(runs.Count);
        var current = runs[0];
        for (var i = 1; i < runs.Count; i++)
        {
            var next = runs[i];
            var curFs = current.FontSize > 0 ? current.FontSize : defaultFontSize;
            var nextFs = next.FontSize > 0 ? next.FontSize : defaultFontSize;
            // Whitespace-only runs are format-agnostic (invisible characters have no visible color/bold)
            // EXCEPT for underline: underlined spaces create a visible line and must be preserved.
            // EXCEPT for tabs: tab characters need their own font for leader dot rendering.
            var isWhitespaceOnly = string.IsNullOrWhiteSpace(next.Text) && !next.Text.Contains('\t');
            var isCurWhitespace = string.IsNullOrWhiteSpace(current.Text) && !current.Text.Contains('\t');
            var colorMatch = current.Color == next.Color || isWhitespaceOnly || isCurWhitespace;
            var boldMatch = current.Bold == next.Bold || isWhitespaceOnly || isCurWhitespace;
            var italicMatch = current.Italic == next.Italic || isWhitespaceOnly || isCurWhitespace;
            var underlineMatch = current.Underline == next.Underline
                || (isWhitespaceOnly && !next.Underline)
                || (isCurWhitespace && !current.Underline);
            var charSpacingMatch = Math.Abs(current.CharSpacing - next.CharSpacing) < 0.01f || isWhitespaceOnly || isCurWhitespace;
            var fontNameMatch = string.Equals(current.FontName, next.FontName, StringComparison.OrdinalIgnoreCase) || isWhitespaceOnly || isCurWhitespace;
            var shadingMatch = current.Shading == next.Shading || (isWhitespaceOnly && next.Shading == null) || (isCurWhitespace && current.Shading == null);
            var vertPosMatch = Math.Abs(current.VerticalPosition - next.VerticalPosition) < 0.01f;
            if (Math.Abs(curFs - nextFs) < 0.01f && colorMatch && boldMatch && italicMatch && underlineMatch && charSpacingMatch && fontNameMatch && shadingMatch && vertPosMatch
                && !current.IsPageBreak && !next.IsPageBreak
                && !current.IsColumnBreak && !next.IsColumnBreak
                && current.FootnoteId == null && next.FootnoteId == null
                && !current.Text.Contains('\t') && !next.Text.Contains('\t'))
            {
                // When the current run is whitespace-only, adopt the next run's
                // visual formatting so that following non-whitespace text retains
                // its bold/color/font (whitespace is format-agnostic).
                var useBold = isCurWhitespace ? next.Bold : current.Bold;
                var useItalic = isCurWhitespace ? (current.Italic || next.Italic) : (current.Italic || next.Italic);
                var useColor = isCurWhitespace ? next.Color : current.Color;
                var useUnderline = isCurWhitespace ? next.Underline : current.Underline;
                var useCharSpacing = isCurWhitespace ? next.CharSpacing : current.CharSpacing;
                var useFontName = isCurWhitespace ? next.FontName : current.FontName;
                var useShading = isCurWhitespace ? next.Shading : current.Shading;
                current = new DocxRun(current.Text + next.Text, useBold, useItalic,
                    current.FontSize, useColor, false, useUnderline, useCharSpacing, useFontName,
                    VerticalPosition: current.VerticalPosition, Shading: useShading);
            }
            else
            {
                result.Add(current);
                current = next;
            }
        }
        result.Add(current);
        return result;
    }

        private static bool ShouldHonorLastRenderedPageBreak(DocxParagraph paragraph, RenderState state,
            float fontSize, float lineHeight)
        {
            var remainingHeight = state.CurrentY - state.Options.MarginBottom;
            if (remainingHeight <= 0)
                return true;

            var neededHeight = EstimateParagraphFlowHeight(paragraph, state, fontSize, lineHeight);
            return neededHeight > remainingHeight + 0.1f;
        }

        private static float EstimateParagraphFlowHeight(DocxParagraph paragraph, RenderState state,
            float fontSize, float lineHeight)
        {
            const float emuPerPt = 914400f / 72f;
            var height = 0f;

            foreach (var image in paragraph.Images)
            {
                if (image.IsAnchor && !image.IsWrapTopBottom)
                    continue;

                var imageWidth = image.WidthEmu > 0 ? image.WidthEmu / emuPerPt : 200f;
                var imageHeight = image.HeightEmu > 0 ? image.HeightEmu / emuPerPt : 150f;
                if (imageWidth > state.UsableWidth)
                    imageHeight *= state.UsableWidth / imageWidth;
                height += imageHeight + 1f;
            }

            var text = AddInterScriptSpacing(string.Concat(paragraph.Runs.Select(run => run.Text)),
                paragraph.AutoSpaceDE, paragraph.AutoSpaceDN);
            if (!string.IsNullOrEmpty(text))
            {
                var availableWidth = state.UsableWidth - paragraph.IndentLeft - paragraph.IndentRight;
                var hasListLabel = (paragraph.IsBulletList || paragraph.IsNumberedList) && paragraph.ListText != null;
                var firstLineIndent = hasListLabel && paragraph.IndentFirstLine < 0 ? 0f : paragraph.IndentFirstLine;
                var firstLineWidth = Math.Max(1f, availableWidth - firstLineIndent + 0.5f);
                var subsequentWidth = Math.Max(1f, availableWidth + 0.5f);
                var dominantRun = paragraph.Runs.FirstOrDefault(run => !string.IsNullOrEmpty(run.Text));
                var runFontSize = dominantRun?.FontSize > 0 ? dominantRun.FontSize : fontSize;
                var useCalibri = state.Options.UseCalibriWidths
                    && !IsWideSansSerifFont(dominantRun?.FontName);
                var previousOverrideWidths = s_overrideWidths;
                var previousPreferredWrapFontName = s_preferredWrapFontName;
                var previousWideSansSerifFont = s_wideSansSerifFont;
                var previousSerifRunInCalibri = s_serifRunInCalibri;
                try
                {
                    s_overrideWidths = GetFontOverrideWidths(dominantRun?.FontName);
                    s_preferredWrapFontName = (paragraph.LineSpacingExact && IsSerifFont(dominantRun?.FontName))
                        || ShouldUsePreferredFontWidthsForWrap(dominantRun?.FontName, useCalibri)
                        ? dominantRun?.FontName
                        : null;
                    s_wideSansSerifFont = IsWideSansSerifFont(dominantRun?.FontName) && s_overrideWidths == null;
                    s_serifRunInCalibri = useCalibri && IsSerifFont(dominantRun?.FontName);

                    var lines = WordWrap(text, firstLineWidth, subsequentWidth, runFontSize,
                        paragraph.TabStops, dominantRun?.Bold ?? false, dominantRun?.CharSpacing ?? 0f, useCalibri);
                    height += Math.Max(1, lines.Count) * lineHeight;
                }
                finally
                {
                    s_overrideWidths = previousOverrideWidths;
                    s_preferredWrapFontName = previousPreferredWrapFontName;
                    s_wideSansSerifFont = previousWideSansSerifFont;
                    s_serifRunInCalibri = previousSerifRunInCalibri;
                }
            }
            else if (height == 0f && paragraph.Images.Count == 0)
            {
                height += lineHeight;
            }

            if (paragraph.SpacingAfter > 0)
                height += paragraph.SpacingAfter;
            return height;
        }

    /// <summary>
    /// Renders runs with varying font sizes/colors on the same line(s).
    /// </summary>
    private static void RenderMultiFormatRuns(RenderState state, DocxParagraph paragraph,
        float baseX, float firstLineX, float availableWidth, float firstLineWidth,
        float defaultFontSize, float lineHeight, float paragraphBaselineOffset = 0f)
    {
        // Proactive page break: use text descent to check margin fit
        var mfPageBreakDescent = defaultFontSize * (GetFontMetricsFactor(
            paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName) - 1f);
        if (state.CurrentPage != null && !state.IsTopOfPage
            && state.CurrentY - mfPageBreakDescent < state.Options.MarginBottom)
        {
            state.ForceNewPage();
        }
        state.EnsurePage();
        if (state.IsTopOfPage)
        {
            var mfAscentOffset = state.Options.GridLinePitch > 0 && paragraph.SnapToGrid
                ? (lineHeight + defaultFontSize) / 2f
                : defaultFontSize * GetTopOfPageAscentRatio(
                    paragraph.Runs.FirstOrDefault(r => !string.IsNullOrEmpty(r.FontName))?.FontName,
                    ResolveLineSpacingMul(paragraph, state.Options));
            state.AdvanceY(mfAscentOffset);
        }
        var currentX = firstLineX;
        var isFirstLine = true;
        var rightEdge = state.Options.MarginLeft + state.UsableWidth - paragraph.IndentRight;

        void AdvanceToContinuationLine(float fontSize, string? fontName)
        {
            var descent = fontSize * (GetFontMetricsFactor(fontName) - 1f);
            if (!state.IsTopOfPage && state.CurrentY - descent < state.Options.MarginBottom)
                state.ForceNewPage();
            else
                state.AdvanceY(lineHeight);
            state.EnsurePage();
            var ascent = state.Options.GridLinePitch > 0 && paragraph.SnapToGrid
                ? (lineHeight + fontSize) / 2f
                : fontSize * GetTopOfPageAscentRatio(fontName, ResolveLineSpacingMul(paragraph, state.Options));
            if (state.IsTopOfPage)
                state.AdvanceY(ascent);
            state.AvoidWrapObstacles(ascent, Math.Max(0f, lineHeight - ascent));
        }

        // For center/right alignment, pre-calculate total line width of all runs
        // and offset the starting X position.
        // Use Helvetica widths (useCalibri=false) because the multi-format path
        // renders each run individually without Tz compression, so positioning
        // must match the actual rendered (Helvetica) glyph widths.
        var needsPerLineAlignment = false;
        var isJustified = paragraph.Alignment == "both";
        if (isJustified)
        {
            needsPerLineAlignment = true;
        }
        else if (paragraph.Alignment is "center" or "right")
        {
            var totalWidth = 0f;
            string? prevRunTextPre = null;
            foreach (var r in paragraph.Runs)
            {
                if (string.IsNullOrEmpty(r.Text)) continue;
                var rFs = r.FontSize > 0 ? r.FontSize : defaultFontSize;
                // Remove hard line breaks for width estimation (only first line matters for single-line case)
                var rText = r.Text.Replace("\n", "");
                rText = ExpandTabs(rText, rFs, paragraph.TabStops, false, currentXOffset: totalWidth);
                rText = AddInterScriptSpacing(rText, paragraph.AutoSpaceDE, paragraph.AutoSpaceDN);
                // Add inter-script gap at run boundaries (Latin↔CJK)
                if (prevRunTextPre != null && rText.Length > 0
                    && NeedInterRunScriptGap(prevRunTextPre, rText))
                {
                    totalWidth += rFs * 500f / 1000f;
                }
                totalWidth += PdfWriter.TryMeasurePreferredFontWidth(
                    r.FontName, rText, rFs, r.Bold, r.Italic, r.CharSpacing, out var preferredWidth)
                    ? preferredWidth
                    : EstimateTextWidth(rText, rFs, r.CharSpacing);
                prevRunTextPre = rText;
            }
            var lineW = isFirstLine ? firstLineWidth : availableWidth;
            if (totalWidth <= lineW)
            {
                // Single-line: apply one-time alignment offset
                var offset = paragraph.Alignment == "center"
                    ? (lineW - totalWidth) / 2
                    : lineW - totalWidth;
                currentX += offset;
            }
            else
            {
                // Multi-line: defer alignment to per-line flush
                needsPerLineAlignment = true;
            }
        }

        // Line buffer for per-line alignment when center/right text wraps across lines.
        // Each entry stores the AddText parameters; entries are flushed with an
        // alignment shift when a line break (word-wrap, CJK break, or hard break) occurs.
        var lineEntries = needsPerLineAlignment
            ? new List<(string Text, float X, float Y, float FontSize, PdfColor? Color, bool Bold, bool Italic, bool Underline, float CharSpacing, string? FontName, float? MaxWidth, float? UlWidth, PdfColor? Shading)>()
            : null;

        void DrawRunShading(string text, float x, float baselineY, float fontSize, bool bold,
            float charSpacing, bool useCalibri, PdfColor? shading, float? maxWidth = null)
        {
            if (shading == null || string.IsNullOrEmpty(text) || state.CurrentPage == null)
                return;
            var width = maxWidth ?? EstimateWrapTextWidth(text, fontSize, bold, charSpacing, useCalibri);
            if (width <= 0) return;
            var padX = Math.Max(0.7f, fontSize * 0.08f);
            var rectHeight = fontSize * 1.18f;
            var rectY = baselineY - fontSize * 0.24f;
            state.CurrentPage.AddRectangle(x - padX, rectY, width + padX * 2, rectHeight, shading);
        }

        void BufferOrEmit(string text, float bx, float by, float bfs, PdfColor? bcolor,
            bool bbold, bool bitalic, bool bunderline, float bcs, string? bfontName, float? bmaxW, float? bulW, PdfColor? bshading)
        {
            by -= paragraphBaselineOffset;
            if (lineEntries != null)
                lineEntries.Add((text, bx, by, bfs, bcolor, bbold, bitalic, bunderline, bcs, bfontName, bmaxW, bulW, bshading));
            else
            {
                DrawRunShading(text, bx, by, bfs, bbold, bcs, state.Options.UseCalibriWidths, bshading, bmaxW);
                // Pass a tiny wordSpacing so PdfWriter fills any gap between the chunk's
                // natural rendered width and the allocated maxWidth via per-space stretching.
                // Without this, run boundaries (e.g. bold→regular at "...copies)" + ":") show
                // a visible gap because Calibri-estimated maxWidth over-allocates the bold chunk
                // versus the actual Times New Roman Bold rendering width.
                state.CurrentPage!.AddText(text, bx, by, bfs, bcolor,
                    bold: bbold, italic: bitalic, underline: bunderline, charSpacing: bcs,
                    wordSpacing: bmaxW.HasValue && text != null && text.Contains(' ') ? 0.001f : 0f,
                    preferredFontName: bfontName, maxWidth: bmaxW, underlineWidth: bulW);
            }
        }

        void FlushLineEntries(bool isLastLine = false)
        {
            if (lineEntries == null || lineEntries.Count == 0) return;
            // Use the actual visible line capacity from the first entry's X
            // position to the right edge. This is equivalent to firstLineWidth
            // when the first entry sits at firstLineX, and equivalent to
            // availableWidth when it sits at baseX (subsequent lines after
            // wrap). It additionally accounts for leading-tab advance at the
            // start of a paragraph — without this, a leading <w:tab/> would
            // make justifyWordSpacing be computed from too-large lw, causing
            // the rendered text to overflow the right margin.
            var lw = rightEdge - lineEntries[0].X;
            if (lw <= 0)
                lw = isFirstLine ? firstLineWidth : availableWidth;

            if (isJustified)
            {
                // Compute word spacing from Calibri-estimated widths (same as wrapping).
                // Each entry gets maxWidth so PdfWriter can Tz-scale each run to
                // exactly its allocated width using the actual embedded font metrics,
                // eliminating gaps at run boundaries (e.g. regular→bold transitions).
                static float WrapEntryWidth((string Text, float X, float Y, float FontSize, PdfColor? Color, bool Bold, bool Italic, bool Underline, float CharSpacing, string? FontName, float? MaxWidth, float? UlWidth, PdfColor? Shading) e, bool useCalibri, bool preferActual)
                {
                    if (preferActual && PdfWriter.TryMeasurePreferredFontWidth(
                        e.FontName, e.Text, e.FontSize, e.Bold, e.Italic, e.CharSpacing, out var preferredWidth))
                        return preferredWidth;
                    var w = EstimateWrapTextWidth(e.Text, e.FontSize, e.Bold, e.CharSpacing, useCalibri);
                    if (useCalibri && e.FontName != null
                        && !e.FontName.Contains("Calibri", StringComparison.OrdinalIgnoreCase))
                    {
                        // Bold sans-serif fonts (Arial, Helvetica) embedded in a
                        // Calibri-default doc render ~18% wider than the Calibri
                        // estimate. Without this inflation the per-entry justify
                        // slot under-allocates, and PdfWriter Tz-compresses the
                        // run (e.g. "5 + number of thesis supervisor(s)" in
                        // Arial-Bold gets squeezed to ~90% of natural width).
                        // Times New Roman Bold is handled internally via the
                        // s_serifRunInCalibri Times-widths path inside
                        // EstimateCalibrTextWidth (already includes a +6% bold
                        // bump), so do NOT apply an outer factor here — that
                        // would double-inflate and leave gaps after bold runs
                        // when the line is justified but doesn't need stretching
                        // (justifyWordSpacing == 0).
                        if (e.Bold && !IsSerifFont(e.FontName))
                            w *= 1.18f;
                    }
                    return w;
                }

                var useCalibriJustify = state.Options.UseCalibriWidths;
                float totalTextWidth = 0;
                int totalSpaces = 0;
                foreach (var e in lineEntries)
                {
                    totalTextWidth += e.UlWidth ?? WrapEntryWidth(e, useCalibriJustify, isLastLine);
                    // Whitespace-underline entries already encode their advance in UlWidth,
                    // so don't double-count their spaces in the justify denominator.
                    if (!e.UlWidth.HasValue)
                        totalSpaces += e.Text.Count(c => c == ' ');
                }
                float justifyWordSpacing = 0;
                if (!isLastLine && totalSpaces > 0)
                {
                    var extraSpace = lw - totalTextWidth;
                    if (extraSpace > 0)
                        justifyWordSpacing = extraSpace / totalSpaces;
                }

                float entryX = lineEntries[0].X;
                foreach (var e in lineEntries)
                {
                    // Preserve positional advances such as tab stops. Ordinary
                    // adjacent runs already have e.X == entryX.
                    entryX = Math.Max(entryX, e.X);
                    // For whitespace-only underlined runs in CJK context, UlWidth holds the
                    // intended visual advance width (CJK half-width per space). Use it as
                    // both the maxWidth (so Tz fills to that width) and the entryX advance
                    // so the next run starts where the layout placed it.
                    var estW = e.UlWidth ?? WrapEntryWidth(e, useCalibriJustify, isLastLine);
                    // Per-entry justification target: include this entry's share of the
                    // line-level justify stretch (ws × spaces in this entry) so PdfWriter
                    // distributes the stretch evenly across the entry's spaces, instead
                    // of leaving an empty gap at the run boundary. Without this, mixed
                    // bold/regular justified lines show wide visual gaps at every run
                    // transition (e.g. "Indore , is", "STUDENT> has", "Examination> .").
                    var entrySpaces = e.UlWidth.HasValue ? 0 : e.Text.Count(c => c == ' ');
                    var entryTarget = e.UlWidth.HasValue
                        ? estW
                        : estW + justifyWordSpacing * entrySpaces;
                    DrawRunShading(e.Text, entryX, e.Y, e.FontSize, e.Bold, e.CharSpacing,
                        useCalibriJustify, e.Shading, entryTarget);
                    state.CurrentPage!.AddText(e.Text, entryX, e.Y, e.FontSize, e.Color,
                        bold: e.Bold, italic: e.Italic, underline: e.Underline, charSpacing: e.CharSpacing,
                        wordSpacing: justifyWordSpacing,
                        preferredFontName: e.FontName, maxWidth: isLastLine ? null : entryTarget, underlineWidth: e.UlWidth);
                    entryX += entryTarget;
                }
            }
            else
            {
                // For center/right alignment, use original positioning logic
                float minX = float.MaxValue, maxEndX = 0;
                foreach (var e in lineEntries)
                {
                    if (e.X < minX) minX = e.X;
                    var w = EstimateWrapTextWidth(e.Text, e.FontSize, e.Bold, e.CharSpacing, false);
                    var endX = e.X + w;
                    if (endX > maxEndX) maxEndX = endX;
                }
                var lineTextWidth = maxEndX - minX;
                var shift = paragraph.Alignment == "center"
                    ? Math.Max(0, (lw - lineTextWidth) / 2f)
                    : Math.Max(0, lw - lineTextWidth);
                foreach (var e in lineEntries)
                {
                    DrawRunShading(e.Text, e.X + shift, e.Y, e.FontSize, e.Bold, e.CharSpacing,
                        false, e.Shading, e.MaxWidth);
                    state.CurrentPage!.AddText(e.Text, e.X + shift, e.Y, e.FontSize, e.Color,
                        bold: e.Bold, italic: e.Italic, underline: e.Underline, charSpacing: e.CharSpacing,
                        wordSpacing: 0,
                        preferredFontName: e.FontName, maxWidth: e.MaxWidth, underlineWidth: e.UlWidth);
                }
            }
            lineEntries.Clear();
        }

        // Detect CJK context: if any run contains CJK text, whitespace-only
        // underlined runs should use CJK half-width (500/1000) for space metrics
        // to match Word/LibreOffice rendering of form-fill underline lines.
        var hasCjkContext = paragraph.Runs.Any(r =>
            !string.IsNullOrEmpty(r.Text) && r.Text.Any(c => c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c)));

        // Extend rightEdge for tab-leader paragraphs so dot-filled text doesn't wrap
        if (paragraph.TabStops is { Count: > 0 }
            && paragraph.TabStops.Any(ts => ts.Leader is "dot" or "hyphen" or "underscore"))
        {
            var maxTabPos = paragraph.TabStops.Max(ts => ts.Position);
            var expandedRight = state.Options.MarginLeft + maxTabPos / 0.725f;
            if (expandedRight > rightEdge)
                rightEdge = expandedRight;
        }

        string? prevRenderedSegment = null;
        for (var ri = 0; ri < paragraph.Runs.Count; ri++)
        {
            var run = paragraph.Runs[ri];
            if (string.IsNullOrEmpty(run.Text)) continue;

            // Lookahead: is there a non-empty run after this one (so the segment-end
            // flush has a same-line follower whose start position depends on this
            // chunk filling its allocated slot)?
            bool hasFollower = false;
            for (var fi = ri + 1; fi < paragraph.Runs.Count; fi++)
            {
                if (!string.IsNullOrEmpty(paragraph.Runs[fi].Text)) { hasFollower = true; break; }
            }

            // Register footnote reference for bottom-of-page rendering
            if (!string.IsNullOrEmpty(run.FootnoteId))
                state.AddFootnoteReference(run.FootnoteId);

            var runFs = run.FontSize > 0 ? run.FontSize : defaultFontSize;
            var runColor = run.Color ?? paragraph.Color;

            // Split run text by hard line breaks first (from <w:br/>)
            var hardLines = run.Text.Split('\n');
            for (var hi = 0; hi < hardLines.Length; hi++)
            {
                // Force line break for each \n (except before the first segment)
                if (hi > 0)
                {
                    // The line ending at this <w:br/> is the last visual line
                    // of the preceding segment, so it must not be justified.
                    FlushLineEntries(isLastLine: true);
                    AdvanceToContinuationLine(runFs, run.FontName);
                    currentX = baseX;
                    isFirstLine = false;
                }

                // For centered/right text, use Helvetica widths for positioning
                // (matches actual rendering; multi-format runs have no Tz compression).
                // For left-aligned text, keep Calibri widths to preserve layout matching.
                var isCenterRight = paragraph.Alignment is "center" or "right";
                var useCalibri = isCenterRight ? false : state.Options.UseCalibriWidths;
                // When the run font is a serif (Times New Roman etc.) inside a Calibri-default
                // document, Calibri Latin glyphs are ~5% wider than the serif glyphs Word
                // actually renders. Apply the s_serifRunInCalibri flag so downstream
                // EstimateWrapTextWidth/EstimateCalibrTextWidth calls scale the estimate down,
                // matching Word's wrap decisions for serif runs in Calibri-default docs.
                s_serifRunInCalibri = useCalibri && IsSerifFont(run.FontName);
                // Mirror simple-format path: per-run flags for wide sans-serif (Franklin Gothic
                // etc.) and Helvetica-fallback fonts (AvenirNext etc.) so EstimateWrapTextWidth
                // applies the correct Latin reduction in this multi-format wrap path too.
                s_overrideWidths = GetFontOverrideWidths(run.FontName);
                s_wideSansSerifFont = IsWideSansSerifFont(run.FontName) && s_overrideWidths == null;

                // Handle tabs directly so their position is not flattened into spaces.
                // Explicit stops take precedence; otherwise use the document's tab grid.
                var segmentText = hardLines[hi];
                if (segmentText.StartsWith("\t", StringComparison.Ordinal))
                {
                    var relX = currentX - state.Options.MarginLeft;
                    DocxTabStop? matchedStop = null;
                    if (paragraph.TabStops is { Count: > 0 })
                    {
                        foreach (var ts in paragraph.TabStops)
                        {
                            if (ts.Position > relX + 1)
                            {
                                matchedStop = ts;
                                break;
                            }
                        }
                    }
                    if (matchedStop != null)
                    {
                        var leaderChar = matchedStop.Leader switch
                        {
                            "dot" => '.',
                            "hyphen" => '-',
                            "underscore" => '_',
                            _ => (char?)null
                        };
                        if (leaderChar != null)
                        {
                            var leaderCharWidth = GetTabLeaderCharWidth(leaderChar.Value, runFs, hasCjkContext);
                            var gapWidth = matchedStop.Position - relX;
                            var fillCount = Math.Max(1, (int)(gapWidth / leaderCharWidth));
                            var leaderText = new string(leaderChar.Value, fillCount);
                            state.EnsurePage();
                            state.CurrentPage!.AddText(leaderText, currentX, state.CurrentY + run.VerticalPosition, runFs, runColor,
                                bold: run.Bold, charSpacing: run.CharSpacing, preferredFontName: run.FontName,
                                maxWidth: gapWidth > 0 ? gapWidth : (float?)null);
                        }
                        currentX = state.Options.MarginLeft + matchedStop.Position;
                        segmentText = segmentText.Substring(1);
                    }
                    else
                    {
                        var defaultTabStop = s_defaultTabStopPt > 0 ? s_defaultTabStopPt : 36f;
                        var nextStop = (float)(Math.Floor(relX / defaultTabStop) + 1) * defaultTabStop;
                        currentX = state.Options.MarginLeft + nextStop;
                        segmentText = segmentText.Substring(1);
                    }
                    if (segmentText.Length == 0)
                        continue;
                }

                var segment = ExpandTabs(segmentText, runFs, paragraph.TabStops, useCalibri, currentXOffset: currentX - state.Options.MarginLeft);
                segment = AddInterScriptSpacing(segment, paragraph.AutoSpaceDE, paragraph.AutoSpaceDN);
                if (string.IsNullOrEmpty(segment)) continue;

                // Add inter-script gap at run boundaries (Latin↔CJK) for centered/right text
                if (isCenterRight && prevRenderedSegment != null && NeedInterRunScriptGap(prevRenderedSegment, segment))
                {
                    currentX += runFs * 500f / 1000f;
                }
                // For left/justified paragraphs, inject a thin space at run boundaries where
                // a Latin/digit↔CJK script change occurs (mirrors AddInterScriptSpacing behavior
                // for within-run boundaries). Otherwise digit↔CJK transitions split across runs
                // (e.g. a TimesNewRoman "5-7" run followed by a CJK "個" run) collapse with no
                // visible gap, causing tighter wrapping than Word and bumping headings to the
                // wrong page.
                else if (!isCenterRight && prevRenderedSegment != null
                    && NeedInterRunInterScriptSpace(prevRenderedSegment, segment))
                {
                    segment = "\u2009" + segment;
                }
                prevRenderedSegment = segment;

                // For whitespace-only underlined runs in CJK context, use CJK half-width
                // space metric (500/1000) for layout and underline width calculation.
                var isWhitespaceUnderline = run.Underline && string.IsNullOrWhiteSpace(segment) && hasCjkContext;
                var cjkSpaceWidth = isWhitespaceUnderline ? runFs * 500f / 1000f : 0f;

                // When segment contains CJK characters, the PDF renderer uses CJK fonts
                // for the entire text block, so ASCII spaces use CJK half-width (500/1000).
                var segmentHasCjk = hasCjkContext && segment.Any(c => c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c));
                var effectiveSpaceWidth = (isWhitespaceUnderline || segmentHasCjk)
                    ? runFs * 500f / 1000f
                    : runFs * GetWrapCharWidth(' ', useCalibri) / 1000f;

                // Preserve leading whitespace at paragraph start (e.g. a `<w:tab/>`
                // in its own run expanded by ExpandTabs to spaces). The inter-word
                // accumulator below otherwise drops these because pendingText is
                // empty and currentX equals baseX, collapsing the first-line indent.
                if (isFirstLine && currentX <= baseX + 0.1f
                    && segment.Length > 0 && segment[0] == ' ')
                {
                    int leadCount = 0;
                    while (leadCount < segment.Length && segment[leadCount] == ' ') leadCount++;
                    var leadSpaceW = runFs * GetWrapCharWidth(' ', useCalibri) / 1000f;
                    currentX += leadCount * leadSpaceW;
                    segment = segment.Substring(leadCount);
                    if (string.IsNullOrEmpty(segment)) continue;
                }

                // Split segment by spaces for word wrapping, but accumulate text
                // per line to produce fewer AddText calls (improves text extraction).
                var words = segment.Split(' ');
                var pendingText = "";
                var pendingX = currentX;

                // When wrapping uses Calibri widths but the run's actual font is
                // non-Calibri (e.g. Times New Roman), glyph widths differ —
                // especially uppercase letters which are substantially wider in
                // serif fonts. Apply a correction factor so wrapping decisions
                // better match the actual font width. Note: serif bold is
                // already handled inside EstimateCalibrTextWidth via the
                // s_serifRunInCalibri Times-widths path (with a +6% bold bump),
                // so no outer factor is needed here for serif. Sans-serif bold
                // (Arial/Helvetica) still needs +18% because EstimateCalibrTextWidth
                // models Calibri (not Arial) widths for non-serif runs.
                var nonCalibriWidthFactor = 1f;
                if (useCalibri && run.FontName != null
                    && !run.FontName.Contains("Calibri", StringComparison.OrdinalIgnoreCase))
                {
                    if (run.Bold && !IsSerifFont(run.FontName))
                        nonCalibriWidthFactor = 1.18f;
                }

                // When a CJK paragraph has pure-Latin runs (e.g. "PECVD"),
                // EstimateWrapTextWidth sees no CJK in the word and applies only
                // 8% Latin reduction instead of the 22% CJK-context reduction.
                // Pre-compute correction factor to match CJK font Latin glyph widths.
                var cjkLatinCorrection = 1f;
                if (!useCalibri && hasCjkContext)
                {
                    var nonCjkKeep = run.Bold ? 0.95f : (s_serifFont ? 0.90f : 0.92f);
                    cjkLatinCorrection = 0.78f / nonCjkKeep;
                }

                for (var wi = 0; wi < words.Length; wi++)
                {
                    var word = words[wi];
                    // For sans-serif Bold runs in a Calibri-default doc, nonCalibriWidthFactor
                    // (1.18) compensates Arial Bold Latin glyph width vs Calibri. However, CJK
                    // fullwidth glyphs (1000/1000 advance) are NOT widened by Bold weight, so
                    // applying the factor to CJK-containing words over-inflates the estimate by
                    // ~18% per CJK char (~7pt for a 4-char Chinese label at 9.5pt). Skip the
                    // factor when the word contains any CJK ideograph; the small Latin
                    // punctuation portion (e.g. trailing ":") is negligible.
                    var effectiveFactor = nonCalibriWidthFactor;
                    if (effectiveFactor > 1f)
                    {
                        foreach (var wc in word)
                        {
                            if (wc >= '\u2E80' && !char.IsHighSurrogate(wc) && !char.IsLowSurrogate(wc))
                            { effectiveFactor = 1f; break; }
                        }
                    }
                    var wordWidth = EstimateWrapTextWidth(word, runFs, run.Bold, run.CharSpacing, useCalibri) * effectiveFactor;
                    // Apply CJK Latin correction for pure-Latin words in CJK paragraph
                    if (cjkLatinCorrection < 1f && word.Length > 0)
                    {
                        bool wordHasCjk = false;
                        foreach (var wc in word)
                            if (wc >= '\u2E80' && !char.IsHighSurrogate(wc) && !char.IsLowSurrogate(wc))
                            { wordHasCjk = true; break; }
                        if (!wordHasCjk)
                            wordWidth *= cjkLatinCorrection;
                    }
                    var spaceWidth = wi > 0
                        ? effectiveSpaceWidth + run.CharSpacing
                        : 0;

                    // Check if word fits on current line. For exact line spacing,
                    // only skip wrapping when overflow is small enough that Tz can
                    // compress; otherwise legitimate multi-line content (e.g. CJK
                    // bibliography entries) must wrap to avoid overflowing the right margin.
                    var lineCapacity = isFirstLine ? firstLineWidth : availableWidth;
                    // Cap the "exact-spacing" overflow tolerance at ~1 glyph width.
                    // The 10% relative slack alone is too generous for wide pages with
                    // CJK content (e.g. 520pt line × 10% = 52pt ≈ 4 Chinese chars),
                    // which would let several full-width glyphs leak past the right
                    // margin instead of wrapping. Tz compression should only be
                    // covering sub-character estimation noise.
                    var exactSlack = Math.Min(lineCapacity * 0.10f, runFs);
                    var skipWrapForExact = paragraph.LineSpacingExact
                        && (currentX + spaceWidth + wordWidth) - rightEdge <= exactSlack;
                    // Word allows a small overhang for line-ending closing punctuation
                    // (closing paren/bracket/quote, period, comma, semicolon, colon) due to
                    // optical kerning / "punctuation hang". Mirror this with a small slack
                    // so words like "parenthetically)" don't get pushed to the next line by
                    // a sub-glyph estimation overshoot of the preceding bold serif run
                    // (e.g. "[B] Citation … (or parenthetically)" in the MSc Thesis template,
                    // where the Calibri×1.06 estimate of TNR Bold over-allocates the bold-run
                    // width by ~2.7pt). Limited to runFs * 0.25 (~3.5pt at 14pt) so legitimate
                    // overflows still wrap; gated on closing punctuation only so paragraphs
                    // with mid-sentence words (e.g. PAGE NUMBERING "should be / bottom centered")
                    // are unaffected.
                    var skipWrapForTrailingPunct = false;
                    if (!skipWrapForExact && word.Length > 0)
                    {
                        var lastCh = word[word.Length - 1];
                        if (lastCh == ')' || lastCh == ']' || lastCh == '}'
                            || lastCh == '.' || lastCh == ',' || lastCh == ';' || lastCh == ':'
                            || lastCh == '"' || lastCh == '\'' || lastCh == '\u201D' || lastCh == '\u2019')
                        {
                            var punctSlack = runFs * 0.5f;
                            if ((currentX + spaceWidth + wordWidth) - rightEdge <= punctSlack)
                                skipWrapForTrailingPunct = true;
                        }
                    }
                    if (!skipWrapForExact && !skipWrapForTrailingPunct && currentX + spaceWidth + wordWidth > rightEdge && (pendingText.Length > 0 || currentX > baseX + 1))
                    {
                        // When pendingText is empty and the word contains CJK characters,
                        // skip wrapping to fill remaining space on the current line.
                        // The CJK break loop below will split the text at character boundaries.
                        var remainingWidth = rightEdge - currentX - spaceWidth;
                        var canCjkBreak = pendingText.Length == 0
                            && word.Length > 1
                            && remainingWidth >= runFs * 0.9f
                            && word.Any(c => c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c));

                        if (!canCjkBreak)
                        {
                            // Flush pending text before wrapping. Pass null maxWidth — this
                            // chunk is at end-of-line with no follower, so we don't need
                            // wordSpacing/Tz adjustments. Letting it render at natural width
                            // avoids over-stretching that would make left-aligned bullet
                            // paragraphs look justified.
                            if (pendingText.Length > 0)
                            {
                                BufferOrEmit(pendingText, pendingX, state.CurrentY + run.VerticalPosition, runFs, runColor, run.Bold, run.Italic, run.Underline, run.CharSpacing, run.FontName, null, null, run.Shading);
                                pendingText = "";
                            }
                            FlushLineEntries();
                            // Wrap to next line
                            AdvanceToContinuationLine(runFs, run.FontName);
                            currentX = baseX;
                            pendingX = currentX;
                            isFirstLine = false;
                            spaceWidth = 0;
                        }
                    }

                    // Add inter-word space when:
                    //   * pendingText already has content from this run (normal case), OR
                    //   * a previous run on the same line has already advanced currentX past
                    //     baseX (e.g., italic "et al" followed by a run whose text begins
                    //     with " (1999)..."). After Split(' '), words[0]=="" causes the
                    //     leading space to otherwise be dropped, gluing the runs together.
                    if (wi > 0 && (pendingText.Length > 0 || currentX > baseX + 0.1f))
                    {
                        pendingText += " ";
                        currentX += spaceWidth;
                    }

                    pendingText += word;
                    currentX += wordWidth;

                    // Break oversized CJK words at character boundaries (kinsoku).
                    // For exact line spacing, only break when overflow is significant
                    // (not just minor estimation noise that Tz can compress away).
                    var cjkLineCapacity = isFirstLine ? firstLineWidth : availableWidth;
                    var cjkExactSlack = Math.Min(cjkLineCapacity * 0.10f, runFs);
                    var skipCjkBreakForExact = paragraph.LineSpacingExact
                        && currentX - rightEdge <= cjkExactSlack;
                    while (!skipCjkBreakForExact && currentX > rightEdge && pendingText.Length > 1)
                    {
                        var breakAt = -1;
                        float accWidth = 0;
                        for (var ci = 0; ci < pendingText.Length; ci++)
                        {
                            var charW = runFs * GetWrapCharWidth(pendingText[ci], useCalibri) / 1000f;
                            // In CJK paragraph context, Latin chars render with CJK font's
                            // narrower Latin glyphs. Apply 22% reduction for non-fullwidth chars.
                            if (!useCalibri && hasCjkContext
                                && GetWrapCharWidth(pendingText[ci], useCalibri) != 1000
                                && pendingText[ci] >= '!' && pendingText[ci] <= '~')
                            {
                                charW *= 0.78f;
                            }
                            accWidth += charW;
                            // Update break point before overflow check so the last
                            // fitting character is included on the current line.
                            if (ci > 0 && (GetWrapCharWidth(pendingText[ci], useCalibri) == 1000 || GetWrapCharWidth(pendingText[ci - 1], useCalibri) == 1000))
                            {
                                if (!IsNoStartChar(pendingText[ci]) && !IsNoEndChar(pendingText[ci - 1]))
                                    breakAt = ci;
                            }
                            if (pendingX + accWidth > rightEdge && breakAt >= 0)
                                break;
                        }
                        if (breakAt <= 0) break;
                        var cjkBrkMaxW = rightEdge - pendingX;
                        BufferOrEmit(pendingText[..breakAt], pendingX, state.CurrentY + run.VerticalPosition, runFs, runColor, run.Bold, run.Italic, run.Underline, run.CharSpacing, run.FontName, cjkBrkMaxW > 0 ? cjkBrkMaxW : (float?)null, null, run.Shading);
                        FlushLineEntries();
                        pendingText = pendingText[breakAt..];
                        AdvanceToContinuationLine(runFs, run.FontName);
                        currentX = baseX + EstimateWrapTextWidth(pendingText, runFs, run.Bold, run.CharSpacing, useCalibri) * nonCalibriWidthFactor;
                        pendingX = baseX;
                        isFirstLine = false;
                    }
                }

                // Flush remaining text for this segment
                if (pendingText.Length > 0)
                {
                    // For whitespace-only underlined runs in CJK context, pass explicit
                    // underline width based on CJK space metric so the form-fill line
                    // matches Word/LibreOffice rendering width.
                    float? ulWidth = isWhitespaceUnderline
                        ? pendingText.Length * cjkSpaceWidth
                        : null;
                    // Constrain each segment's maxWidth to its estimated width so Tz
                    // compression prevents overlap when the actual font renders wider
                    // than the Calibri-estimated layout width — but only when a same-line
                    // follower run exists. Without a follower, leaving maxWidth=null
                    // lets the chunk render at its natural width and avoids
                    // wordSpacing-fill stretching that would make the trailing run look
                    // justified (e.g. final bold run "Times New Roman 12").
                    float? segMaxWParam = null;
                    if (hasFollower)
                    {
                        // When the segment ends with a trailing inter-run space and the
                        // word widths were inflated via nonCalibriWidthFactor>1 (e.g.
                        // TNR Bold or Arial Bold layered over Calibri estimates), the
                        // wordSpacing-fill in BufferOrEmit's non-buffered emit absorbs
                        // the inflation excess into that single trailing space —
                        // visibly doubling the gap to the next run. De-inflate
                        // currentX so the trailing space renders at its natural width
                        // and the next run begins tight against it.
                        if (nonCalibriWidthFactor > 1f
                            && pendingText.Length > 0
                            && pendingText[^1] == ' ')
                        {
                            var trimmedWords = pendingText.TrimEnd(' ');
                            if (trimmedWords.Length > 0)
                            {
                                var natWordsWidth = EstimateWrapTextWidth(trimmedWords, runFs, run.Bold, run.CharSpacing, useCalibri);
                                var inflationExcess = natWordsWidth * (nonCalibriWidthFactor - 1f);
                                if (inflationExcess > 0)
                                    currentX -= inflationExcess;
                            }
                        }
                        var segEstWidth = currentX - pendingX;
                        var segMaxW = segEstWidth > 0 ? segEstWidth : rightEdge - pendingX;
                        segMaxWParam = segMaxW > 0 ? segMaxW : (float?)null;
                    }
                    BufferOrEmit(pendingText, pendingX, state.CurrentY + run.VerticalPosition, runFs, runColor, run.Bold, run.Italic, run.Underline, run.CharSpacing, run.FontName, segMaxWParam, ulWidth, run.Shading);
                }

            }
        }

        FlushLineEntries(isLastLine: true);
        state.AdvanceY(lineHeight);
        s_overrideWidths = null;
        s_wideSansSerifFont = false;
        s_serifRunInCalibri = false;
    }
}

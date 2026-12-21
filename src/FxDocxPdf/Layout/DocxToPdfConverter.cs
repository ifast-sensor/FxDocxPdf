// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

/// <summary>
/// Converts Word (.docx) files to PDF documents.
/// Renders paragraphs, tables, and images using the built-in Helvetica font.
/// </summary>
internal static partial class DocxToPdfConverter
{
    // Single-spaced line height ≈ fontSize × this factor (ascent + descent for typical fonts)
    private const float FontMetricsFactor = 1.17f;
    // Times New Roman / Georgia metric factor: these serif fonts have smaller ascent/descent
    // ratios than Calibri, so the standard factor over-estimates line height.
    // TNR: (usWinAscent+usWinDescent)/unitsPerEm ≈ 1.107, but Word's "auto" line
    // calculation also adds external leading (sTypoLineGap), giving an effective
    // single-line height of ~1.151 × fontSize.  Measured against Word/Office PDF
    // for Template for MSc Thesis (TNR 14pt, line=360 auto = 1.5× single):
    // reference per-line spacing = 24.18pt → 24.18/(14×1.5) = 1.151.
    private const float FontMetricsFactorTimesNewRoman = 1.151f;
    // CJK font metric factor: East Asian fonts (SimSun, PMingLiU, MS Gothic, etc.)
    // have taller ascent+descent.  Measured from LibreOffice reference:
    // 12pt SimSun single-spaced ≈ 15.5pt line height → 1.29 × fontSize.
    // Only applied when paragraph has NO explicit w:line (auto spacing fallback).
    private const float FontMetricsFactorCJK = 1.29f;
    private const float LegacyWordTableCjkMetricsFactor = 1.35f;
    // AvenirNext LT Pro / Avenir metric factor: this sans-serif family has a more
    // compact ascent+descent than Helvetica (which we fall back to when Avenir is
    // missing). Measured against LibreOffice's LiberationSerif substitute on the
    // Modern Living template: 11pt body with line=259 (auto, ~1.079×) renders at
    // ~28.5px @150DPI vs ~29px with the default 1.17 factor → ~1.15 ratio.
    private const float FontMetricsFactorAvenir = 1.15f;
    // Franklin Gothic Book / Demi metric factor: measured against the LibreOffice
    // reference PDF for the Class News template (Franklin Gothic Book body, 11pt,
    // line=269 auto = 1.121×). LibreOffice produces a baseline-to-baseline gap of
    // exactly 14.0pt → factor = 14.0 / (11 × 269/240) = 1.136. The previous 1.149
    // matched Word's slightly looser 14.16pt but caused ~0.16pt/line drift vs the
    // LibreOffice reference, accumulating to ~2.6pt over the body text region and
    // shifting subsequent paragraphs visibly down the page.
    private const float FontMetricsFactorFranklinGothic = 1.136f;
    // Helvetica ascent ratio: visual top of text is baseline + fontSize × AscentRatio
    private const float AscentRatio = 1.075f;
    // Calibri-to-Helvetica width ratio: most DOCX documents use Calibri (default since Word 2007).
    // Used only as a fallback; per-character Calibri widths are used when available.
    private const float CalibriWidthScale = 0.87f;

    // Per-conversion flag: true when the document's default font is a serif font
    // (Times New Roman, Georgia, etc.), which has narrower Latin glyphs than Helvetica.
    // Used to apply a stronger width reduction in EstimateWrapTextWidth.
    [ThreadStatic] private static bool s_serifFont;

    // Per-paragraph/cell flag: set when the run font is a serif font (Times New Roman,
    // Georgia, etc.) inside a document whose default font is Calibri. Calibri Latin
    // glyphs are noticeably wider than serif glyphs (e.g. Calibri 'a'=507, 'e'=515 vs
    // Times 'a'=444, 'e'=444), so the Calibri-width estimate is ~5% too wide for serif
    // runs. Without this correction WordWrap wraps trailing words (e.g. "publication.")
    // to a new line that Word fits comfortably on the previous line.
    [ThreadStatic] private static bool s_serifRunInCalibri;

    // Per-paragraph override: when set, WordWrap uses these character widths instead of
    // Helvetica/Calibri metrics. Used for fonts with significantly different glyph widths
    // (e.g. Century Gothic) where Helvetica is a poor proxy.
    [ThreadStatic] private static int[]? s_overrideWidths;

    [ThreadStatic] private static string? s_preferredWrapFontName;

    // Per-paragraph flag: set when the run font is a wide sans-serif (Franklin Gothic,
    // etc.) whose Latin glyphs are close to Helvetica width. In that case the default
    // 8% Latin reduction in EstimateWrapTextWidth produces too-narrow estimates,
    // causing WordWrap to over-pack lines that then trigger Tz compression at render.
    [ThreadStatic] private static bool s_wideSansSerifFont;

    // Per-paragraph/cell flag: Taiwan Kai fonts use Latin glyphs that are closer
    // to monospaced/full-width than the PMingLiU/SimSun reduction path assumes.
    [ThreadStatic] private static bool s_taiwanKaiFont;

    // Document-level default tab stop in points, parsed from word/settings.xml.
    // Used to snap auto-numbered list-label body text to the next tab stop when the
    // label overflows its hanging-indent slot. Word's spec default is 720 twips (36pt);
    // many CJK templates use 480 twips (24pt).
    [ThreadStatic] private static float s_defaultTabStopPt;

    // Document-level default font name (resolved through theme), used as a fallback
    // when paragraph/run-level font name is unspecified — important for line-height
    // calculation (GetFontMetricsFactor) on themed documents like the Modern Living
    // template whose body uses theme minorHAnsi → "AvenirNext LT Pro Medium" without
    // an explicit per-paragraph font.
    [ThreadStatic] private static string? s_defaultFontName;

    /// <summary>
    /// Options for controlling DOCX-to-PDF conversion.
    /// </summary>
    // Each section can change the effective page size. Keep these mutable values local to one render.
    internal sealed class LayoutSettings
    {
        /// <summary>Default font size in points (default: 11).</summary>
        public float FontSize { get; set; } = 11;

        /// <summary>Page left margin in points (default: 72 = 1 inch).</summary>
        public float MarginLeft { get; set; } = 72;

        /// <summary>Page top margin in points (default: 72 = 1 inch).</summary>
        public float MarginTop { get; set; } = 72;

        /// <summary>Page right margin in points (default: 72 = 1 inch).</summary>
        public float MarginRight { get; set; } = 72;

        /// <summary>Page bottom margin in points (default: 72 = 1 inch).</summary>
        public float MarginBottom { get; set; } = 72;

        /// <summary>Line spacing multiplier (default: 1.15).</summary>
        public float LineSpacing { get; set; } = 1.15f;

        /// <summary>Page width in points (default: 612 = US Letter).</summary>
        public float PageWidth { get; set; } = 612;

        /// <summary>Page height in points (default: 792 = US Letter).</summary>
        public float PageHeight { get; set; } = 792;

        internal float? PageWidthOverride { get; set; }
        internal float? PageHeightOverride { get; set; }
        internal float? MarginLeftOverride { get; set; }
        internal float? MarginTopOverride { get; set; }
        internal float? MarginRightOverride { get; set; }
        internal float? MarginBottomOverride { get; set; }

        /// <summary>Document grid line pitch in points (0 = no grid).</summary>
        public float GridLinePitch { get; set; }

        /// <summary>Header margin in points (distance from page top to header).</summary>
        public float HeaderMargin { get; set; } = 36;

        /// <summary>Footer margin in points (distance from page bottom to footer).</summary>
        public float FooterMargin { get; set; } = 36;

        /// <summary>Use Calibri widths for word-wrap layout (true for Calibri-based docs, false for Arial/Helvetica-based).</summary>
        public bool UseCalibriWidths { get; set; } = true;

        /// <summary>Whether paragraphs inside table cells snap to the document line grid.</summary>
        public bool SnapToGridInTableCells { get; set; } = true;

        /// <summary>Whether adjacent paragraph before/after spacing collapses to the larger value.</summary>
        public bool CollapseParagraphSpacing { get; set; } = true;

        internal bool LegacyTableIndent { get; set; }
    }

    private static void ApplyPageLayoutOverrides(LayoutSettings options)
    {
        if (options.PageWidthOverride.HasValue) options.PageWidth = options.PageWidthOverride.Value;
        if (options.PageHeightOverride.HasValue) options.PageHeight = options.PageHeightOverride.Value;
        if (options.MarginLeftOverride.HasValue) options.MarginLeft = options.MarginLeftOverride.Value;
        if (options.MarginTopOverride.HasValue) options.MarginTop = options.MarginTopOverride.Value;
        if (options.MarginRightOverride.HasValue) options.MarginRight = options.MarginRightOverride.Value;
        if (options.MarginBottomOverride.HasValue) options.MarginBottom = options.MarginBottomOverride.Value;
    }

    private static void ValidatePageArea(LayoutSettings options)
    {
        if (options.PageWidth <= options.MarginLeft + options.MarginRight ||
            options.PageHeight <= options.MarginTop + options.MarginBottom)
            throw new DocxConversionException(ConversionError.InvalidOptions);
    }

    private static void ApplyPageLayout(LayoutSettings options, DocxPageLayout layout)
    {
        options.PageWidth = options.PageWidthOverride ?? layout.PageWidth;
        options.PageHeight = options.PageHeightOverride ?? layout.PageHeight;
        options.MarginLeft = options.MarginLeftOverride ?? layout.MarginLeft;
        options.MarginTop = options.MarginTopOverride ?? layout.MarginTop;
        options.MarginRight = options.MarginRightOverride ?? layout.MarginRight;
        options.MarginBottom = options.MarginBottomOverride ?? layout.MarginBottom;
        options.GridLinePitch = layout.GridLinePitch;
        options.HeaderMargin = layout.HeaderMargin;
        options.FooterMargin = layout.FooterMargin;
        ValidatePageArea(options);
    }

    /// <summary>
    /// Converts a DOCX stream to a PDF document.
    /// </summary>
    internal static PdfDocument Convert(Stream docxStream, LayoutSettings? options = null)
    {
        options ??= new LayoutSettings();
        ApplyPageLayoutOverrides(options);
        var docxDoc = DocxReader.Read(docxStream);

        // Apply page layout from DOCX if available
        if (docxDoc.PageLayout is { } layout)
            ApplyPageLayout(options, layout);
        else
            ValidatePageArea(options);

        // Apply document default line spacing from styles.xml docDefaults
        if (docxDoc.DefaultLineSpacing > 0 && !docxDoc.DefaultLineSpacingAbsolute)
            options.LineSpacing = docxDoc.DefaultLineSpacing;

        // Choose wrap metrics from the effective document default font.
        // Many Word docs use theme fonts (e.g., minorHAnsi -> Cambria), so always using
        // Calibri widths can under-wrap and reduce page count.
        if (!string.IsNullOrWhiteSpace(docxDoc.DefaultFontName))
        {
            options.UseCalibriWidths = docxDoc.DefaultFontName.Contains("Calibri", StringComparison.OrdinalIgnoreCase);
            s_serifFont = IsSerifFont(docxDoc.DefaultFontName);
            s_defaultFontName = docxDoc.DefaultFontName;
        }
        else
        {
            s_serifFont = false;
            s_defaultFontName = null;
        }

        s_defaultTabStopPt = docxDoc.DefaultTabStopPt > 0 ? docxDoc.DefaultTabStopPt : 36f;
        options.SnapToGridInTableCells = docxDoc.CompatibilityMode > 12;
        options.CollapseParagraphSpacing = docxDoc.CompatibilityMode > 12;
        options.LegacyTableIndent = docxDoc.CompatibilityMode <= 14;

        var pdfDoc = new PdfDocument();

        // Pass preferred CJK font from DOCX to PDF writer for correct font selection
        if (!string.IsNullOrWhiteSpace(docxDoc.DefaultEastAsiaFontName))
            pdfDoc.PreferredCjkFontName = docxDoc.DefaultEastAsiaFontName;

        // Pre-scan section breaks to build correct section layout mapping.
        // In OOXML, sectPr in a paragraph defines the layout of the section ENDING at that paragraph.
        // We collect layouts in order: [section1_layout, section2_layout, ...body_layout]
        // Then section N uses sectionLayouts[N] and when we hit break N, we switch to sectionLayouts[N+1].
        var sectionLayouts = new List<DocxPageLayout>();
        foreach (var element in docxDoc.Elements)
        {
            if (element is DocxParagraph p && p.SectionBreak is { } sb)
                sectionLayouts.Add(sb);
        }
        if (docxDoc.PageLayout is { } bodyLayout2)
            sectionLayouts.Add(bodyLayout2);

        // Apply first section's layout (or body layout as fallback)
        if (sectionLayouts.Count > 0)
            ApplyPageLayout(options, sectionLayouts[0]);

        // Pre-process: apply contextualSpacing rules — suppress spacing between
        // same-style consecutive paragraphs when either has contextualSpacing set.
        var processedElements = new List<DocxElement>(docxDoc.Elements.Count);
        for (int i = 0; i < docxDoc.Elements.Count; i++)
        {
            var element = docxDoc.Elements[i];
            if (element is DocxParagraph currPara
                && i + 1 < docxDoc.Elements.Count
                && docxDoc.Elements[i + 1] is DocxParagraph nextPara
                && (currPara.ContextualSpacing || nextPara.ContextualSpacing)
                && !string.IsNullOrEmpty(currPara.StyleId)
                && currPara.StyleId == nextPara.StyleId
                && currPara.SpacingAfter > 0)
            {
                element = currPara with { SpacingAfter = 0 };
            }
            processedElements.Add(element);
        }

        var state = new RenderState(pdfDoc, options);

        // Adjust top margin when header content is taller than the default header area
        if (!options.MarginTopOverride.HasValue && docxDoc.HeaderElements is { Count: > 0 })
        {
            var headerContentHeight = EstimateElementsHeight(TrimTrailingEmptyParagraphs(docxDoc.HeaderElements), options, headerFooter: true);
            var headerAreaHeight = options.MarginTop - options.HeaderMargin;
            if (headerAreaHeight < 0) headerAreaHeight = 0; // header starts below marginTop
            if (headerContentHeight > headerAreaHeight)
            {
                // Preserve a reasonable gap between header area and body content.
                // When headerMargin > marginTop (header below nominal body start),
                // use half the original top margin as a gap, which approximates Word behavior.
                var gap = headerAreaHeight > 0 ? headerAreaHeight : Math.Max(6f, options.MarginTop / 2f);
                options.MarginTop = options.HeaderMargin + headerContentHeight + gap;
            }
        }
        // Adjust bottom margin when footer content is taller than the default footer area
        if (!options.MarginBottomOverride.HasValue && docxDoc.FooterElements is { Count: > 0 })
        {
            var footerContentHeight = EstimateElementsHeight(TrimTrailingEmptyParagraphs(docxDoc.FooterElements), options, headerFooter: true);
            var footerTopFromBottom = options.FooterMargin + footerContentHeight;
            if (footerTopFromBottom > options.MarginBottom)
                options.MarginBottom = footerTopFromBottom;
        }

        state.EnsurePage();
        // Record section 0 start page
        state.SectionStartPages.Add(0);

        // Initialize footnote support
        state.Footnotes = docxDoc.Footnotes;
        state.BaseMarginBottom = options.MarginBottom;

        var sectionIndex = 0;
        for (int elemIdx = 0; elemIdx < processedElements.Count; elemIdx++)
        {
            var element = processedElements[elemIdx];
            switch (element)
            {
                case DocxParagraph paragraph:
                    // keepNext: prevent orphaned heading at bottom of page.
                    // If this paragraph has keepNext and there is a following paragraph,
                    // ensure there is room for the heading + at least 2 body lines.
                    if (paragraph.KeepNext && elemIdx + 1 < processedElements.Count
                        && processedElements[elemIdx + 1] is DocxParagraph followPara
                        && state.CurrentPage != null)
                    {
                        var thisH = EstimateElementsHeight(new System.Collections.Generic.List<DocxElement> { paragraph }, state.Options);
                        var spacingBeforeH = paragraph.SpacingBefore > 0 ? paragraph.SpacingBefore : 0f;
                        var followFontSz = followPara.FontSize > 0 ? followPara.FontSize : state.Options.FontSize;
                        var followLineH = followFontSz * GetFontMetricsFactor(followPara.ParagraphFontName) *
                            (followPara.LineSpacing > 0 ? followPara.LineSpacing : state.Options.LineSpacing);
                        // Require space for heading + 2 follow lines (widow/orphan control)
                        var needed = spacingBeforeH + thisH + 2f * followLineH;
                        if (state.CurrentY - needed < state.Options.MarginBottom)
                        {
                            state.ForceNewPage();
                            // The follow paragraph may carry Word's stale
                            // lastRenderedPageBreak hint which would force a
                            // second page break, orphaning this heading.
                            state.SuppressNextLastRenderedPageBreak = true;
                        }
                    }

                    RenderParagraph(state, paragraph,
                        followedByTable: elemIdx + 1 < processedElements.Count && processedElements[elemIdx + 1] is DocxTable,
                        nextParagraph: elemIdx + 1 < processedElements.Count ? processedElements[elemIdx + 1] as DocxParagraph : null);
                    if (paragraph.FloatingTextBoxes is { Count: > 0 })
                        RenderFloatingTextBoxes(state, paragraph.FloatingTextBoxes, paragraph, state.LastParagraphStartY);
                    if (paragraph.ConnectorLines is { Count: > 0 })
                        RenderConnectorLines(state, paragraph.ConnectorLines, state.LastParagraphStartY);
                    if (paragraph.SectionBreak != null)
                    {
                        sectionIndex++;
                        if (sectionIndex < sectionLayouts.Count)
                        {
                            var nextLayout = sectionLayouts[sectionIndex];

                            // Exit multi-column mode before applying new layout
                            if (state.ColumnCount > 1)
                                state.ExitMultiColumnSection();

                            ApplyPageLayout(state.Options, nextLayout);

                            // Continuous sections don't force a new page
                            if (nextLayout.SectionType == "continuous")
                            {
                                // Enter multi-column if applicable
                                if (nextLayout.ColumnCount > 1)
                                    state.EnterMultiColumnSection(nextLayout.ColumnCount, nextLayout.ColumnSpacing, nextLayout.ColumnWidths, nextLayout.ColumnGaps);
                            }
                            else
                            {
                                // At hard section breaks, clear any accumulated PendingVerticalSpace
                                // from the closing section so it does not shift the next section's
                                // first content downward on the new page.
                                state.PendingVerticalSpace = 0;
                                state.ForceNewPage();
                                if (nextLayout.ColumnCount > 1)
                                    state.EnterMultiColumnSection(nextLayout.ColumnCount, nextLayout.ColumnSpacing, nextLayout.ColumnWidths, nextLayout.ColumnGaps);
                            }
                        }
                        else
                        {
                            if (state.ColumnCount > 1)
                                state.ExitMultiColumnSection();
                            state.PendingVerticalSpace = 0;
                            state.ForceNewPage();
                        }
                        // Record new section's start page
                        state.SectionStartPages.Add(pdfDoc.Pages.Count - 1);
                        state.CurrentSectionIndex = sectionIndex;
                    }
                    break;
                case DocxTable table:
                    RenderTable(state, table, elemIdx + 1 < processedElements.Count && processedElements[elemIdx + 1] is DocxTable);
                    break;
            }
        }

        // Ensure at least one page exists
        if (pdfDoc.Pages.Count == 0)
            pdfDoc.AddPage(options.PageWidth, options.PageHeight);

        // Render behindDoc images.
        // Page-relative behindDoc images act as watermarks and repeat on all pages.
        // Other behindDoc images render only on their anchor page.
        if (state.BehindDocImagesPerPage.Count > 0)
        {
            const float emuPerPt = 914400f / 72f;
            foreach (var (_, entries) in state.BehindDocImagesPerPage)
            {
                foreach (var (img, anchorY) in entries)
                {
                    var w = img.WidthEmu > 0 ? img.WidthEmu / emuPerPt : 200f;
                    var h = img.HeightEmu > 0 ? img.HeightEmu / emuPerPt : 150f;
                    var ax = img.RelativeFromH == "page"
                        ? img.OffsetXEmu / emuPerPt
                        : options.MarginLeft + img.OffsetXEmu / emuPerPt;
                    float ay;
                    if (img.RelativeFromV == "page")
                        ay = options.PageHeight - img.OffsetYEmu / emuPerPt;
                    else if (img.RelativeFromV == "paragraph")
                        ay = anchorY - img.OffsetYEmu / emuPerPt;
                    else
                        ay = options.PageHeight - options.MarginTop - img.OffsetYEmu / emuPerPt;
                    var isWatermark = img.RelativeFromH == "page" && img.RelativeFromV == "page";
                    if (isWatermark)
                    {
                        // Render on all pages as a repeating watermark
                        for (int pi = 0; pi < pdfDoc.Pages.Count; pi++)
                            pdfDoc.Pages[pi].AddImage(img.Content, ax, ay - h, w, h);
                    }
                    else
                    {
                        // Render only on the anchor page — find it from the dictionary key
                        foreach (var (pageIdx2, entries2) in state.BehindDocImagesPerPage)
                        {
                            if (entries2.Any(e => e.Image == img) && pageIdx2 >= 0 && pageIdx2 < pdfDoc.Pages.Count)
                            {
                                pdfDoc.Pages[pageIdx2].AddImage(img.Content, ax, ay - h, w, h);
                                break;
                            }
                        }
                    }
                }
            }
        }

        // Render header/footer background shapes on all pages.
        if (docxDoc.HeaderShapes is { Count: > 0 } || docxDoc.FooterShapes is { Count: > 0 })
        {
            var totalPages = pdfDoc.Pages.Count;
            for (int pi = 0; pi < totalPages; pi++)
            {
                var page = pdfDoc.Pages[pi];

                if (docxDoc.HeaderShapes is { Count: > 0 })
                {
                    foreach (var shape in docxDoc.HeaderShapes)
                        RenderHeaderFooterShape(page, options, shape);
                }

                if (docxDoc.FooterShapes is { Count: > 0 })
                {
                    foreach (var shape in docxDoc.FooterShapes)
                        RenderHeaderFooterShape(page, options, shape);
                }
            }
        }

        // Render footnotes on the last page
        state.RenderPageFootnotes();

        // Render headers and footers text on all pages
        // When full elements are available, use them; otherwise fall back to text-only rendering.
        // Footer/header elements that are all empty (e.g., content is in text boxes) are treated as absent.
        var hasHeaderElements = docxDoc.HeaderElements is { Count: > 0 }
            && docxDoc.HeaderElements.Any(e => e is DocxTable
                || (e is DocxParagraph p && (p.Runs.Any(r => !string.IsNullOrWhiteSpace(r.Text)) || p.Images.Count > 0)));
        var hasFooterElements = docxDoc.FooterElements is { Count: > 0 }
            && docxDoc.FooterElements.Any(e => e is DocxTable
                || (e is DocxParagraph p && (p.Runs.Any(r => !string.IsNullOrWhiteSpace(r.Text)) || p.Images.Count > 0)));

        // Check for per-section footer elements
        var hasSectionFooters = docxDoc.SectionFooterElements is { Count: > 0 }
            && docxDoc.SectionFooterElements.Any(f => f is { Count: > 0 });

        if (hasHeaderElements || hasFooterElements || hasSectionFooters)
        {
            var totalPages = pdfDoc.Pages.Count;
            // First page of section 0 honors body-sectPr titlePg (suppresses default header/footer
            // when no first-type reference is present, or uses the first-type reference when present).
            bool firstPageTitlePg = docxDoc.PageLayout?.TitlePg == true;
            var firstPageHeaderOverride = docxDoc.FirstPageHeaderElements;
            var firstPageFooterOverride = docxDoc.FirstPageFooterElements;
            for (int pi = 0; pi < totalPages; pi++)
            {
                var page = pdfDoc.Pages[pi];
                bool isFirstPageOfDoc = (pi == 0);
                bool suppressDefaultHeader = isFirstPageOfDoc && firstPageTitlePg;
                bool suppressDefaultFooter = isFirstPageOfDoc && firstPageTitlePg;
                if (!suppressDefaultHeader && hasHeaderElements)
                {
                    var headerStartY = page.Height - options.HeaderMargin;
                    RenderHeaderFooterElementsOnPage(page, options, docxDoc.HeaderElements!, headerStartY, pi, totalPages);
                }
                else if (suppressDefaultHeader && firstPageHeaderOverride is { Count: > 0 })
                {
                    var headerStartY = page.Height - options.HeaderMargin;
                    RenderHeaderFooterElementsOnPage(page, options, firstPageHeaderOverride, headerStartY, pi, totalPages);
                }

                // Determine footer elements for this page: prefer per-section, fall back to global
                List<DocxElement>? pageFooterElements = null;
                int sectionPageNum = -1;
                if (hasSectionFooters)
                {
                    // Find which section this page belongs to
                    int pageSectionIdx = 0;
                    for (int si = state.SectionStartPages.Count - 1; si >= 0; si--)
                    {
                        if (pi >= state.SectionStartPages[si])
                        {
                            pageSectionIdx = si;
                            break;
                        }
                    }
                    if (pageSectionIdx < docxDoc.SectionFooterElements!.Count)
                        pageFooterElements = docxDoc.SectionFooterElements[pageSectionIdx];

                    // Calculate section-relative page number using PageNumStart
                    // Walk backward to find nearest ancestor section with PageNumStart
                    int ancestorIdx = pageSectionIdx;
                    while (ancestorIdx > 0 && (ancestorIdx >= sectionLayouts.Count || sectionLayouts[ancestorIdx].PageNumStart < 0))
                        ancestorIdx--;
                    if (ancestorIdx >= 0 && ancestorIdx < sectionLayouts.Count && sectionLayouts[ancestorIdx].PageNumStart >= 0)
                    {
                        int pagesFromAncestor = pi - state.SectionStartPages[ancestorIdx];
                        sectionPageNum = sectionLayouts[ancestorIdx].PageNumStart + pagesFromAncestor;
                    }
                }
                // Fall back to global footer if no section-specific footer
                if (pageFooterElements == null && hasFooterElements)
                    pageFooterElements = docxDoc.FooterElements;

                // titlePg override: suppress default footer on first page (or use first-type override).
                if (suppressDefaultFooter)
                {
                    pageFooterElements = (firstPageFooterOverride is { Count: > 0 }) ? firstPageFooterOverride : null;
                }

                if (pageFooterElements is { Count: > 0 }
                    && pageFooterElements.Any(e => e is DocxTable
                        || (e is DocxParagraph pp && (pp.Runs.Any(r => !string.IsNullOrWhiteSpace(r.Text)) || pp.Images.Count > 0))))
                {
                    var trimmedFooter = TrimTrailingEmptyParagraphs(pageFooterElements);
                    var footerContentHeight = EstimateElementsHeight(trimmedFooter, options, headerFooter: true);
                    var footerStartY = options.FooterMargin + footerContentHeight;
                    RenderHeaderFooterElementsOnPage(page, options, trimmedFooter, footerStartY, pi, totalPages, sectionPageNum);
                }
            }
        }
        if ((!hasHeaderElements && docxDoc.HeaderText != null) || (!hasFooterElements && docxDoc.FooterText != null))
        {
            const float headerFooterFontSize = 9f;
            var headerColor = PdfColor.FromRgb(128, 128, 128);
            var totalPages = pdfDoc.Pages.Count;
            for (int pi = 0; pi < totalPages; pi++)
            {
                var page = pdfDoc.Pages[pi];
                var usableW = page.Width - options.MarginLeft - options.MarginRight;
                if (!hasHeaderElements && docxDoc.HeaderText != null)
                {
                    RenderHeaderFooterRuns(page, options, docxDoc.HeaderRuns, docxDoc.HeaderText,
                        pi, totalPages, headerFooterFontSize, headerColor, usableW,
                        page.Height - options.HeaderMargin);
                }
                if (!hasFooterElements && docxDoc.FooterText != null)
                {
                    RenderHeaderFooterRuns(page, options, docxDoc.FooterRuns, docxDoc.FooterText,
                        pi, totalPages, headerFooterFontSize, headerColor, usableW,
                        options.FooterMargin);
                }
            }
        }

        return pdfDoc;
    }

    /// <summary>
    /// Renders header/footer text with per-run bold formatting.
    /// Falls back to plain text if runs are not available.
    /// </summary>
    private static void RenderHeaderFooterRuns(PdfPage page, LayoutSettings options,
        List<DocxRun>? runs, string plainText,
        int pageIndex, int totalPages, float fontSize, PdfColor color, float usableW, float y)
    {
        if (runs != null && runs.Count > 0)
        {
            // Resolve placeholders in each run and compute total width
            var resolvedRuns = new List<(string Text, bool Bold, bool Italic, string? FontName)>();
            foreach (var run in runs)
            {
                var text = ResolvePagePlaceholders(run.Text, pageIndex + 1, totalPages);
                if (text == "\n") continue; // skip paragraph breaks for width calc
                resolvedRuns.Add((text, run.Bold, run.Italic, run.FontName));
            }

            float totalWidth = 0;
            foreach (var (text, _, _, _) in resolvedRuns)
                totalWidth += EstimateTextWidth(text, fontSize);

            var startX = options.MarginLeft + (usableW - totalWidth) / 2;
            var currentX = startX;
            foreach (var (text, bold, italic, runFontName) in resolvedRuns)
            {
                page.AddText(text, currentX, y, fontSize, color, bold: bold, italic: italic, preferredFontName: runFontName);
                currentX += EstimateTextWidth(text, fontSize);
            }
        }
        else
        {
            // Fallback: plain text without formatting
            var resolved = plainText
                .Replace("{PAGE}", (pageIndex + 1).ToString())
                .Replace("{NUMPAGES}", totalPages.ToString());
            var textWidth = EstimateTextWidth(resolved, fontSize);
            var x = options.MarginLeft + (usableW - textWidth) / 2;
            page.AddText(resolved, x, y, fontSize, color);
        }
    }
}

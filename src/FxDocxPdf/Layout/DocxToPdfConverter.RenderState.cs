// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    // ── Render state ────────────────────────────────────────────────────

    private sealed class RenderState
    {
        public PdfDocument Doc { get; }
        public LayoutSettings Options { get; }
        public PdfPage? CurrentPage { get; set; }
        public float CurrentY { get; set; }
        public bool IsTopOfPage { get; set; } = true;
        /// <summary>
        /// True once any content (paragraph/table line) has been rendered into the
        /// document.  Used to distinguish "very first paragraph of the document"
        /// (where Word/LibreOffice honor explicit pStyle SpacingBefore even at
        /// the top of page 1, e.g. Invoice ContactInfo header) from "first
        /// paragraph after a section/page break" (where applying every section
        /// heading's explicit SpacingBefore caused cascading layout shifts and
        /// extra page breaks in long multi-section documents like CCU_article).
        /// </summary>
        public bool HasRenderedAnyContent { get; set; }
        private float _lastParagraphStartY;
        /// <summary>
        /// Start position of the most recent paragraph.  Setting it also records
        /// <see cref="LastParagraphPage"/>, the page that paragraph started on, so
        /// floating boxes anchored to a paragraph that ends with a page break are
        /// still placed on the page containing the anchor.
        /// </summary>
        public float LastParagraphStartY
        {
            get => _lastParagraphStartY;
            set { _lastParagraphStartY = value; LastParagraphPage = CurrentPage; }
        }
        public PdfPage? LastParagraphPage { get; private set; }
        /// <summary>
        /// Vertical bands (PDF coordinates, top above bottom) that text may not enter
        /// on a page: wrapTopAndBottom boxes.  Text resumes below them.
        /// </summary>
        public List<(PdfPage Page, float TopY, float BottomY)>? WrapObstacles { get; set; }

        /// <summary>
        /// Moves <see cref="CurrentY"/> (the next baseline) below every obstacle band on
        /// the current page that a line with the given ascent and descent would intersect.
        /// </summary>
        public bool AvoidWrapObstacles(float ascent, float descent)
        {
            if (WrapObstacles == null || CurrentPage == null) return false;

            var originalPage = CurrentPage;
            var originalColumn = CurrentColumn;
            while (true)
            {
                var moved = false;
                foreach (var (page, topY, bottomY) in WrapObstacles)
                {
                    if (page != CurrentPage) continue;
                    if (CurrentY + ascent > bottomY && CurrentY - descent < topY)
                    {
                        CurrentY = bottomY - ascent;
                        IsTopOfPage = false;
                        moved = true;
                    }
                }

                if (!moved) break;
                if (CurrentY - descent >= Options.MarginBottom) continue;

                if (ColumnCount <= 1 || !AdvanceToNextColumn())
                    ForceNewPage();
                EnsurePage();
                AdvanceY(ascent);
            }

            return CurrentPage != originalPage || CurrentColumn != originalColumn;
        }
        /// <summary>
        /// Captures the paragraph's line-box TOP (before ascent advance) at the
        /// start of each paragraph.  Used as the anchor base for floating images
        /// whose positionV relativeFrom="paragraph" is measured from the line-box
        /// top, not the baseline.
        /// </summary>
        public float CurrentParagraphTopY { get; set; }
        public float LastLineHeight { get; set; }
        /// <summary>
        /// Effective font size of the previously rendered paragraph (its dominant /
        /// largest run size).  Used to gate the auto-line-height-grow compensation
        /// so it only fires on real font-size jumps (e.g., 36pt heading after 16pt
        /// body) and NOT when only the line-spacing multiplier changes.  Without
        /// this gate, a 14pt paragraph at line=276 (1.15x) followed by another
        /// 14pt paragraph at line=360 (1.5x) erroneously gains ~5-6pt of leading.
        /// </summary>
        public float LastFontSize { get; set; }
        public bool LastParagraphWasEmpty { get; set; }

        /// <summary>
        /// Accumulated vertical space from empty paragraphs that overflowed past
        /// the bottom margin.  Applied at the top of the next page so that spacing
        /// from empty paragraphs is preserved across page breaks.
        /// </summary>
        public float PendingVerticalSpace { get; set; }
        /// <summary>
        /// When true, the next encountered HasLastRenderedPageBreak hint is
        /// suppressed.  Set by the keepNext widow/orphan logic when it forces
        /// a page break to keep a heading with its following paragraph: Word's
        /// stale lastRenderedPageBreak hint on the body paragraph would
        /// otherwise cause a duplicate page break, leaving the heading alone
        /// on the prior page.
        /// </summary>
        public bool SuppressNextLastRenderedPageBreak { get; set; }
        /// <summary>
        /// The spacingAfter value applied by the most recently rendered paragraph.
        /// Used for paragraph spacing collapsing: the space between adjacent
        /// paragraphs is max(spacingAfter_prev, spacingBefore_current) rather
        /// than the sum (matching Word/LibreOffice behavior).
        /// </summary>
        public float LastSpacingAfter { get; set; }
        /// <summary>
        /// BehindDoc anchor images collected during paragraph rendering.
        /// These are rendered on every page after layout is complete (matching Word behavior).
        /// </summary>
        public List<DocxImage> BehindDocImages { get; } = new();
        public Dictionary<int, List<(DocxImage Image, float AnchorY)>> BehindDocImagesPerPage { get; } = new();

        // Per-section tracking: maps sectionIndex -> first page index (0-based)
        public List<int> SectionStartPages { get; } = new();
        public int CurrentSectionIndex { get; set; } = 0;

        // Footnote tracking
        public Dictionary<string, DocxFootnote>? Footnotes { get; set; }
        public List<string> CurrentPageFootnoteIds { get; } = new();
        public float FootnoteReservedHeight { get; set; }
        public float BaseMarginBottom { get; set; }

        // Multi-column state
        public int ColumnCount { get; set; } = 1;
        public int CurrentColumn { get; set; } = 0;
        public float ColumnWidth { get; set; }
        public float ColumnSpacing { get; set; }
        public float ColumnTopY { get; set; }
        public float SavedMarginLeft { get; set; }
        public float SavedMarginRight { get; set; }
        public float[]? ColumnWidths { get; set; }
        public float[]? ColumnGaps { get; set; }

        /// <summary>
        /// When grid snapping is active, the ascent offset applied at the top of a
        /// paragraph's first rendered line.  Stored so that the table renderer can
        /// compensate for the extra descent space included in the final AdvanceY of
        /// the preceding paragraph (Word's grid model places the next element at
        /// baseline + descent, not baseline + lineHeight).
        /// </summary>
        public float LastGridAscentExcess { get; set; }

        /// <summary>
        /// Ascent offset (cell-top to baseline) of the last grid-snapped paragraph's
        /// first line.  Used to compensate the next paragraph's first-line position
        /// when it has a different ascent (e.g., 18pt heading followed by 14pt text
        /// in the same grid cell size produces different baseline offsets).
        /// </summary>
        public float LastGridFirstLineAscent { get; set; }

        public float UsableWidth => Options.PageWidth - Options.MarginLeft - Options.MarginRight;

        public RenderState(PdfDocument doc, LayoutSettings options)
        {
            Doc = doc;
            Options = options;
        }

        public void EnterMultiColumnSection(int colCount, float colSpacing, float[]? colWidths = null, float[]? colGaps = null)
        {
            ColumnCount = colCount;
            CurrentColumn = 0;
            ColumnSpacing = colSpacing;
            SavedMarginLeft = Options.MarginLeft;
            SavedMarginRight = Options.MarginRight;
            ColumnWidths = colWidths;
            ColumnGaps = colGaps;

            if (colWidths != null && colWidths.Length > 0)
            {
                // Unequal column widths
                ColumnWidth = colWidths[0];
            }
            else
            {
                var totalUsable = Options.PageWidth - SavedMarginLeft - SavedMarginRight;
                ColumnWidth = (totalUsable - (colCount - 1) * colSpacing) / colCount;
            }
            ColumnTopY = CurrentY;
            // Set margins for first column
            Options.MarginRight = Options.PageWidth - SavedMarginLeft - ColumnWidth;
        }

        public void ExitMultiColumnSection()
        {
            Options.MarginLeft = SavedMarginLeft;
            Options.MarginRight = SavedMarginRight;
            ColumnCount = 1;
            CurrentColumn = 0;
        }

        public bool AdvanceToNextColumn()
        {
            if (CurrentColumn + 1 >= ColumnCount)
                return false;
            CurrentColumn++;

            if (ColumnWidths != null && CurrentColumn < ColumnWidths.Length)
            {
                // Unequal columns: calculate left margin from accumulated widths + gaps
                var left = SavedMarginLeft;
                for (int i = 0; i < CurrentColumn; i++)
                {
                    left += ColumnWidths[i];
                    if (ColumnGaps != null && i < ColumnGaps.Length)
                        left += ColumnGaps[i];
                }
                Options.MarginLeft = left;
                ColumnWidth = ColumnWidths[CurrentColumn];
                Options.MarginRight = Options.PageWidth - Options.MarginLeft - ColumnWidth;
            }
            else
            {
                Options.MarginLeft = SavedMarginLeft + CurrentColumn * (ColumnWidth + ColumnSpacing);
                Options.MarginRight = Options.PageWidth - Options.MarginLeft - ColumnWidth;
            }

            CurrentY = ColumnTopY;
            IsTopOfPage = true;
            LastLineHeight = 0;
            LastSpacingAfter = 0;
            LastGridAscentExcess = 0;
            return true;
        }

        public void EnsurePage()
        {
            if (CurrentPage == null || CurrentY < Options.MarginBottom)
            {
                // Try advancing to next column before creating a new page
                if (ColumnCount > 1 && CurrentPage != null && AdvanceToNextColumn())
                    return;

                // Render footnotes on the current page before moving to a new one
                if (CurrentPage != null)
                {
                    RenderPageFootnotes();
                    CurrentPageFootnoteIds.Clear();
                    FootnoteReservedHeight = 0;
                    Options.MarginBottom = BaseMarginBottom;
                }

                CurrentPage = Doc.AddPage(Options.PageWidth, Options.PageHeight);
                CurrentY = Options.PageHeight - Options.MarginTop;
                // Apply accumulated vertical space from empty paragraphs that
                // overflowed the previous page.
                if (PendingVerticalSpace > 0)
                {
                    CurrentY -= PendingVerticalSpace;
                    PendingVerticalSpace = 0;
                }
                IsTopOfPage = true;
                LastLineHeight = 0;
                LastSpacingAfter = 0;

                // Reset to first column on new page
                if (ColumnCount > 1)
                {
                    CurrentColumn = 0;
                    ColumnTopY = CurrentY;
                    Options.MarginLeft = SavedMarginLeft;
                    Options.MarginRight = Options.PageWidth - SavedMarginLeft - ColumnWidth;
                }
            }
        }

        public void AdvanceY(float amount)
        {
            CurrentY -= amount;
            IsTopOfPage = false;
            HasRenderedAnyContent = true;
        }

        public void ForceNewPage()
        {
            // Render footnotes before leaving the current page
            RenderPageFootnotes();

            // Restore margins if in multi-column mode
            if (ColumnCount > 1)
            {
                CurrentColumn = 0;
                Options.MarginLeft = SavedMarginLeft;
                Options.MarginRight = Options.PageWidth - SavedMarginLeft - ColumnWidth;
            }

            CurrentPage = Doc.AddPage(Options.PageWidth, Options.PageHeight);
            CurrentY = Options.PageHeight - Options.MarginTop;
            if (PendingVerticalSpace > 0)
            {
                CurrentY -= PendingVerticalSpace;
                PendingVerticalSpace = 0;
            }
            IsTopOfPage = true;
            LastLineHeight = 0;
            LastSpacingAfter = 0;
            LastGridAscentExcess = 0;

            // Reset footnote state for new page
            CurrentPageFootnoteIds.Clear();
            FootnoteReservedHeight = 0;
            Options.MarginBottom = BaseMarginBottom;

            if (ColumnCount > 1)
                ColumnTopY = CurrentY;
        }

        public void AddFootnoteReference(string fnId)
        {
            if (Footnotes == null || !Footnotes.TryGetValue(fnId, out var fn)) return;
            if (CurrentPageFootnoteIds.Contains(fnId)) return;
            CurrentPageFootnoteIds.Add(fnId);

            // Reserve space matching Word's footnote zone layout:
            //   pre-separator gap (≈ one body line) + separator + post-separator gap
            //   + each footnote (line height + spacing-after inherited from Normal)
            var lineH = fn.FontSize * 1.2f;
            if (FootnoteReservedHeight == 0)
                FootnoteReservedHeight = 17f; // 12pt gap above separator + 1pt separator + 4pt gap below
            FootnoteReservedHeight += lineH + 8f; // text line + Normal-style spacing-after
            Options.MarginBottom = BaseMarginBottom + FootnoteReservedHeight;
        }

        public void RenderPageFootnotes()
        {
            if (CurrentPage == null || Footnotes == null || CurrentPageFootnoteIds.Count == 0) return;

            var x = Options.MarginLeft;
            var separatorW = Math.Min(144f, UsableWidth * 0.33f);
            var footnoteTextHeight = CurrentPageFootnoteIds
                .Where(id => Footnotes.ContainsKey(id))
                .Sum(id => Footnotes[id].FontSize * 1.2f);
            var y = BaseMarginBottom + footnoteTextHeight + 5f;

            // Draw separator line
            CurrentPage.AddLine(x, y, x + separatorW, y, new PdfColor(0, 0, 0), 0.5f);
            y -= 2f;

            // Render each footnote
            foreach (var fnId in CurrentPageFootnoteIds)
            {
                if (!Footnotes.TryGetValue(fnId, out var fn)) continue;
                var lineH = fn.FontSize * 1.2f;
                y -= lineH;
                var curX = x;
                foreach (var run in fn.Runs)
                {
                    var runFs = run.FontSize > 0 ? run.FontSize : fn.FontSize;
                    var drawY = y + (run.VerticalPosition > 0 ? run.VerticalPosition : 0);
                    CurrentPage.AddText(run.Text, curX, drawY, runFs, preferredFontName: run.FontName);
                    curX += PdfWriter.TryMeasurePreferredFontWidth(
                        run.FontName, run.Text, runFs, run.Bold, run.Italic, run.CharSpacing, out var runWidth)
                        ? runWidth
                        : EstimateTextWidth(run.Text, runFs, run.CharSpacing);
                }
            }
        }
    }
}

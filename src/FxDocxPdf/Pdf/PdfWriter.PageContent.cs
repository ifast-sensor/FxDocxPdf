// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    private static string BuildContentStream(PdfPage page, FontResources resources)
    {
        var sb = new StringBuilder();

        // Draw filled rectangles first (background)
        for (var rectIndex = 0; rectIndex < page.RectBlocks.Count; rectIndex++)
        {
            var rect = page.RectBlocks[rectIndex];
            var rx = rect.X.ToString("F3", CultureInfo.InvariantCulture);
            var ry = rect.Y.ToString("F3", CultureInfo.InvariantCulture);
            var rw = rect.Width.ToString("F3", CultureInfo.InvariantCulture);
            var rh = rect.Height.ToString("F3", CultureInfo.InvariantCulture);
            var rr = rect.FillColor.R.ToString("F3", CultureInfo.InvariantCulture);
            var rg2 = rect.FillColor.G.ToString("F3", CultureInfo.InvariantCulture);
            var rb = rect.FillColor.B.ToString("F3", CultureInfo.InvariantCulture);
            if (rect.Alpha < 1f)
                sb.Append($"q\n/GS_R{rectIndex} gs\n");
            sb.Append($"{rr} {rg2} {rb} rg\n");
            sb.Append($"{rx} {ry} {rw} {rh} re\n");
            sb.Append("f\n");
            if (rect.Alpha < 1f)
                sb.Append("Q\n");
        }

        // Draw filled ellipses
        foreach (var ellipse in page.EllipseBlocks)
        {
            // Cubic Bezier approximation constant for a quarter circle.
            const double k = 0.5522847498307936;

            var ex = ellipse.X;
            var ey = ellipse.Y;
            var ew = ellipse.Width;
            var eh = ellipse.Height;
            var cx = ex + ew / 2f;
            var cy = ey + eh / 2f;
            var rx = ew / 2f;
            var ry = eh / 2f;

            var rr = ellipse.FillColor.R.ToString("F3", CultureInfo.InvariantCulture);
            var rg2 = ellipse.FillColor.G.ToString("F3", CultureInfo.InvariantCulture);
            var rb = ellipse.FillColor.B.ToString("F3", CultureInfo.InvariantCulture);
            sb.Append($"{rr} {rg2} {rb} rg\n");

            var p0x = (cx + rx).ToString("F3", CultureInfo.InvariantCulture);
            var p0y = cy.ToString("F3", CultureInfo.InvariantCulture);
            var c1x = (cx + rx).ToString("F3", CultureInfo.InvariantCulture);
            var c1y = (cy + ry * k).ToString("F3", CultureInfo.InvariantCulture);
            var c2x = (cx + rx * k).ToString("F3", CultureInfo.InvariantCulture);
            var c2y = (cy + ry).ToString("F3", CultureInfo.InvariantCulture);
            var p1x = cx.ToString("F3", CultureInfo.InvariantCulture);
            var p1y = (cy + ry).ToString("F3", CultureInfo.InvariantCulture);

            var c3x = (cx - rx * k).ToString("F3", CultureInfo.InvariantCulture);
            var c3y = (cy + ry).ToString("F3", CultureInfo.InvariantCulture);
            var c4x = (cx - rx).ToString("F3", CultureInfo.InvariantCulture);
            var c4y = (cy + ry * k).ToString("F3", CultureInfo.InvariantCulture);
            var p2x = (cx - rx).ToString("F3", CultureInfo.InvariantCulture);
            var p2y = cy.ToString("F3", CultureInfo.InvariantCulture);

            var c5x = (cx - rx).ToString("F3", CultureInfo.InvariantCulture);
            var c5y = (cy - ry * k).ToString("F3", CultureInfo.InvariantCulture);
            var c6x = (cx - rx * k).ToString("F3", CultureInfo.InvariantCulture);
            var c6y = (cy - ry).ToString("F3", CultureInfo.InvariantCulture);
            var p3x = cx.ToString("F3", CultureInfo.InvariantCulture);
            var p3y = (cy - ry).ToString("F3", CultureInfo.InvariantCulture);

            var c7x = (cx + rx * k).ToString("F3", CultureInfo.InvariantCulture);
            var c7y = (cy - ry).ToString("F3", CultureInfo.InvariantCulture);
            var c8x = (cx + rx).ToString("F3", CultureInfo.InvariantCulture);
            var c8y = (cy - ry * k).ToString("F3", CultureInfo.InvariantCulture);

            sb.Append($"{p0x} {p0y} m\n");
            sb.Append($"{c1x} {c1y} {c2x} {c2y} {p1x} {p1y} c\n");
            sb.Append($"{c3x} {c3y} {c4x} {c4y} {p2x} {p2y} c\n");
            sb.Append($"{c5x} {c5y} {c6x} {c6y} {p3x} {p3y} c\n");
            sb.Append($"{c7x} {c7y} {c8x} {c8y} {p0x} {p0y} c\n");
            sb.Append("f\n");
        }

        // Draw filled polygons
        for (var polygonIndex = 0; polygonIndex < page.PolygonBlocks.Count; polygonIndex++)
        {
            var polygon = page.PolygonBlocks[polygonIndex];
            var rr = polygon.FillColor.R.ToString("F3", CultureInfo.InvariantCulture);
            var rg2 = polygon.FillColor.G.ToString("F3", CultureInfo.InvariantCulture);
            var rb = polygon.FillColor.B.ToString("F3", CultureInfo.InvariantCulture);
            if (polygon.Alpha < 1f)
                sb.Append($"q\n/GS_P{polygonIndex} gs\n");
            sb.Append($"{rr} {rg2} {rb} rg\n");

            if (polygon.Subpaths is { Count: > 0 })
            {
                foreach (var subpath in polygon.Subpaths)
                {
                    if (subpath.Count < 3)
                        continue;

                    var first = subpath[0];
                    sb.Append($"{first.X.ToString("F3", CultureInfo.InvariantCulture)} {first.Y.ToString("F3", CultureInfo.InvariantCulture)} m\n");
                    for (var i = 1; i < subpath.Count; i++)
                    {
                        var p = subpath[i];
                        sb.Append($"{p.X.ToString("F3", CultureInfo.InvariantCulture)} {p.Y.ToString("F3", CultureInfo.InvariantCulture)} l\n");
                    }
                    sb.Append("h\n");
                }

                sb.Append(polygon.EvenOddFill ? "f*\n" : "f\n");
                if (polygon.Alpha < 1f)
                    sb.Append("Q\n");
                continue;
            }

            if (polygon.Points.Count < 3)
                continue;

            var firstPt = polygon.Points[0];
            sb.Append($"{firstPt.X.ToString("F3", CultureInfo.InvariantCulture)} {firstPt.Y.ToString("F3", CultureInfo.InvariantCulture)} m\n");
            for (var i = 1; i < polygon.Points.Count; i++)
            {
                var p = polygon.Points[i];
                sb.Append($"{p.X.ToString("F3", CultureInfo.InvariantCulture)} {p.Y.ToString("F3", CultureInfo.InvariantCulture)} l\n");
            }
            sb.Append("h\n");
            sb.Append("f\n");
            if (polygon.Alpha < 1f)
                sb.Append("Q\n");
        }

        // Draw line segments
        foreach (var line in page.LineBlocks)
        {
            var lr = line.Color.R.ToString("F3", CultureInfo.InvariantCulture);
            var lg = line.Color.G.ToString("F3", CultureInfo.InvariantCulture);
            var lb = line.Color.B.ToString("F3", CultureInfo.InvariantCulture);
            var lw = line.LineWidth.ToString("F3", CultureInfo.InvariantCulture);
            var lx1 = line.X1.ToString("F3", CultureInfo.InvariantCulture);
            var ly1 = line.Y1.ToString("F3", CultureInfo.InvariantCulture);
            var lx2 = line.X2.ToString("F3", CultureInfo.InvariantCulture);
            var ly2 = line.Y2.ToString("F3", CultureInfo.InvariantCulture);
            sb.Append($"{lr} {lg} {lb} RG\n");
            sb.Append($"{lw} w\n");
            if (line.DashPattern is { Length: > 0 })
            {
                sb.Append('[');
                for (var di = 0; di < line.DashPattern.Length; di++)
                {
                    if (di > 0) sb.Append(' ');
                    sb.Append(line.DashPattern[di].ToString("F1", CultureInfo.InvariantCulture));
                }
                sb.Append("] 0 d\n");
            }
            else
            {
                sb.Append("[] 0 d\n");
            }
            sb.Append($"{lx1} {ly1} m\n");
            sb.Append($"{lx2} {ly2} l\n");
            sb.Append("S\n");
        }

        // Place background images under text.
        for (var idx = 0; idx < page.ImageBlocks.Count; idx++)
        {
            var img = page.ImageBlocks[idx];

            AppendImageBlock(sb, img, idx);
        }

        // Render text blocks on top
        AppendTextBlocks(sb, page.TextBlocks, resources);

        // Draw form-control overlays after text so source text remains a single,
        // extractable block while viewer rendering uses stable vector geometry.
        foreach (var rect in page.OverlayRects)
        {
            sb.Append($"{rect.FillColor.R.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{rect.FillColor.G.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{rect.FillColor.B.ToString("F3", CultureInfo.InvariantCulture)} rg\n");
            sb.Append($"{rect.X.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{rect.Y.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{rect.Width.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{rect.Height.ToString("F3", CultureInfo.InvariantCulture)} re f\n");
        }
        foreach (var line in page.OverlayLines)
        {
            sb.Append($"{line.Color.R.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{line.Color.G.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{line.Color.B.ToString("F3", CultureInfo.InvariantCulture)} RG\n");
            sb.Append($"{line.LineWidth.ToString("F3", CultureInfo.InvariantCulture)} w\n");
            sb.Append($"{line.X1.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{line.Y1.ToString("F3", CultureInfo.InvariantCulture)} m\n");
            sb.Append($"{line.X2.ToString("F3", CultureInfo.InvariantCulture)} " +
                      $"{line.Y2.ToString("F3", CultureInfo.InvariantCulture)} l S\n");
        }

        return sb.ToString();
    }

    private static void AppendTextBlocks(StringBuilder sb, IEnumerable<PdfTextBlock> blocks, FontResources resources)
    {
        var (embeddedFonts, cpToFontSlot, fontNameToSlot) = resources;
        bool hasUnicodeFont = embeddedFonts.Count > 0;
        foreach (var block in blocks)
        {
            var fontSize = block.FontSize.ToString(CultureInfo.InvariantCulture);
            var x = block.X.ToString(CultureInfo.InvariantCulture);
            var y = block.Y.ToString(CultureInfo.InvariantCulture);

            // Set text color
            var colorCmd = block.Color.IsBlack
                ? "0 0 0 rg\n"
                : $"{block.Color.R.ToString("F3", CultureInfo.InvariantCulture)} " +
                  $"{block.Color.G.ToString("F3", CultureInfo.InvariantCulture)} " +
                  $"{block.Color.B.ToString("F3", CultureInfo.InvariantCulture)} rg\n";

            // If a clip rectangle is specified, save graphics state and set clipping path
            var hasClip = block.ClipRect.HasValue;
            if (hasClip)
            {
                var cr = block.ClipRect!.Value;
                var cx = cr.X.ToString("F3", CultureInfo.InvariantCulture);
                var cy = cr.Y.ToString("F3", CultureInfo.InvariantCulture);
                var cw = cr.Width.ToString("F3", CultureInfo.InvariantCulture);
                var ch = cr.Height.ToString("F3", CultureInfo.InvariantCulture);
                sb.Append("q\n");
                sb.Append($"{cx} {cy} {cw} {ch} re W n\n");
            }

            // When the block specifies a preferred font that is available as an
            // embedded font, route even pure-WinAnsi text through the Unicode path
            // so it renders with the correct typeface (e.g. Times New Roman, not Helvetica).
            var blockHasEmbeddedPref = hasUnicodeFont
                && fontNameToSlot != null
                && !string.IsNullOrWhiteSpace(block.PreferredFontName)
                && fontNameToSlot.ContainsKey(block.PreferredFontName!);

            // Check if a dedicated bold font variant is available for this block.
            // When available, use the bold font file instead of stroke-based simulation.
            var boldFontKey = block.Bold && !string.IsNullOrWhiteSpace(block.PreferredFontName)
                ? block.PreferredFontName + " Bold" : null;
            var hasBoldFontVariant = boldFontKey != null && fontNameToSlot != null
                && fontNameToSlot.ContainsKey(boldFontKey);
            if (hasBoldFontVariant && !blockHasEmbeddedPref)
                blockHasEmbeddedPref = true; // Route through embedded path for bold font

            // Check if a dedicated italic font variant is available for this block.
            var italicFontKey = block.Italic && !string.IsNullOrWhiteSpace(block.PreferredFontName)
                ? block.PreferredFontName + " Italic" : null;
            var hasItalicFontVariant = italicFontKey != null && fontNameToSlot != null
                && fontNameToSlot.ContainsKey(italicFontKey);
            if (hasItalicFontVariant && !blockHasEmbeddedPref)
                blockHasEmbeddedPref = true; // Route through embedded path for italic font

            // Check if a dedicated bold italic font variant is available for this block.
            var boldItalicFontKey = block.Bold && block.Italic && !string.IsNullOrWhiteSpace(block.PreferredFontName)
                ? block.PreferredFontName + " Bold Italic" : null;
            var hasBoldItalicFontVariant = boldItalicFontKey != null && fontNameToSlot != null
                && fontNameToSlot.ContainsKey(boldItalicFontKey);
            if (hasBoldItalicFontVariant && !blockHasEmbeddedPref)
                blockHasEmbeddedPref = true; // Route through embedded path for bold italic font

            if (!hasUnicodeFont || (!block.Text.Any(c => !IsWinAnsiHandled(c)) && !blockHasEmbeddedPref))
            {
                // Pure Latin-1 text (or preferred font not found) — use F1/F1B/F1I/F1BI
                var fontName = (block.Bold, block.Italic) switch
                {
                    (true, true) => "F1BI",
                    (true, false) => "F1B",
                    (false, true) => "F1I",
                    _ => "F1"
                };
                var escapedText = EscapePdfString(block.Text);
                sb.Append("BT\n");
                sb.Append(colorCmd);
                sb.Append($"/{fontName} {fontSize} Tf\n");

                // For justified text, the caller's wordSpacing was derived from a
                // wrap-time width estimate. Recompute it using the actual measured
                // natural width so the rendered line fills (not exceeds) MaxWidth.
                double effectiveWsWa = block.WordSpacing;
                double naturalWidthWa = -1.0;
                if (block.MaxWidth.HasValue)
                    naturalWidthWa = MeasureTextWidth(block.Text, block.FontSize, block.CharSpacing, bold: block.Bold);
                if (block.WordSpacing > 0 && block.MaxWidth.HasValue
                    && naturalWidthWa > 0 && naturalWidthWa < block.MaxWidth.Value)
                {
                    int spaceCountWa = 0;
                    foreach (var ch in block.Text) if (ch == ' ') spaceCountWa++;
                    if (spaceCountWa > 0)
                    {
                        var newWs = (block.MaxWidth.Value - naturalWidthWa) / spaceCountWa;
                        if (newWs < 0) newWs = 0;
                        effectiveWsWa = newWs;
                    }
                }
                else if (block.WordSpacing > 0 && block.MaxWidth.HasValue
                    && naturalWidthWa >= block.MaxWidth.Value)
                {
                    // Natural already meets or exceeds MaxWidth: Tz-compression
                    // alone fills the slot, so any caller-provided word spacing
                    // would push the rendered line PAST MaxWidth. Zero it out.
                    effectiveWsWa = 0;
                }
                // Apply word spacing (Tw) for justified text
                if (effectiveWsWa != 0)
                    sb.Append($"{effectiveWsWa.ToString("F2", CultureInfo.InvariantCulture)} Tw\n");
                // Always set character spacing to prevent Tc from previous
                // text blocks leaking through the graphics state.
                sb.Append($"{block.CharSpacing.ToString("F2", CultureInfo.InvariantCulture)} Tc\n");
                // Apply horizontal scaling if text overflows MaxWidth;
                // always reset Tz to prevent scaling from previous blocks leaking.
                if (block.MaxWidth.HasValue)
                {
                    if (naturalWidthWa > block.MaxWidth.Value && naturalWidthWa > 0)
                    {
                        var tzPercent = (block.MaxWidth.Value / naturalWidthWa) * 100.0;
                        sb.Append($"{tzPercent.ToString("F1", CultureInfo.InvariantCulture)} Tz\n");
                    }
                    else
                    {
                        sb.Append("100.0 Tz\n");
                    }
                }
                else
                {
                    sb.Append("100.0 Tz\n");
                }
                sb.Append($"{x} {y} Td\n");
                sb.Append($"({escapedText}) Tj\n");

                sb.Append("ET\n");
            }
            else
            {
                // Block contains non-WinAnsi characters.  Render the ENTIRE
                // block using Unicode fonts so all characters share the same
                // bounding-box Y in text extractors.
                //
                // Characters may span multiple embedded fonts (e.g. CJK in F2,
                // Korean in F3, emoji in F4).  Split into runs by font slot and
                // emit each run with the appropriate Fn, using Td to advance.
                sb.Append("BT\n");
                sb.Append(colorCmd);
                // Simulate bold for Unicode/CJK text using fill+stroke rendering.
                // PDF text rendering mode 2 = fill and stroke; a thin stroke width
                // makes the glyphs appear bolder, matching how PDF viewers handle
                // bold CJK text when no dedicated bold font file is embedded.
                // Skip stroke simulation when a dedicated bold font variant is available.
                if (block.Bold && !hasBoldFontVariant && !hasBoldItalicFontVariant)
                {
                    var strokeW = (block.FontSize * 0.03f).ToString("F2", CultureInfo.InvariantCulture);
                    sb.Append($"{strokeW} w\n");       // stroke width
                    sb.Append(colorCmd.TrimEnd('\n').Replace(" rg", " RG"));
                    sb.Append("\n");
                    sb.Append("2 Tr\n");               // rendering mode: fill + stroke
                }

                // Determine the block's preferred font slot for font-aware
                // width computation and Tz scaling.
                var blockPrefSlot = -1;
                if (fontNameToSlot != null && !string.IsNullOrWhiteSpace(block.PreferredFontName))
                {
                    if (hasBoldItalicFontVariant)
                        fontNameToSlot.TryGetValue(boldItalicFontKey!, out blockPrefSlot);
                    if (blockPrefSlot < 0 && hasBoldFontVariant)
                        fontNameToSlot.TryGetValue(boldFontKey!, out blockPrefSlot);
                    if (blockPrefSlot < 0 && hasItalicFontVariant)
                        fontNameToSlot.TryGetValue(italicFontKey!, out blockPrefSlot);
                    if (blockPrefSlot < 0)
                        fontNameToSlot.TryGetValue(block.PreferredFontName!, out blockPrefSlot);
                }

                // For CID/Identity-H fonts, Tw (word spacing) does NOT work —
                // the PDF spec applies Tw only to single-byte 0x20.
                // Instead: use Tz to correct glyph width (actual vs layout estimate),
                // and TJ displacement values to add word spacing at space boundaries.
                // TJ displacements are scaled by Tz/100, so we compensate for that.

                // Measure natural rendering width once, using the actual embedded font
                // when available. This drives Tz (compression to MaxWidth) and is also
                // used to recompute wordSpacing for justified lines (caller's ws was
                // derived from a width estimate that may differ from the real glyph
                // metrics, especially for serif runs in a Calibri-default doc).
                EmbeddedFontInfo? blockFont = null;
                if (hasBoldFontVariant && fontNameToSlot!.TryGetValue(boldFontKey!, out var boldSlotIdx))
                    blockFont = embeddedFonts![boldSlotIdx];
                else if (blockHasEmbeddedPref && fontNameToSlot!.TryGetValue(block.PreferredFontName!, out var prefSlotIdx))
                    blockFont = embeddedFonts![prefSlotIdx];

                double naturalWidth = blockFont != null
                    ? MeasureEmbeddedFontWidth(block.Text, block.FontSize, block.CharSpacing, blockFont)
                    : -1.0;
                if (naturalWidth < 0)
                    naturalWidth = MeasureTextWidth(block.Text, block.FontSize, block.CharSpacing, bold: block.Bold);

                // Effective word spacing: when both wordSpacing>0 and MaxWidth are set,
                // the caller's intent is "fill MaxWidth using word spacing". Recompute
                // ws from the actual natural width so the rendered line fills (not
                // exceeds) MaxWidth even when the caller's wrap estimate was inaccurate.
                double effectiveWordSpacing = block.WordSpacing;
                if (block.WordSpacing > 0 && block.MaxWidth.HasValue
                    && naturalWidth > 0 && naturalWidth < block.MaxWidth.Value)
                {
                    int spaceCount = 0;
                    foreach (var ch in block.Text) if (ch == ' ') spaceCount++;
                    if (spaceCount > 0)
                    {
                        var newWs = (block.MaxWidth.Value - naturalWidth) / spaceCount;
                        if (newWs < 0) newWs = 0;
                        effectiveWordSpacing = newWs;
                    }
                }
                else if (block.WordSpacing > 0 && block.MaxWidth.HasValue
                    && naturalWidth > 0 && naturalWidth >= block.MaxWidth.Value)
                {
                    // Natural already meets/exceeds MaxWidth — Tz-compression alone
                    // fills the slot. Caller-provided word spacing must be zeroed
                    // out, otherwise it stacks on top of compressed glyphs and the
                    // rendered line ends up wider than MaxWidth.
                    effectiveWordSpacing = 0;
                }

                var cidTzPercent = 100.0;
                if (block.MaxWidth.HasValue && naturalWidth > 0)
                {
                    cidTzPercent = (double)block.MaxWidth.Value / naturalWidth * 100.0;
                    // Clamp: only compress, never expand beyond 100%
                    if (cidTzPercent > 100.0) cidTzPercent = 100.0;
                }

                var wordSpacingTJ = 0;
                if (effectiveWordSpacing > 0)
                {
                    // TJ displacement = -(ws / fontSize / (Tz/100)) * 1000
                    // because PDF applies × Tz/100 to TJ values in text space
                    var tzFactor = cidTzPercent / 100.0;
                    wordSpacingTJ = -(int)Math.Round(effectiveWordSpacing / block.FontSize / tzFactor * 1000.0);
                }
                // Don't emit Tw for CID path (handled by TJ). Tc is still needed.
                sb.Append($"{block.CharSpacing.ToString("F2", CultureInfo.InvariantCulture)} Tc\n");
                // Tz: compress-only when natural exceeds MaxWidth.
                if (block.MaxWidth.HasValue && naturalWidth > block.MaxWidth.Value && naturalWidth > 0)
                {
                    var tzPercent = (block.MaxWidth.Value / naturalWidth) * 100.0;
                    sb.Append($"{tzPercent.ToString("F1", CultureInfo.InvariantCulture)} Tz\n");
                }
                else
                {
                    sb.Append("100.0 Tz\n");
                }
                sb.Append($"{x} {y} Td\n");

                // Split text into runs by font slot.  Default all chars to slot 0 (F2).
                var codePoints = ShapeArabicCodePoints(EnumerateCodePoints(block.Text).ToList());
                // Per-block font preference: blockPrefSlot was already determined
                // above for Tz computation. Re-use it for run assignment.
                var runs = new List<(int fontSlot, List<int> cps)>();
                foreach (var cp in codePoints)
                {
                    var slot = cpToFontSlot != null && cpToFontSlot.TryGetValue(cp, out var s) ? s : 0;
                    if (blockPrefSlot >= 0 && embeddedFonts != null && blockPrefSlot < embeddedFonts.Count
                        && embeddedFonts[blockPrefSlot].CpToCid.ContainsKey(cp))
                        slot = blockPrefSlot;
                    // Prefer staying in the previous font slot when possible to avoid
                    // font-switch Y-offset artefacts in text extractors (different fonts
                    // report different ascent values, causing bbox Y splits).
                    if (runs.Count > 0 && runs[^1].fontSlot != slot
                        && embeddedFonts != null && runs[^1].fontSlot < embeddedFonts.Count
                        && embeddedFonts[runs[^1].fontSlot].CpToCid.ContainsKey(cp))
                        slot = runs[^1].fontSlot;
                    if (runs.Count > 0 && runs[^1].fontSlot == slot)
                        runs[^1].cps.Add(cp);
                    else
                        runs.Add((slot, new List<int> { cp }));
                }

                foreach (var run in runs)
                {
                    var fontName = $"F{run.fontSlot + 2}";
                    sb.Append($"/{fontName} {fontSize} Tf\n");

                    // Detect whether this run contains a CJK punctuation-compression
                    // pair (right-empty followed by left-empty). When present, we use
                    // TJ form to inject positive kerning that halves the preceding
                    // punctuation's advance — matching Word's compressPunctuation rule.
                    bool hasPunctCompress = false;
                    for (int i = 0; i + 1 < run.cps.Count; i++)
                    {
                        if (CjkPunctCompressKerning(run.cps[i], run.cps[i + 1]) != 0)
                        {
                            hasPunctCompress = true;
                            break;
                        }
                    }

                    // Use TJ (array form) to insert word spacing at space boundaries.
                    // Tw doesn't work for CID/Identity-H fonts, so we use TJ
                    // displacement values to add spacing after each space character.
                    if (wordSpacingTJ != 0 || hasPunctCompress)
                    {
                        sb.Append('[');
                        sb.Append('<');
                        for (int i = 0; i < run.cps.Count; i++)
                        {
                            var cp = run.cps[i];
                            var cid = cp;
                            if (embeddedFonts != null && run.fontSlot < embeddedFonts.Count)
                            {
                                var ef = embeddedFonts[run.fontSlot];
                                if (ef.CpToCid.TryGetValue(cp, out var mapped))
                                    cid = mapped;
                            }
                            sb.Append(cid.ToString("X4"));
                            // Insert TJ displacement after space characters
                            if (cp == ' ' && wordSpacingTJ != 0)
                            {
                                sb.Append('>');
                                sb.Append(wordSpacingTJ.ToString(CultureInfo.InvariantCulture));
                                sb.Append('<');
                            }
                            else if (i + 1 < run.cps.Count)
                            {
                                var kern = CjkPunctCompressKerning(cp, run.cps[i + 1]);
                                if (kern != 0)
                                {
                                    sb.Append('>');
                                    sb.Append(kern.ToString(CultureInfo.InvariantCulture));
                                    sb.Append('<');
                                }
                            }
                        }
                        sb.Append(">] TJ\n");
                    }
                    else
                    {
                        // No word spacing — use simple Tj
                        sb.Append('<');
                        foreach (var cp in run.cps)
                        {
                            var cid = cp;
                            if (embeddedFonts != null && run.fontSlot < embeddedFonts.Count)
                            {
                                var ef = embeddedFonts[run.fontSlot];
                                if (ef.CpToCid.TryGetValue(cp, out var mapped))
                                    cid = mapped;
                            }
                            sb.Append(cid.ToString("X4"));
                        }
                        sb.Append("> Tj\n");
                    }
                }

                if (block.Bold)
                    sb.Append("0 Tr\n"); // reset rendering mode
                sb.Append("ET\n");
            }

            // Restore graphics state after clipping
            if (hasClip)
                sb.Append("Q\n");

            // Render underline as a line below the text
            if (block.Underline)
            {
                var textWidth = block.UnderlineWidth ?? MeasureTextWidth(block.Text, block.FontSize, block.CharSpacing, bold: block.Bold);
                if (!block.UnderlineWidth.HasValue && block.MaxWidth.HasValue && textWidth > block.MaxWidth.Value)
                    textWidth = block.MaxWidth.Value;
                var ulY = block.Y - block.FontSize * 0.15f; // position below baseline
                var ulThickness = Math.Max(0.5f, block.FontSize * 0.05f);
                var x1 = block.X.ToString("F3", CultureInfo.InvariantCulture);
                var y1 = ulY.ToString("F3", CultureInfo.InvariantCulture);
                var x2 = (block.X + textWidth).ToString("F3", CultureInfo.InvariantCulture);
                var lw = ulThickness.ToString("F3", CultureInfo.InvariantCulture);
                sb.Append($"{block.Color.R.ToString("F3", CultureInfo.InvariantCulture)} " +
                          $"{block.Color.G.ToString("F3", CultureInfo.InvariantCulture)} " +
                          $"{block.Color.B.ToString("F3", CultureInfo.InvariantCulture)} RG\n");
                sb.Append($"{lw} w\n");
                sb.Append($"{x1} {y1} m {x2} {y1} l S\n");
            }

            if (block.Strikethrough)
            {
                var textWidth = MeasureTextWidth(block.Text, block.FontSize, block.CharSpacing, bold: block.Bold);
                if (block.MaxWidth.HasValue && textWidth > block.MaxWidth.Value)
                    textWidth = block.MaxWidth.Value;
                var strikeY = block.Y + block.FontSize * 0.32f;
                var strikeThickness = Math.Max(0.5f, block.FontSize * 0.05f);
                var x1 = block.X.ToString("F3", CultureInfo.InvariantCulture);
                var y1 = strikeY.ToString("F3", CultureInfo.InvariantCulture);
                var x2 = (block.X + textWidth).ToString("F3", CultureInfo.InvariantCulture);
                var lw = strikeThickness.ToString("F3", CultureInfo.InvariantCulture);
                sb.Append($"{block.Color.R.ToString("F3", CultureInfo.InvariantCulture)} " +
                          $"{block.Color.G.ToString("F3", CultureInfo.InvariantCulture)} " +
                          $"{block.Color.B.ToString("F3", CultureInfo.InvariantCulture)} RG\n");
                sb.Append($"{lw} w\n");
                sb.Append($"{x1} {y1} m {x2} {y1} l S\n");
            }
        }
    }

    private static void AppendImageBlock(StringBuilder sb, PdfImageBlock img, int index)
    {
        double x = img.X, y = img.Y, width = img.RenderWidth, height = img.RenderHeight;
        sb.Append("q\n");
        if (img.Image.Alpha < 1f)
            sb.Append($"/GS_A{index} gs\n");

        var crop = img.Image.Crop;
        if (crop != default)
        {
            // Clip to the layout frame. PDF measures Y from the bottom of the page.
            sb.Append(CultureInfo.InvariantCulture, $"{x:F3} {y:F3} {width:F3} {height:F3} re W n\n");
            width /= crop.Width;
            height /= crop.Height;
            x -= width * crop.Left;
            y -= height * crop.Bottom;
        }
        sb.Append(CultureInfo.InvariantCulture, $"{width:F3} 0 0 {height:F3} {x:F3} {y:F3} cm\n");
        sb.Append($"/Im{index} Do\nQ\n");
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

/// <summary>
/// Low-level PDF writer. Produces valid PDF 1.4 output with Helvetica font.
/// Uses image XObjects for pixels and form XObjects for vector drawings.
/// </summary>
internal sealed partial class PdfWriter
{
    private readonly Stream _stream;
    private readonly ConversionOptions _options;
    // Count bytes as we write. The cross-reference table must also work on non-seekable streams.
    private readonly List<long> _objectOffsets = [];
    private int _objectCount;
    private long _position;

    internal PdfWriter(Stream stream, ConversionOptions? options = null)
    {
        _stream = stream;
        _options = options ?? new ConversionOptions();
        _position = stream.CanSeek ? stream.Position : 0;
    }

    /// <summary>
    /// Holds per-font embedding data for a single Unicode font slot (F2, F3, ...).
    /// </summary>
    private sealed class EmbeddedFontInfo
    {
        public string FontName = "";
        public byte[] CompressedFontData = [];
        public byte[] CidToGidMapData = [];
        public string WArrayString = "";
        public string ToUnicodeCMap = "";
        public int FontUncompressedLength;
        public int Ascent = 718, Descent = -207, CapHeight = 718;
        public int[] Bbox = [-166, -225, 1000, 931];
        /// <summary>Maps Unicode code point → CID. BMP chars use identity; non-BMP use PUA slots.</summary>
        public Dictionary<int, int> CpToCid = new();
        /// <summary>Glyph advance widths from the 'hmtx' table (glyph index → advance width in font units).</summary>
        public ushort[] GlyphAdvances = [];
        /// <summary>Units per em from the 'head' table.</summary>
        public int Upm = 1000;
        /// <summary>Maps Unicode code point → glyph ID for width measurement.</summary>
        public Dictionary<int, ushort> Cmap = new();
        // PDF object numbers (assigned during Write)
        public int ToUnicodeObj, DescriptorObj, CidFontObj, Type0Obj, FontFileObj, CidToGidObj;
    }

    private sealed class FontMeasureInfo
    {
        public Dictionary<int, ushort> Cmap = new();
        public ushort[] GlyphAdvances = [];
        public int Upm = 1000;
    }

    private static readonly object MeasureFontCacheLock = new();
    private static readonly Dictionary<string, FontMeasureInfo?> MeasureFontCache = new(StringComparer.OrdinalIgnoreCase);

    // Page text and labels inside a form share the same font slots and resources.
    private sealed record FontResources(List<EmbeddedFontInfo> Fonts,
        Dictionary<int, int> Slots, Dictionary<string, int> Names);

    private void WriteFontResources(List<EmbeddedFontInfo> embeddedFonts)
    {
        // Font dictionary: F1, F1B, F1I, F1BI + Fn for each embedded font
        WriteRaw("/Font << /F1 3 0 R /F1B 4 0 R /F1I 5 0 R /F1BI 6 0 R");
        for (var fi = 0; fi < embeddedFonts.Count; fi++)
            WriteRaw($" /F{fi + 2} {embeddedFonts[fi].Type0Obj} 0 R");
        WriteRaw(" >>\n");
    }

    private static IEnumerable<PdfTextBlock> TextForFonts(PdfPage page)
    {
        foreach (var block in page.TextBlocks) yield return block;
        foreach (var image in page.ImageBlocks)
            if (image.Image.Drawing is { } drawing)
                foreach (var command in drawing.Commands)
                    if (command is MetaText label) yield return label.Block;
    }

    internal void Write(PdfDocument document)
    {
        // PDF Header
        WriteRaw("%PDF-1.4\n");
        // Binary comment to signal binary content (recommended by spec)
        WriteRaw("%\xe2\xe3\xcf\xd3\n");

        var pages = document.Pages;
        var pageCount = pages.Count;
        RecordMissingFonts(pages);

        // Collect all Unicode code points (handling surrogate pairs) from text
        // blocks that contain any non-WinAnsi character.  When a block has ANY
        // non-WinAnsi char the ENTIRE block is rendered in a Unicode font so all
        // spans share the same bbox Y in text extractors.
        var unicodeCodePoints = new SortedSet<int>();
        var preferredFontsByCodePoint = new Dictionary<int, string>(unicodeCodePoints.Count);
        // Track ALL codepoints per preferred font name (not just first-wins) so that
        // each embedded font slot includes every glyph any block might need.
        var cpsByPreferredFont = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);
        // Track preferred font names that also need a bold variant embedded.
        var boldPreferredFontNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Track preferred font names that also need an italic variant embedded.
        var italicPreferredFontNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Track preferred font names that need a bold italic variant embedded.
        var boldItalicPreferredFontNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var page in pages)
            foreach (var block in TextForFonts(page))
            {
                bool blockNeedsUnicode = false;
                foreach (var ch in block.Text)
                    if (!IsWinAnsiHandled(ch)) { blockNeedsUnicode = true; break; }
                // Also force embedding when a preferred font is explicitly requested,
                // even for blocks containing only WinAnsi (Latin) characters, so
                // system fonts like "Franklin Gothic Medium" are used instead of Helvetica.
                // Exclude common Latin fonts (Calibri, Arial, etc.) that are adequately
                // substituted by the built-in Helvetica — keeping those in the WinAnsi
                // (direct ASCII) encoding path so text content remains inspectable.
                if (!blockNeedsUnicode && ShouldEmbedPreferredFont(block)
                    && FindSystemFontByPreferredName(block.PreferredFontName!) != null)
                    blockNeedsUnicode = true;
                if (blockNeedsUnicode)
                {
                    var shaped = ShapeArabicCodePoints(EnumerateCodePoints(block.Text).ToList());
                    foreach (var cp in shaped)
                    {
                        unicodeCodePoints.Add(cp);
                        if (!string.IsNullOrWhiteSpace(block.PreferredFontName))
                        {
                            if (!preferredFontsByCodePoint.ContainsKey(cp))
                                preferredFontsByCodePoint[cp] = block.PreferredFontName!;
                            if (!cpsByPreferredFont.TryGetValue(block.PreferredFontName!, out var set))
                                cpsByPreferredFont[block.PreferredFontName!] = set = new HashSet<int>();
                            set.Add(cp);
                            if (block.Bold)
                                boldPreferredFontNames.Add(block.PreferredFontName!);
                            if (block.Italic)
                                italicPreferredFontNames.Add(block.PreferredFontName!);
                            if (block.Bold && block.Italic)
                                boldItalicPreferredFontNames.Add(block.PreferredFontName!);
                        }
                    }
                }
            }

        // Also collect WinAnsi code points from blocks that specify a preferred
        // font name.  Without this, pure-Latin blocks (e.g. "1.", "— 2 —")
        // would fall back to the built-in Helvetica instead of the document's
        // intended font (e.g. Times New Roman).
        foreach (var page in pages)
            foreach (var block in TextForFonts(page))
            {
                if (string.IsNullOrWhiteSpace(block.PreferredFontName)) continue;
                if (!ShouldEmbedPreferredFont(block)
                    && !cpsByPreferredFont.ContainsKey(block.PreferredFontName!)) continue;
                bool allWinAnsi = true;
                foreach (var ch in block.Text)
                    if (!IsWinAnsiHandled(ch)) { allWinAnsi = false; break; }
                if (!allWinAnsi) continue; // already handled above
                var cps = EnumerateCodePoints(block.Text).ToList();
                foreach (var cp in cps)
                {
                    unicodeCodePoints.Add(cp);
                    if (!preferredFontsByCodePoint.ContainsKey(cp))
                        preferredFontsByCodePoint[cp] = block.PreferredFontName!;
                    if (!cpsByPreferredFont.TryGetValue(block.PreferredFontName!, out var set))
                        cpsByPreferredFont[block.PreferredFontName!] = set = new HashSet<int>();
                    set.Add(cp);
                    if (block.Bold)
                        boldPreferredFontNames.Add(block.PreferredFontName!);
                    if (block.Italic)
                        italicPreferredFontNames.Add(block.PreferredFontName!);
                    if (block.Bold && block.Italic)
                        boldItalicPreferredFontNames.Add(block.PreferredFontName!);
                }
            }

        var needsUnicodeFont = unicodeCodePoints.Count > 0;

        // ── Multi-font discovery ───────────────────────────────────────────
        // Find system fonts and assign each Unicode code point to a font that
        // can render it.  Each font becomes a separate PDF Type0 font (F2, F3, …).
        var embeddedFonts = new List<EmbeddedFontInfo>();  // index = fontSlot (0→F2, 1→F3, …)
        var cpToFontSlot = new Dictionary<int, int>();     // code point → fontSlot index
        var fontNameToSlot = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase); // preferred font name → embedded slot

        if (needsUnicodeFont)
        {
            var loadedFonts = new List<(byte[] ttf, Dictionary<int, ushort> cmap, ushort[] advances, int upm,
                                        int asc, int desc, int capH, int[] bbox, string name)>();

            // 1) Load registered fonts first (for WASM / environments without system fonts)
            foreach (var (regName, regData) in _options.Fonts)
            {
                try
                {
                    var ttf = LoadTtfFontFromBytes(regData);
                    var cmap = ParseCmapTable(ttf);
                    if (cmap.Count == 0) continue;
                    var (advances, upm) = ParseHmtxWidths(ttf);
                    var (asc, desc, capH, bbox) = ParseFontMetrics(ttf);
                    loadedFonts.Add((ttf, cmap, advances, upm, asc, desc, capH, bbox, regName));
                }
                catch { /* skip fonts that fail to parse */ }
            }

            // 2) Then load system fonts
            var candidatePaths = FindSystemFontCandidates();

            // Reorder candidates to prioritize the document's preferred CJK font
            if (!string.IsNullOrWhiteSpace(document.PreferredCjkFontName))
                PrioritizePreferredCjkFont(candidatePaths, document.PreferredCjkFontName);

            // Helper to load one font file and add to loadedFonts using the parsed TTF name.
            void LoadSingleFont(byte[] ttf, string fallbackName)
            {
                var cmap = ParseCmapTable(ttf);
                if (cmap.Count == 0) return;
                var (advances, upm) = ParseHmtxWidths(ttf);
                var (asc, desc, capH, bbox) = ParseFontMetrics(ttf);
                var (parsedFamily, parsedFullName) = ReadFontNames(ttf);
                var name = !string.IsNullOrEmpty(parsedFullName) ? parsedFullName
                         : !string.IsNullOrEmpty(parsedFamily)   ? parsedFamily
                         : fallbackName;
                loadedFonts.Add((ttf, cmap, advances, upm, asc, desc, capH, bbox, name));
            }

            void LoadFontFile(string path)
            {
                try
                {
                    var raw = File.ReadAllBytes(path);
                    // For TTC collections, load ALL faces (e.g. Cambria Math is face 1 of cambria.ttc)
                    if (raw.Length > 12 && raw[0] == 't' && raw[1] == 't' && raw[2] == 'c' && raw[3] == 'f')
                    {
                        var numFonts = (int)ReadU32(raw, 8);
                        for (int fi = 0; fi < numFonts; fi++)
                        {
                            try
                            {
                                var offset = (int)ReadU32(raw, 12 + fi * 4);
                                var ttf = ExtractTtfFromTtc(raw, offset);
                                var fallback = Path.GetFileNameWithoutExtension(path) + (fi > 0 ? $"_{fi}" : "");
                                LoadSingleFont(ttf, fallback);
                            }
                            catch { /* skip faces that fail to parse */ }
                        }
                    }
                    else
                    {
                        LoadSingleFont(raw, Path.GetFileNameWithoutExtension(path));
                    }
                }
                catch { /* skip fonts that fail to parse */ }
            }

            foreach (var path in candidatePaths)
                LoadFontFile(path);

            // 3) Also look up any preferred font names (e.g. "Franklin Gothic Medium") that
            //    were not covered by the standard CJK/symbol candidate list, and try to
            //    find matching system font files so those fonts can be embedded.
            if (cpsByPreferredFont.Count > 0)
            {
                var loadedPaths = new HashSet<string>(candidatePaths, StringComparer.OrdinalIgnoreCase);
                var loadedPreferredFaces = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var prefName in cpsByPreferredFont.Keys)
                {
                    if (UsesLegacySimplifiedChineseFallback(prefName))
                    {
                        const string officeFallback = "MS UI Gothic";
                        var fallbackPath = FindSystemFontByPreferredName(officeFallback);
                        if (fallbackPath != null && loadedPreferredFaces.Add(officeFallback))
                            LoadSingleFont(LoadPreferredTtfFont(fallbackPath, officeFallback), officeFallback);
                    }

                    var extraPath = FindSystemFontByPreferredName(prefName);
                    if (extraPath != null && !loadedPaths.Contains(extraPath))
                    {
                        LoadFontFile(extraPath);
                        loadedPaths.Add(extraPath);
                    }
                }

                // 4) Load bold variants for preferred fonts that have bold text blocks.
                // This enables using the actual bold font file (e.g. GOTHICB.TTF) instead
                // of simulating bold via stroke rendering.
                foreach (var prefName in boldPreferredFontNames)
                {
                    var boldName = prefName + " Bold";
                    var boldPath = FindSystemFontByPreferredName(boldName);
                    if (boldPath != null && !loadedPaths.Contains(boldPath))
                    {
                        LoadFontFile(boldPath);
                        loadedPaths.Add(boldPath);
                        // Register the bold font with the same codepoints as the regular font
                        if (cpsByPreferredFont.TryGetValue(prefName, out var regularCps))
                            cpsByPreferredFont[boldName] = new HashSet<int>(regularCps);
                    }
                }

                // 5) Load italic variants for preferred fonts that have italic text blocks.
                foreach (var prefName in italicPreferredFontNames)
                {
                    var italicName = prefName + " Italic";
                    var italicPath = FindSystemFontByPreferredName(italicName);
                    if (italicPath != null && !loadedPaths.Contains(italicPath))
                    {
                        LoadFontFile(italicPath);
                        loadedPaths.Add(italicPath);
                        if (cpsByPreferredFont.TryGetValue(prefName, out var regularCps))
                            cpsByPreferredFont[italicName] = new HashSet<int>(regularCps);
                    }
                }

                // 6) Load bold italic variants for preferred fonts that have both bold and italic text blocks.
                foreach (var prefName in boldItalicPreferredFontNames)
                {
                    var boldItalicName = prefName + " Bold Italic";
                    var boldItalicPath = FindSystemFontByPreferredName(boldItalicName);
                    if (boldItalicPath != null && !loadedPaths.Contains(boldItalicPath))
                    {
                        LoadFontFile(boldItalicPath);
                        loadedPaths.Add(boldItalicPath);
                        if (cpsByPreferredFont.TryGetValue(prefName, out var regularCps))
                            cpsByPreferredFont[boldItalicName] = new HashSet<int>(regularCps);
                    }
                }
            }

            // Identify a dedicated emoji font slot (by filename)
            var emojiFontIdx = -1;
            for (var fi = 0; fi < loadedFonts.Count; fi++)
            {
                var n = loadedFonts[fi].name;
                if (n.Contains("emj", StringComparison.OrdinalIgnoreCase) ||
                    n.Contains("emoji", StringComparison.OrdinalIgnoreCase))
                { emojiFontIdx = fi; break; }
            }

            // Assign each code point to the first font that covers it AND has actual glyph outlines.
            // For emoji ranges, prefer the dedicated emoji font to avoid CJK placeholder glyphs.
            var uncovered = new List<int>();
            foreach (var cp in unicodeCodePoints)
            {
                bool found = false;

                // If source content provided a preferred font (e.g. DOCX run font),
                // try that family first before generic fallback selection.
                if (!found && preferredFontsByCodePoint.TryGetValue(cp, out var preferredName))
                {
                    var preferredIdx = FindPreferredFontIndex(loadedFonts, preferredName);
                    if (preferredIdx >= 0
                        && loadedFonts[preferredIdx].cmap.TryGetValue(cp, out var preferredGid)
                        && HasUsableGlyph(loadedFonts[preferredIdx].ttf, cp, preferredGid))
                    {
                        cpToFontSlot[cp] = preferredIdx;
                        found = true;
                    }

                    if (!found && UsesLegacySimplifiedChineseFallback(preferredName))
                    {
                        var fallbackIdx = FindPreferredFontIndex(loadedFonts, "DengXian Light");
                        if (fallbackIdx >= 0
                            && loadedFonts[fallbackIdx].cmap.TryGetValue(cp, out var fallbackGid)
                            && HasUsableGlyph(loadedFonts[fallbackIdx].ttf, cp, fallbackGid))
                        {
                            cpToFontSlot[cp] = fallbackIdx;
                            found = true;
                        }
                    }
                }

                // For emoji ranges, try the emoji font first
                if (!found && emojiFontIdx >= 0 && IsEmojiRange(cp))
                {
                    if (loadedFonts[emojiFontIdx].cmap.TryGetValue(cp, out var egid) &&
                        HasGlyphOutline(loadedFonts[emojiFontIdx].ttf, egid))
                    {
                        cpToFontSlot[cp] = emojiFontIdx;
                        found = true;
                    }
                }

                if (!found)
                {
                    for (var subsettablePass = 0; subsettablePass < 2 && !found; subsettablePass++)
                    {
                        var requireSubsettable = subsettablePass == 0;
                        for (var fi = 0; fi < loadedFonts.Count; fi++)
                        {
                            if (CanSubsetTrueTypeFont(loadedFonts[fi].ttf) != requireSubsettable)
                                continue;

                            if (loadedFonts[fi].cmap.TryGetValue(cp, out var gid)
                                && HasUsableGlyph(loadedFonts[fi].ttf, cp, gid))
                            {
                                cpToFontSlot[cp] = fi;
                                found = true;
                                break;
                            }
                        }
                    }
                }
                if (!found) uncovered.Add(cp);
            }

            // For uncovered characters, assign to the first loaded font (best effort)
            if (uncovered.Count > 0 && loadedFonts.Count > 0)
                foreach (var cp in uncovered)
                    cpToFontSlot[cp] = 0;

            // Resolve preferred font names → loaded font indices so we can ensure
            // those font slots exist even if they didn't win any global assignment.
            var preferredNameToLoadedIdx = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var prefName in cpsByPreferredFont.Keys)
            {
                var idx = FindPreferredFontIndex(loadedFonts, prefName);
                if (idx >= 0)
                    preferredNameToLoadedIdx[prefName] = idx;
            }

            // Build EmbeddedFontInfo for each font slot actually used
            var usedSlots = new SortedSet<int>(cpToFontSlot.Values);
            // Also include font slots requested by per-block preferred fonts
            foreach (var idx in preferredNameToLoadedIdx.Values)
                usedSlots.Add(idx);
            var slotRemap = new Dictionary<int, int>(); // old slot → new sequential index
            foreach (var slot in usedSlots)
            {
                var newIdx = embeddedFonts.Count;
                slotRemap[slot] = newIdx;

                var (ttf, cmap, advances, upm, asc, desc, capH, bbox, name) = loadedFonts[slot];
                var scale = 1000.0 / upm;
                var charsForFont = new SortedSet<int>(unicodeCodePoints.Where(cp => cpToFontSlot.TryGetValue(cp, out var s) && s == slot));

                // Expand with codepoints from blocks that prefer this font slot,
                // so per-block rendering can use the correct font for each character.
                foreach (var (prefName, prefCps) in cpsByPreferredFont)
                {
                    if (preferredNameToLoadedIdx.TryGetValue(prefName, out var prefIdx) && prefIdx == slot)
                    {
                        foreach (var cp in prefCps)
                            if (cmap.ContainsKey(cp))
                                charsForFont.Add(cp);
                    }
                }

                // Build code point → CID mapping. BMP chars use identity mapping;
                // non-BMP chars (e.g. emoji) get assigned CIDs in the PUA range.
                var cpToCid = new Dictionary<int, int>();
                var nextPuaCid = 0xE000;
                foreach (var cp in charsForFont)
                {
                    if (cp <= 0xFFFF)
                        cpToCid[cp] = cp;
                    else
                    {
                        // Skip PUA slots that are already used by actual text
                        while (charsForFont.Contains(nextPuaCid) && nextPuaCid < 0xF8FF)
                            nextPuaCid++;
                        cpToCid[cp] = nextPuaCid++;
                    }
                }

                var cidToGid = BuildCidToGidMap(charsForFont, cmap, cpToCid);
                var wArray = BuildWArray(charsForFont, cmap, advances, upm, cpToCid);
                var toUnicode = BuildToUnicodeCMap(charsForFont, cpToCid);

                // Subset: keep only needed glyphs
                var neededGlyphs = new HashSet<ushort> { 0 };
                foreach (var cp in charsForFont)
                    if (cmap.TryGetValue(cp, out var gid))
                        neededGlyphs.Add(gid);
                var subsetFont = SubsetTtfFont(ttf, neededGlyphs);

                var compressedFont = CompressToZlib(subsetFont);

                embeddedFonts.Add(new EmbeddedFontInfo
                {
                    // PDF name objects cannot contain unescaped spaces; sanitize
                    // by replacing spaces with hyphens (e.g. "Times New Roman" → "Times-New-Roman").
                    FontName = name.Replace(' ', '-'),
                    CompressedFontData = compressedFont,
                    CidToGidMapData = cidToGid,
                    WArrayString = wArray,
                    ToUnicodeCMap = toUnicode,
                    FontUncompressedLength = subsetFont.Length,
                    Ascent = (int)(asc * scale),
                    Descent = (int)(desc * scale),
                    CapHeight = (int)(capH * scale),
                    Bbox = [.. bbox.Select(v => (int)(v * scale))],
                    CpToCid = cpToCid,
                    GlyphAdvances = advances,
                    Upm = upm,
                    Cmap = cmap,
                });
            }

            // Remap cpToFontSlot to sequential indices
            var remapped = new Dictionary<int, int>(cpToFontSlot.Count);
            foreach (var (cp, slot) in cpToFontSlot)
                remapped[cp] = slotRemap[slot];
            cpToFontSlot = remapped;

            // Build preferred font name → embedded slot index mapping for per-block rendering
            foreach (var (prefName, loadedIdx) in preferredNameToLoadedIdx)
                if (slotRemap.TryGetValue(loadedIdx, out var embIdx))
                    fontNameToSlot[prefName] = embIdx;
        }

        var resources = new FontResources(embeddedFonts, cpToFontSlot, fontNameToSlot);

        // Pre-build content streams
        var contentStreams = new List<byte[]>(pageCount);
        for (var i = 0; i < pageCount; i++)
            contentStreams.Add(System.Text.Encoding.Latin1.GetBytes(BuildContentStream(pages[i], resources)));

        // Allocate object numbers.
        //   1 = Catalog, 2 = Pages, 3 = Font F1 (Helvetica/WinAnsi), 4 = Font F1B (Helvetica-Bold/WinAnsi)
        //   5 = Font F1I (Helvetica-Oblique/WinAnsi), 6 = Font F1BI (Helvetica-BoldOblique/WinAnsi)
        //   Per embedded font: 6 objects (ToUnicode, Descriptor, CIDFont, Type0, FontFile2, CIDToGIDMap)
        //   Per page: content stream obj, N image XObject objs, page obj
        var nextObj = 7;

        // Allocate font objects
        foreach (var ef in embeddedFonts)
        {
            ef.ToUnicodeObj = nextObj++;
            ef.DescriptorObj = nextObj++;
            ef.CidFontObj = nextObj++;
            ef.Type0Obj = nextObj++;
            ef.FontFileObj = nextObj++;
            ef.CidToGidObj = nextObj++;
        }

        var contentObjNums = new List<int>(pageCount);
        var imageObjNums = new List<List<int>>(pageCount);
        var imageAuxObjNums = new List<List<int>>(pageCount); // SMask for PNG or a bitmap within a form
        var pageObjNums = new List<int>(pageCount);

        for (var i = 0; i < pageCount; i++)
        {
            contentObjNums.Add(nextObj++);
            var imgNums = new List<int>();
            var auxNums = new List<int>();
            for (var j = 0; j < pages[i].ImageBlocks.Count; j++)
            {
                imgNums.Add(nextObj++);
                var image = pages[i].ImageBlocks[j].Image;
                // Allocate auxiliary resources only for images which need them.
                if (image.Drawing?.Bitmap != null || (image.Format == ImageFormat.Png && IsRgbaPng(image.Data)))
                    auxNums.Add(nextObj++);
                else
                    auxNums.Add(0); // no mask needed
            }
            imageObjNums.Add(imgNums);
            imageAuxObjNums.Add(auxNums);
            pageObjNums.Add(nextObj++);
        }

        _objectCount = nextObj - 1;
        _objectOffsets.Clear();
        for (var i = 0; i <= _objectCount; i++)
            _objectOffsets.Add(0);

        // ── Object 1: Catalog ──────────────────────────────────────────────
        _objectOffsets[1] = Position;
        WriteRaw("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

        // ── Object 2: Pages ────────────────────────────────────────────────
        _objectOffsets[2] = Position;
        var kids = string.Join(" ", pageObjNums.Select(n => $"{n} 0 R"));
        WriteRaw($"2 0 obj\n<< /Type /Pages /Kids [{kids}] /Count {pageCount} >>\nendobj\n");

        // ── Object 3: Font F1 (Helvetica, built-in WinAnsiEncoding) ────────
        _objectOffsets[3] = Position;
        WriteRaw("3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n");

        // ── Object 4: Font F1B (Helvetica-Bold, built-in WinAnsiEncoding) ──
        _objectOffsets[4] = Position;
        WriteRaw("4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n");

        // ── Object 5: Font F1I (Helvetica-Oblique, built-in WinAnsiEncoding) ──
        _objectOffsets[5] = Position;
        WriteRaw("5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>\nendobj\n");

        // ── Object 6: Font F1BI (Helvetica-BoldOblique, built-in WinAnsiEncoding) ──
        _objectOffsets[6] = Position;
        WriteRaw("6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-BoldOblique /Encoding /WinAnsiEncoding >>\nendobj\n");

        // ── Per-font objects (F2, F3, …) ───────────────────────────────────
        for (var fi = 0; fi < embeddedFonts.Count; fi++)
        {
            var ef = embeddedFonts[fi];

            // ToUnicode CMap stream
            _objectOffsets[ef.ToUnicodeObj] = Position;
            var toUnicodeBytes = Encoding.ASCII.GetBytes(ef.ToUnicodeCMap);
            WriteRaw($"{ef.ToUnicodeObj} 0 obj\n<< /Length {toUnicodeBytes.Length} >>\nstream\n");
            WriteBytes(toUnicodeBytes);
            WriteRaw("\nendstream\nendobj\n");

            // FontDescriptor
            _objectOffsets[ef.DescriptorObj] = Position;
            WriteRaw($"{ef.DescriptorObj} 0 obj\n");
            WriteRaw("<< /Type /FontDescriptor\n");
            WriteRaw($"/FontName /{ef.FontName}\n");
            WriteRaw("/Flags 32\n");
            WriteRaw($"/FontBBox [{ef.Bbox[0]} {ef.Bbox[1]} {ef.Bbox[2]} {ef.Bbox[3]}]\n");
            WriteRaw("/ItalicAngle 0\n");
            WriteRaw($"/Ascent {ef.Ascent}\n");
            WriteRaw($"/Descent {ef.Descent}\n");
            WriteRaw($"/CapHeight {ef.CapHeight}\n");
            WriteRaw("/StemV 80\n");
            WriteRaw($"/FontFile2 {ef.FontFileObj} 0 R\n");
            WriteRaw(">>\nendobj\n");

            // CIDFont
            _objectOffsets[ef.CidFontObj] = Position;
            WriteRaw($"{ef.CidFontObj} 0 obj\n");
            WriteRaw("<< /Type /Font /Subtype /CIDFontType2\n");
            WriteRaw($"/BaseFont /{ef.FontName}\n");
            WriteRaw("/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>\n");
            WriteRaw($"/FontDescriptor {ef.DescriptorObj} 0 R\n");
            WriteRaw("/DW 1000\n");
            WriteRaw($"/W {ef.WArrayString}\n");
            WriteRaw($"/CIDToGIDMap {ef.CidToGidObj} 0 R\n");
            WriteRaw(">>\nendobj\n");

            // Type0 font wrapper (Fn where n = fi + 2)
            _objectOffsets[ef.Type0Obj] = Position;
            WriteRaw($"{ef.Type0Obj} 0 obj\n");
            WriteRaw("<< /Type /Font /Subtype /Type0\n");
            WriteRaw($"/BaseFont /{ef.FontName}\n");
            WriteRaw("/Encoding /Identity-H\n");
            WriteRaw($"/DescendantFonts [{ef.CidFontObj} 0 R]\n");
            WriteRaw($"/ToUnicode {ef.ToUnicodeObj} 0 R\n");
            WriteRaw(">>\nendobj\n");

            // FontFile2 (compressed TrueType)
            _objectOffsets[ef.FontFileObj] = Position;
            WriteRaw($"{ef.FontFileObj} 0 obj\n");
            WriteRaw($"<< /Length {ef.CompressedFontData.Length} /Length1 {ef.FontUncompressedLength} /Filter /FlateDecode >>\n");
            WriteRaw("stream\n");
            WriteBytes(ef.CompressedFontData);
            WriteRaw("\nendstream\nendobj\n");

            // CIDToGIDMap stream
            _objectOffsets[ef.CidToGidObj] = Position;
            WriteRaw($"{ef.CidToGidObj} 0 obj\n");
            WriteRaw($"<< /Length {ef.CidToGidMapData.Length} /Filter /FlateDecode >>\n");
            WriteRaw("stream\n");
            WriteBytes(ef.CidToGidMapData);
            WriteRaw("\nendstream\nendobj\n");
        }

        // ── Per-page objects ───────────────────────────────────────────────
        for (var i = 0; i < pageCount; i++)
        {
            var page = pages[i];

            // Content stream
            var content = contentStreams[i];
            var encodedContent = _options.CompressContentStreams ? CompressToZlib(content) : content;
            var filter = _options.CompressContentStreams ? " /Filter /FlateDecode" : "";
            _objectOffsets[contentObjNums[i]] = Position;
            WriteRaw($"{contentObjNums[i]} 0 obj\n<< /Length {encodedContent.Length}{filter} >>\nstream\n");
            WriteBytes(encodedContent);
            WriteRaw("\nendstream\nendobj\n");

            // Image XObjects
            for (var j = 0; j < page.ImageBlocks.Count; j++)
            {
                var image = page.ImageBlocks[j].Image;
                if (image.Drawing is { } drawing)
                    WriteMetafile(imageObjNums[i][j], drawing, imageAuxObjNums[i][j], resources);
                else
                    WriteImageXObject(imageObjNums[i][j], image, imageAuxObjNums[i][j]);
            }

            // Page dictionary
            var w = page.Width.ToString(CultureInfo.InvariantCulture);
            var h = page.Height.ToString(CultureInfo.InvariantCulture);
            _objectOffsets[pageObjNums[i]] = Position;
            WriteRaw($"{pageObjNums[i]} 0 obj\n");
            WriteRaw($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {w} {h}]\n");
            WriteRaw($"/Contents {contentObjNums[i]} 0 R\n");
            WriteRaw("/Resources <<\n");
            WriteFontResources(embeddedFonts);
            if (imageObjNums[i].Count > 0)
            {
                WriteRaw("/XObject <<\n");
                for (var j = 0; j < imageObjNums[i].Count; j++)
                    WriteRaw($"/Im{j} {imageObjNums[i][j]} 0 R\n");
                WriteRaw(">>\n");
            }

            var hasAlpha = page.ImageBlocks.Any(block => block.Image.Alpha < 1f)
                || page.RectBlocks.Any(rect => rect.Alpha < 1f)
                || page.PolygonBlocks.Any(polygon => polygon.Alpha < 1f);
            if (hasAlpha)
            {
                WriteRaw("/ExtGState <<\n");
                for (var j = 0; j < page.ImageBlocks.Count; j++)
                {
                    if (page.ImageBlocks[j].Image.Alpha < 1f)
                    {
                        var ca = page.ImageBlocks[j].Image.Alpha.ToString("F3", CultureInfo.InvariantCulture);
                        WriteRaw($"/GS_A{j} << /Type /ExtGState /ca {ca} /CA {ca} >>\n");
                    }
                }
                for (var j = 0; j < page.RectBlocks.Count; j++)
                {
                    if (page.RectBlocks[j].Alpha < 1f)
                    {
                        var ca = page.RectBlocks[j].Alpha.ToString("F3", CultureInfo.InvariantCulture);
                        WriteRaw($"/GS_R{j} << /Type /ExtGState /ca {ca} /CA {ca} >>\n");
                    }
                }
                for (var j = 0; j < page.PolygonBlocks.Count; j++)
                {
                    if (page.PolygonBlocks[j].Alpha < 1f)
                    {
                        var ca = page.PolygonBlocks[j].Alpha.ToString("F3", CultureInfo.InvariantCulture);
                        WriteRaw($"/GS_P{j} << /Type /ExtGState /ca {ca} /CA {ca} >>\n");
                    }
                }
                WriteRaw(">>\n");
            }
            WriteRaw(">>\n");
            WriteRaw(">>\nendobj\n");
        }

        // ── Cross-reference table ──────────────────────────────────────────
        var xrefOffset = Position;
        WriteRaw("xref\n");
        WriteRaw($"0 {_objectCount + 1}\n");
        WriteRaw("0000000000 65535 f \n");
        for (var i = 1; i <= _objectCount; i++)
            WriteRaw($"{_objectOffsets[i]:D10} 00000 n \n");

        // ── Trailer ────────────────────────────────────────────────────────
        WriteRaw("trailer\n");
        WriteRaw($"<< /Size {_objectCount + 1} /Root 1 0 R >>\n");
        WriteRaw("startxref\n");
        WriteRaw($"{xrefOffset}\n");
        WriteRaw("%%EOF\n");

        _stream.Flush();
    }
}

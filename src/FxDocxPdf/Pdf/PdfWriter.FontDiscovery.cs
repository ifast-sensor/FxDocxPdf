// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    /// <summary>
    /// Lazily-built cache: normalized font name → system font file path.
    /// Built on first access by scanning the system fonts directory and reading
    /// each font file's name table.  Used to locate fonts like "Franklin Gothic Medium"
    /// that are not in the default CJK/symbol candidate list.
    /// </summary>
    private static readonly Lazy<Dictionary<string, string>> _systemFontNameCache
        = new(BuildSystemFontNameCache, System.Threading.LazyThreadSafetyMode.ExecutionAndPublication);
    private static readonly object OfficeCloudFontCacheLock = new();
    private static readonly Dictionary<string, string?> OfficeCloudFontCache = new(StringComparer.OrdinalIgnoreCase);

    private static Dictionary<string, string> BuildSystemFontNameCache()
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // Family aliases must not shadow an exact face when the bold/italic file is seen first.
        var fallback = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        string fontDir;
        if (OperatingSystem.IsWindows())
            fontDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        else if (OperatingSystem.IsMacOS())
            fontDir = "/System/Library/Fonts";
        else
            fontDir = "/usr/share/fonts";

        if (!Directory.Exists(fontDir)) return result;

        // On Linux/macOS fonts live in subdirectories; Windows Fonts dir is flat.
        var searchOption = OperatingSystem.IsWindows() ? SearchOption.TopDirectoryOnly : SearchOption.AllDirectories;
        foreach (var file in Directory.GetFiles(fontDir, "*", searchOption))
        {
            var ext = Path.GetExtension(file).ToLowerInvariant();
            if (ext is not (".ttf" or ".otf" or ".ttc")) continue;
            try
            {
                var ttf = File.ReadAllBytes(file);
                if (ext == ".ttc")
                {
                    // TrueType Collection: register each sub-font by its name.
                    if (ttf.Length >= 12 && ttf[0] == 't' && ttf[1] == 't' && ttf[2] == 'c' && ttf[3] == 'f')
                    {
                        int numFonts = (ttf[8] << 24) | (ttf[9] << 16) | (ttf[10] << 8) | ttf[11];
                        for (var fi = 0; fi < numFonts; fi++)
                        {
                            var offPos = 12 + fi * 4;
                            if (offPos + 4 > ttf.Length) break;
                            int fontOff = (ttf[offPos] << 24) | (ttf[offPos+1] << 16) | (ttf[offPos+2] << 8) | ttf[offPos+3];
                            var (fam, full) = ReadFontNames(ttf, fontOff);
                            if (!string.IsNullOrEmpty(full))  { var k = NormalizeFontName(full);  if (!result.ContainsKey(k)) result[k] = file; }
                            if (!string.IsNullOrEmpty(fam))   { var k = NormalizeFontName(fam); fallback.TryAdd(k, file); }
                        }
                    }
                    continue;
                }
                var (family, fullName) = ReadFontNames(ttf, 0);
                if (!string.IsNullOrEmpty(fullName))
                    { var k = NormalizeFontName(fullName);   if (!result.ContainsKey(k)) result[k] = file; }
                if (!string.IsNullOrEmpty(family))
                    { var k = NormalizeFontName(family); fallback.TryAdd(k, file); }
            }
            catch { }
        }
        foreach (var alias in fallback)
            result.TryAdd(alias.Key, alias.Value);
        return result;
    }

    /// <summary>
    /// If <paramref name="fontName"/> names a font family that is NOT installed on the
    /// current system but the document expects a serif (e.g. proprietary "AvenirNext LT
    /// Pro Medium" / "AvenirNext LT Pro Light" used by some templates — Word/LibreOffice
    /// silently substitute these with Liberation Serif when the proprietary face is
    /// unavailable), remap to "Times New Roman" so an actual serif TTF is embedded
    /// instead of falling back to the built-in sans-serif Helvetica. Conservative: only
    /// applies to a small allow-list of known missing-font patterns and only when TNR
    /// is itself installed.
    /// </summary>
    internal static string? MaybeFallbackForMissingFont(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return fontName;
        // Skip well-known fonts that already have substitutes — they intentionally
        // route through the built-in Helvetica path.
        if (_latinFontSubstitutes.Contains(fontName!)) return fontName;
        // Only apply to known proprietary serif/sans families that aren't on most systems.
        // Today: the Avenir Next LT Pro family used by the "MODERN LIVING" template.
        if (fontName!.IndexOf("Avenir", StringComparison.OrdinalIgnoreCase) < 0)
            return fontName;
        // Honor the original if it actually IS installed.
        if (FindSystemFontByPreferredName(fontName) != null) return fontName;
        // Fallback target must itself be available.
        if (FindSystemFontByPreferredName("Times New Roman") == null) return fontName;
        return "Times New Roman";
    }

    internal static bool TryMeasurePreferredFontWidth(string? fontName, string text, float fontSize,
        bool bold, bool italic, float charSpacing, out float width)
    {
        width = 0;
        if (string.IsNullOrWhiteSpace(fontName)) return false;
        if (string.IsNullOrEmpty(text)) return true;

        var candidates = new List<string>();
        if (bold && italic) candidates.Add(fontName! + " Bold Italic");
        if (bold) candidates.Add(fontName! + " Bold");
        if (italic) candidates.Add(fontName! + " Italic");
        candidates.Add(fontName!);

        foreach (var candidate in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (!TryGetMeasureFont(candidate, out var font)) continue;
            if (TryMeasureFontWidth(font, text, fontSize, charSpacing, out width))
                return true;
        }

        return false;
    }

    private static bool TryGetMeasureFont(string fontName, out FontMeasureInfo font)
    {
        var key = fontName.Trim();
        lock (MeasureFontCacheLock)
        {
            if (MeasureFontCache.TryGetValue(key, out var cached))
            {
                font = cached!;
                return cached != null;
            }
        }

        FontMeasureInfo? loaded = null;
        try
        {
            var path = FindSystemFontByPreferredName(fontName);
            if (path != null)
            {
                var ttf = LoadPreferredTtfFont(path, fontName);
                var cmap = ParseCmapTable(ttf);
                if (cmap.Count > 0)
                {
                    var (advances, upm) = ParseHmtxWidths(ttf);
                    loaded = new FontMeasureInfo { Cmap = cmap, GlyphAdvances = advances, Upm = upm };
                }
            }
        }
        catch { }

        lock (MeasureFontCacheLock)
            MeasureFontCache[key] = loaded;

        font = loaded!;
        return loaded != null;
    }

    private static bool TryMeasureFontWidth(FontMeasureInfo font, string text, float fontSize,
        float charSpacing, out float width)
    {
        double total = 0;
        foreach (var cp in EnumerateCodePoints(text))
        {
            if (cp < ' ') continue;
            if (cp == 0x2009)
            {
                total += font.Upm / 4.0;
                continue;
            }
            if (!font.Cmap.TryGetValue(cp, out var gid) || gid >= font.GlyphAdvances.Length)
            {
                width = 0;
                return false;
            }
            total += font.GlyphAdvances[gid];
        }

        width = (float)(total * fontSize / font.Upm);
        if (charSpacing != 0 && text.Length > 1)
            width += charSpacing * (text.Length - 1);
        return true;
    }

    private static byte[] LoadPreferredTtfFont(string path, string fontName)
    {
        var raw = File.ReadAllBytes(path);
        if (raw.Length > 12 && raw[0] == 't' && raw[1] == 't' && raw[2] == 'c' && raw[3] == 'f')
        {
            var numFonts = (int)ReadU32(raw, 8);
            if (numFonts <= 0) return LoadTtfFontFromBytes(raw);

            var target = NormalizeFontName(fontName);
            var fallbackOffset = (int)ReadU32(raw, 12);
            var partialMatchOffset = -1;

            for (var fi = 0; fi < numFonts; fi++)
            {
                var offPos = 12 + fi * 4;
                if (offPos + 4 > raw.Length) break;
                var offset = (int)ReadU32(raw, offPos);
                var (family, fullName) = ReadFontNames(raw, offset);
                var familyKey = NormalizeFontName(family);
                var fullKey = NormalizeFontName(fullName);

                if (familyKey == target || fullKey == target)
                    return ExtractTtfFromTtc(raw, offset);

                if (partialMatchOffset < 0
                    && ((fullKey.Length > 0 && fullKey.Contains(target, StringComparison.Ordinal))
                        || (familyKey.Length > 0 && familyKey.Contains(target, StringComparison.Ordinal))
                        || IsFontAliasMatch(target, fullKey)
                        || IsFontAliasMatch(target, familyKey)))
                    partialMatchOffset = offset;
            }

            return ExtractTtfFromTtc(raw, partialMatchOffset >= 0 ? partialMatchOffset : fallbackOffset);
        }

        return LoadTtfFontFromBytes(raw);
    }

    /// <summary>
    /// Tries to find a system font file whose family or full name matches <paramref name="fontName"/>.
    /// Returns the full file path, or null if not found.
    /// </summary>
    private static string? FindSystemFontByPreferredName(string fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return null;

        var exactPath = FindExactFontByPreferredName(fontName);
        if (exactPath != null)
            return exactPath;

        // Rendering already assigns characters from an unavailable Office CJK
        // family to the first installed CJK candidate. Use that same font for
        // layout measurement so alignment does not depend on Helvetica estimates.
        if (CjkFontFileMap.ContainsKey(fontName))
            return FindSystemFontCandidates().FirstOrDefault(candidate =>
                !Path.GetFileName(candidate).Contains("Emoji", StringComparison.OrdinalIgnoreCase));

        return null;
    }

    private static string? FindExactFontByPreferredName(string fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return null;

        if (OperatingSystem.IsWindows())
        {
            string[]? mappedFiles = null;
            if (!CjkFontFileMap.TryGetValue(fontName, out mappedFiles))
                LatinFontFileMap.TryGetValue(fontName, out mappedFiles);
            if (mappedFiles != null)
            {
                var fontDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
                foreach (var mappedFile in mappedFiles)
                {
                    var mappedPath = Path.Combine(fontDir, mappedFile);
                    if (File.Exists(mappedPath))
                        return mappedPath;
                }
            }
        }

        var cache = _systemFontNameCache.Value;
        var normalized = NormalizeFontName(fontName);
        if (cache.TryGetValue(normalized, out var path))
            return path;

        var officeCloudPath = FindOfficeCloudFontByPreferredName(fontName);
        if (officeCloudPath != null)
            return officeCloudPath;
        return null;
    }

    private void RecordMissingFonts(IReadOnlyList<PdfPage> pages)
    {
        var diagnostics = _options.Diagnostics;
        if (diagnostics == null) return;

        foreach (var group in pages
            .SelectMany(page => page.TextBlocks)
            .Where(block => !string.IsNullOrWhiteSpace(block.Text)
                && !string.IsNullOrWhiteSpace(block.PreferredFontName))
            .GroupBy(block => block.PreferredFontName!, StringComparer.OrdinalIgnoreCase))
        {
            if (IsPreferredFontAvailable(group.Key)) continue;
            diagnostics.RecordMissingFont(group.Key, group.Count());
        }
    }

    private bool IsPreferredFontAvailable(string fontName)
    {
        var normalized = NormalizeFontName(fontName);
        foreach (var (registeredName, data) in _options.Fonts)
        {
            if (NormalizeFontName(registeredName) == normalized) return true;
            try
            {
                var (family, fullName) = ReadFontNames(data);
                if (NormalizeFontName(family) == normalized
                    || NormalizeFontName(fullName) == normalized)
                    return true;
            }
            catch { }
        }
        return FindExactFontByPreferredName(fontName) != null;
    }

    internal static string? FindOfficeCloudFontByPreferredName(string fontName, string? fontCacheRoot = null)
    {
        if (!OperatingSystem.IsWindows() || string.IsNullOrWhiteSpace(fontName)) return null;

        var normalized = NormalizeFontName(fontName);
        if (fontCacheRoot == null)
        {
            lock (OfficeCloudFontCacheLock)
                if (OfficeCloudFontCache.TryGetValue(normalized, out var cached))
                    return cached;
        }

        fontCacheRoot ??= Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Microsoft", "FontCache");
        var result = FindOfficeCloudFontByPreferredNameCore(fontName, normalized, fontCacheRoot);

        if (fontCacheRoot.EndsWith(Path.Combine("Microsoft", "FontCache"), StringComparison.OrdinalIgnoreCase))
        {
            lock (OfficeCloudFontCacheLock)
                OfficeCloudFontCache[normalized] = result;
        }
        return result;
    }

    private static string? FindOfficeCloudFontByPreferredNameCore(
        string fontName, string normalized, string fontCacheRoot)
    {
        if (!Directory.Exists(fontCacheRoot)) return null;

        var familyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { fontName.Trim() };
        foreach (var suffix in new[] { " Bold Italic", " Bold", " Italic", " Regular" })
            if (fontName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                familyNames.Add(fontName[..^suffix.Length].Trim());

        string? familyFallback = null;
        try
        {
            foreach (var versionDir in Directory.EnumerateDirectories(fontCacheRoot))
            {
                var cloudRoot = Path.Combine(versionDir, "CloudFonts");
                if (!Directory.Exists(cloudRoot)) continue;
                foreach (var familyName in familyNames)
                {
                    var familyDir = Path.Combine(cloudRoot, familyName);
                    if (!Directory.Exists(familyDir)) continue;
                    foreach (var file in Directory.EnumerateFiles(familyDir))
                    {
                        var extension = Path.GetExtension(file);
                        if (extension is not (".ttf" or ".otf" or ".ttc")) continue;
                        try
                        {
                            var data = File.ReadAllBytes(file);
                            var (family, fullName) = ReadFontNames(data);
                            var familyKey = NormalizeFontName(family);
                            var fullKey = NormalizeFontName(fullName);
                            if (fullKey == normalized)
                                return file;
                            if (familyKey != normalized) continue;
                            if (fullKey == normalized + "regular" || fullKey == normalized + "normal")
                                return file;
                            familyFallback ??= file;
                        }
                        catch { }
                    }
                }
            }
        }
        catch { }
        return familyFallback;
    }

    /// <summary>
    /// Reads the font family name (name ID 1) and full name (name ID 4) from a TrueType/OpenType font binary.
    /// <paramref name="baseOffset"/> is the start of the Offset Table within the buffer (0 for standalone .ttf/.otf;
    /// the per-font offset stored in the TTC header for .ttc collections).
    /// The name-table offset stored inside the font directory is always an absolute file offset, so no
    /// adjustment is needed beyond shifting the Offset Table parsing by <paramref name="baseOffset"/>.
    /// Returns empty strings if the name table cannot be read.
    /// </summary>
    private static (string family, string fullName) ReadFontNames(byte[] ttf, int baseOffset = 0)
    {
        try
        {
            if (ttf.Length < baseOffset + 12) return ("", "");
            int numTables = (ttf[baseOffset + 4] << 8) | ttf[baseOffset + 5];

            // Find the 'name' table record
            int nameTableOffset = -1;
            for (var i = 0; i < numTables; i++)
            {
                var pos = baseOffset + 12 + i * 16;
                if (pos + 16 > ttf.Length) break;
                if (ttf[pos] == 'n' && ttf[pos+1] == 'a' && ttf[pos+2] == 'm' && ttf[pos+3] == 'e')
                {
                    nameTableOffset = (ttf[pos+8] << 24) | (ttf[pos+9] << 16) | (ttf[pos+10] << 8) | ttf[pos+11];
                    break;
                }
            }
            if (nameTableOffset < 0 || nameTableOffset + 6 > ttf.Length) return ("", "");

            int nameCount      = (ttf[nameTableOffset+2] << 8) | ttf[nameTableOffset+3];
            int stringAreaBase = nameTableOffset + ((ttf[nameTableOffset+4] << 8) | ttf[nameTableOffset+5]);

            string family = "", fullName = "";
            for (var i = 0; i < nameCount; i++)
            {
                var p = nameTableOffset + 6 + i * 12;
                if (p + 12 > ttf.Length) break;
                var platformID = (ttf[p]   << 8) | ttf[p+1];
                var encodingID = (ttf[p+2] << 8) | ttf[p+3];
                var nameID     = (ttf[p+6] << 8) | ttf[p+7];
                var length     = (ttf[p+8] << 8) | ttf[p+9];
                var offset     = (ttf[p+10] << 8) | ttf[p+11];

                if (nameID != 1 && nameID != 4) continue;

                var strStart = stringAreaBase + offset;
                if (strStart + length > ttf.Length) continue;

                string value;
                if (platformID == 3 && encodingID == 1)
                    value = System.Text.Encoding.BigEndianUnicode.GetString(ttf, strStart, length);
                else if (platformID == 1)
                    value = System.Text.Encoding.ASCII.GetString(ttf, strStart, length);
                else
                    continue;

                if (nameID == 1 && string.IsNullOrEmpty(family))
                    family = value;
                else if (nameID == 4 && string.IsNullOrEmpty(fullName))
                    fullName = value;
            }
            return (family, fullName);
        }
        catch { return ("", ""); }
    }

    /// <summary>
    /// Maps well-known CJK font names (Chinese, Japanese, Korean) to their
    /// system font file names (case-insensitive matching).
    /// </summary>
    private static readonly Dictionary<string, string[]> CjkFontFileMap = new(StringComparer.OrdinalIgnoreCase)
    {
        // Simplified Chinese
        ["宋体"] = ["simsun.ttc"],
        ["SimSun"] = ["simsun.ttc"],
        ["新宋体"] = ["simsun.ttc"],
        ["NSimSun"] = ["simsun.ttc"],
        ["黑体"] = ["simhei.ttf"],
        ["SimHei"] = ["simhei.ttf"],
        ["微软雅黑"] = ["msyh.ttc"],
        ["Microsoft YaHei"] = ["msyh.ttc"],
        ["楷体"] = ["simkai.ttf"],
        ["KaiTi"] = ["simkai.ttf"],
        ["楷体_GB2312"] = ["simkai.ttf"],
        ["KaiTi_GB2312"] = ["simkai.ttf"],
        ["仿宋"] = ["simfang.ttf"],
        ["FangSong"] = ["simfang.ttf"],
        ["仿宋_GB2312"] = ["simfang.ttf"],
        ["FangSong_GB2312"] = ["simfang.ttf"],
        ["等线"] = ["Deng.ttf", "Dengl.ttf"],
        ["DengXian"] = ["Deng.ttf", "Dengl.ttf"],
        ["华文中宋"] = ["STZHONGS.TTF"],
        ["STZhongsong"] = ["STZHONGS.TTF"],
        ["华文宋体"] = ["STSONG.TTF"],
        ["STSong"] = ["STSONG.TTF"],
        ["华文楷体"] = ["STKAITI.TTF"],
        ["STKaiti"] = ["STKAITI.TTF"],
        ["华文仿宋"] = ["STFANGSO.TTF"],
        ["STFangsong"] = ["STFANGSO.TTF"],
        // Traditional Chinese
        ["微軟正黑體"] = ["msjh.ttc"],
        ["Microsoft JhengHei"] = ["msjh.ttc"],
        ["細明體"] = ["mingliu.ttc"],
        ["MingLiU"] = ["mingliu.ttc"],
        ["新細明體"] = ["mingliu.ttc"],
        ["PMingLiU"] = ["mingliu.ttc"],
        // Japanese
        ["ＭＳ 明朝"] = ["msmincho.ttc"],
        ["MS Mincho"] = ["msmincho.ttc"],
        ["ＭＳ ゴシック"] = ["msgothic.ttc"],
        ["MS Gothic"] = ["msgothic.ttc"],
        ["游明朝"] = ["YuMincho.ttf"],
        ["Yu Mincho"] = ["YuMincho.ttf"],
        ["游ゴシック"] = ["YuGothR.ttc", "YuGothic.ttf"],
        ["Yu Gothic"] = ["YuGothR.ttc", "YuGothic.ttf"],
        ["MS UI Gothic"] = ["msgothic.ttc"],
        // Korean
        ["맑은 고딕"] = ["malgun.ttf"],
        ["Malgun Gothic"] = ["malgun.ttf"],
        ["바탕"] = ["batang.ttc"],
        ["Batang"] = ["batang.ttc"],
    };

    /// <summary>
    /// Maps common Latin / non-CJK font names to their Windows font file names.
    /// Used to dynamically load fonts referenced by DOCX runs.
    /// </summary>
    private static readonly Dictionary<string, string[]> LatinFontFileMap = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Times New Roman"] = ["times.ttf"],
        ["Calibri"] = ["calibri.ttf"],
        ["Calibri Bold"] = ["calibrib.ttf"],
        ["Cambria"] = ["cambria.ttc"],
        ["Courier New"] = ["cour.ttf"],
        ["Verdana"] = ["verdana.ttf"],
        ["Georgia"] = ["georgia.ttf"],
        ["Trebuchet MS"] = ["trebuc.ttf"],
        ["Tahoma"] = ["tahoma.ttf"],
        ["Garamond"] = ["GARA.TTF"],
        ["Book Antiqua"] = ["BKANT.TTF"],
        ["Palatino Linotype"] = ["pala.ttf"],
        ["Century"] = ["CENTUR.TTF", "CENTURY.TTF"],
        ["Liberation Serif"] = ["LiberationSerif-Regular.ttf"],
        ["Liberation Sans"] = ["LiberationSans-Regular.ttf"],
    };

    /// <summary>
    /// Reorders the font candidate list to prioritize the document's preferred CJK font.
    /// Moves matching font file(s) to the front of the list.
    /// </summary>
    private static void PrioritizePreferredCjkFont(List<string> candidatePaths, string preferredFontName)
    {
        if (!CjkFontFileMap.TryGetValue(preferredFontName, out var preferredFiles))
            return;

        // Find matching candidates and move them to the front
        for (var fi = 0; fi < preferredFiles.Length; fi++)
        {
            var preferred = preferredFiles[fi];
            for (var i = 0; i < candidatePaths.Count; i++)
            {
                var fileName = Path.GetFileName(candidatePaths[i]);
                if (string.Equals(fileName, preferred, StringComparison.OrdinalIgnoreCase))
                {
                    // Move to front
                    var path = candidatePaths[i];
                    candidatePaths.RemoveAt(i);
                    candidatePaths.Insert(0, path);
                    return; // first match is enough
                }
            }
        }

        // Font not in candidate list: try to find it on the system and insert at front
        if (OperatingSystem.IsWindows())
        {
            var fontDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
            foreach (var preferred in preferredFiles)
            {
                var p = Path.Combine(fontDir, preferred);
                if (File.Exists(p))
                {
                    candidatePaths.Insert(0, p);
                    return;
                }
            }
        }
    }

    /// <summary>
    /// Adds font file paths for preferred font names that are not already
    /// covered by the candidate list.  Checks both CjkFontFileMap and
    /// LatinFontFileMap to resolve font names to system font files.
    /// </summary>
    private static void AddPreferredFontCandidates(List<string> candidatePaths, IEnumerable<string> preferredFontNames)
    {
        if (!OperatingSystem.IsWindows()) return; // Linux/macOS handled separately

        var fontDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        var existingFiles = new HashSet<string>(candidatePaths.Select(p => Path.GetFileName(p)), StringComparer.OrdinalIgnoreCase);

        foreach (var fontName in preferredFontNames)
        {
            string[]? files = null;
            if (!CjkFontFileMap.TryGetValue(fontName, out files))
                LatinFontFileMap.TryGetValue(fontName, out files);
            if (files == null) continue;

            foreach (var file in files)
            {
                if (existingFiles.Contains(file)) continue;
                var p = Path.Combine(fontDir, file);
                if (File.Exists(p))
                {
                    candidatePaths.Add(p);
                    existingFiles.Add(file);
                }
            }
        }
    }

    /// <summary>
    /// Enumerates Unicode code points from a .NET string, properly handling surrogate pairs.
    /// </summary>
    private static IEnumerable<int> EnumerateCodePoints(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                yield return char.ConvertToUtf32(text[i], text[i + 1]);
                i++; // skip low surrogate
            }
            else
            {
                yield return text[i];
            }
        }
    }

    /// <summary>
    /// Loads a TrueType/TTC font file. For TTC collections, extracts the first font.
    /// </summary>
    private static byte[] LoadTtfFont(string path)
    {
        var raw = File.ReadAllBytes(path);
        return LoadTtfFontFromBytes(raw);
    }

    /// <summary>
    /// Processes raw TrueType/TTC font bytes. For TTC collections, extracts the first font.
    /// </summary>
    private static byte[] LoadTtfFontFromBytes(byte[] raw)
    {
        // TTC files start with "ttcf"
        if (raw.Length > 12 && raw[0] == 't' && raw[1] == 't' && raw[2] == 'c' && raw[3] == 'f')
        {
            // TTC header: tag(4) + majorVersion(2) + minorVersion(2) + numFonts(4)
            // then offsets[numFonts], each 4 bytes
            var numFonts = ReadU32(raw, 8);
            if (numFonts == 0) return raw;
            var offset0 = (int)ReadU32(raw, 12);

            // Extract just the first font by finding its table directory size
            // and collecting all referenced table data
            return ExtractTtfFromTtc(raw, offset0);
        }
        return raw;
    }

    private static byte[] ExtractTtfFromTtc(byte[] ttc, int fontOffset)
    {
        // Read the offset table at fontOffset
        var numTables = ReadU16(ttc, fontOffset + 4);
        // Build list of tables: tag(4) + checksum(4) + offset(4) + length(4) = 16 each
        var headerSize = 12 + numTables * 16;
        var tables = new List<(string tag, uint checksum, uint offset, uint length)>();
        for (var i = 0; i < numTables; i++)
        {
            var entryOff = fontOffset + 12 + i * 16;
            var tag = Encoding.ASCII.GetString(ttc, entryOff, 4);
            var cs = ReadU32(ttc, entryOff + 4);
            var off = ReadU32(ttc, entryOff + 8);
            var len = ReadU32(ttc, entryOff + 12);
            tables.Add((tag, cs, off, len));
        }

        // Build a standalone TTF
        using var ms = new MemoryStream();
        // Offset table
        ms.Write(ttc, fontOffset, 12);

        // We'll write table directory first with placeholder offsets, then table data
        var dirStart = ms.Position;
        // Write placeholder directory entries
        for (var i = 0; i < numTables; i++)
            ms.Write(new byte[16]);

        // Write each table's data, recording new offsets
        var newOffsets = new uint[numTables];
        for (var i = 0; i < numTables; i++)
        {
            var (tag, checksum, offset, length) = tables[i];
            // Align to 4 bytes
            while (ms.Position % 4 != 0) ms.WriteByte(0);
            newOffsets[i] = (uint)ms.Position;
            ms.Write(ttc, (int)offset, (int)length);
        }

        // Go back and fill in the directory
        var result = ms.ToArray();
        for (var i = 0; i < numTables; i++)
        {
            var entryOff = (int)dirStart + i * 16;
            var (tag, checksum, _, length) = tables[i];
            Array.Copy(Encoding.ASCII.GetBytes(tag), 0, result, entryOff, 4);
            WriteU32(result, entryOff + 4, checksum);
            WriteU32(result, entryOff + 8, newOffsets[i]);
            WriteU32(result, entryOff + 12, length);
        }

        return result;
    }

    /// <summary>
    /// Subsets a TrueType font by rebuilding its glyph data with only the needed outlines.
    /// Glyph IDs remain stable because the loca table retains an entry for every glyph.
    /// </summary>
    private static byte[] SubsetTtfFont(byte[] ttf, HashSet<ushort> neededGlyphs)
    {
        var (glyfOff, glyfLen) = FindTable(ttf, "glyf");
        var (locaOff, locaLen) = FindTable(ttf, "loca");
        var (headOff, _) = FindTable(ttf, "head");
        var (maxpOff, _) = FindTable(ttf, "maxp");

        if (glyfOff == 0 || locaOff == 0 || headOff == 0 || maxpOff == 0)
            return ttf; // Can't subset without required tables

        var numGlyphs = ReadU16(ttf, (int)maxpOff + 4);
        var indexToLocFormat = ReadU16(ttf, (int)headOff + 50); // 0=short, 1=long
        var isLong = indexToLocFormat == 1;

        // Read loca offsets
        var offsets = new uint[numGlyphs + 1];
        for (var i = 0; i <= numGlyphs; i++)
        {
            offsets[i] = isLong
                ? ReadU32(ttf, (int)locaOff + i * 4)
                : (uint)(ReadU16(ttf, (int)locaOff + i * 2) * 2);
        }

        // Recursively collect component glyph IDs referenced by composite glyphs.
        // Without this, fonts that build CJK characters from stroke components
        // (e.g. kaiu.ttf / DFKai-SB) would have their components zeroed out,
        // causing the composite glyphs to render as blank.
        var allNeeded = new HashSet<ushort>(neededGlyphs);
        var queue = new Queue<ushort>(neededGlyphs);
        while (queue.Count > 0)
        {
            var gid = queue.Dequeue();
            if (gid >= numGlyphs) continue;
            var glyphStart = (int)(glyfOff + offsets[gid]);
            var glyphEnd = (int)(glyfOff + offsets[gid + 1]);
            if (glyphEnd - glyphStart < 12 || glyphStart < 0 || glyphEnd > ttf.Length)
                continue;
            var numberOfContours = (short)ReadU16(ttf, glyphStart);
            if (numberOfContours >= 0) continue; // simple glyph

            // Composite glyph — walk component records
            var ptr = glyphStart + 10; // skip glyph header (numberOfContours + bbox)
            const ushort ARG_1_AND_2_ARE_WORDS = 0x0001;
            const ushort WE_HAVE_A_SCALE = 0x0008;
            const ushort MORE_COMPONENTS = 0x0020;
            const ushort WE_HAVE_AN_XY_SCALE = 0x0040;
            const ushort WE_HAVE_A_TWO_BY_TWO = 0x0080;
            while (ptr + 4 <= ttf.Length)
            {
                var flags = ReadU16(ttf, ptr);
                var compGid = ReadU16(ttf, ptr + 2);
                ptr += 4;
                if ((flags & ARG_1_AND_2_ARE_WORDS) != 0) ptr += 4; else ptr += 2;
                if ((flags & WE_HAVE_A_SCALE) != 0) ptr += 2;
                else if ((flags & WE_HAVE_AN_XY_SCALE) != 0) ptr += 4;
                else if ((flags & WE_HAVE_A_TWO_BY_TWO) != 0) ptr += 8;

                if (compGid < numGlyphs && allNeeded.Add(compGid))
                    queue.Enqueue(compGid);

                if ((flags & MORE_COMPONENTS) == 0) break;
            }
        }

        using var compactGlyf = new MemoryStream();
        var compactOffsets = new uint[numGlyphs + 1];
        for (ushort gid = 0; gid < numGlyphs; gid++)
        {
            compactOffsets[gid] = (uint)compactGlyf.Position;
            if (allNeeded.Contains(gid))
            {
                var glyphStart = (int)(glyfOff + offsets[gid]);
                var glyphLength = (int)(offsets[gid + 1] - offsets[gid]);
                if (glyphLength > 0 && glyphStart >= 0 && glyphStart + glyphLength <= ttf.Length)
                    compactGlyf.Write(ttf, glyphStart, glyphLength);
            }

            if (!isLong && compactGlyf.Position % 2 != 0)
                compactGlyf.WriteByte(0);
        }
        compactOffsets[numGlyphs] = (uint)compactGlyf.Position;

        var useLongLoca = isLong || compactGlyf.Length > ushort.MaxValue * 2L;
        var compactLoca = new byte[(numGlyphs + 1) * (useLongLoca ? 4 : 2)];
        for (var gid = 0; gid <= numGlyphs; gid++)
        {
            if (useLongLoca)
                WriteU32(compactLoca, gid * 4, compactOffsets[gid]);
            else
                WriteU16(compactLoca, gid * 2, (ushort)(compactOffsets[gid] / 2));
        }

        var replacementTables = new Dictionary<string, byte[]>(StringComparer.Ordinal)
        {
            ["glyf"] = compactGlyf.ToArray(),
            ["loca"] = compactLoca,
        };
        var compactHead = new byte[FindTable(ttf, "head").length];
        Buffer.BlockCopy(ttf, (int)headOff, compactHead, 0, compactHead.Length);
        WriteU32(compactHead, 8, 0);
        WriteU16(compactHead, 50, (ushort)(useLongLoca ? 1 : 0));
        replacementTables["head"] = compactHead;

        return RebuildTtfTables(ttf, replacementTables);
    }

    private static byte[] RebuildTtfTables(byte[] ttf, IReadOnlyDictionary<string, byte[]> replacementTables)
    {
        var sourceTableCount = ReadU16(ttf, 4);
        var tables = new List<(string Tag, int Offset, int Length)>();
        var bitmapTableTags = new HashSet<string>(StringComparer.Ordinal)
        {
            "EBDT", "EBLC", "EBSC", "CBDT", "CBLC", "sbix",
        };
        for (var i = 0; i < sourceTableCount; i++)
        {
            var entryOffset = 12 + i * 16;
            var tag = Encoding.ASCII.GetString(ttf, entryOffset, 4);
            if (bitmapTableTags.Contains(tag))
                continue;
            tables.Add((tag, (int)ReadU32(ttf, entryOffset + 8), (int)ReadU32(ttf, entryOffset + 12)));
        }

        var numTables = tables.Count;
        using var stream = new MemoryStream();
        stream.Write(new byte[12 + numTables * 16]);
        var buffer = stream.GetBuffer();
        Buffer.BlockCopy(ttf, 0, buffer, 0, 4);
        WriteU16(buffer, 4, (ushort)numTables);
        var maxPowerOfTwo = 1;
        var entrySelector = 0;
        while (maxPowerOfTwo * 2 <= numTables)
        {
            maxPowerOfTwo *= 2;
            entrySelector++;
        }
        var searchRange = maxPowerOfTwo * 16;
        WriteU16(buffer, 6, (ushort)searchRange);
        WriteU16(buffer, 8, (ushort)entrySelector);
        WriteU16(buffer, 10, (ushort)(numTables * 16 - searchRange));

        var tableOffsets = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < numTables; i++)
        {
            var entryOffset = 12 + i * 16;
            var (tag, sourceOffset, sourceLength) = tables[i];
            if (sourceOffset < 0 || sourceLength < 0 || sourceOffset + sourceLength > ttf.Length)
                return ttf;

            while (stream.Position % 4 != 0)
                stream.WriteByte(0);

            var data = replacementTables.TryGetValue(tag, out var replacement)
                ? replacement
                : ttf.AsSpan(sourceOffset, sourceLength).ToArray();
            var tableOffset = (int)stream.Position;
            tableOffsets[tag] = tableOffset;
            stream.Write(data);

            buffer = stream.GetBuffer();
            Buffer.BlockCopy(Encoding.ASCII.GetBytes(tag), 0, buffer, entryOffset, 4);
            WriteU32(buffer, entryOffset + 4, CalculateTtfChecksum(data));
            WriteU32(buffer, entryOffset + 8, (uint)tableOffset);
            WriteU32(buffer, entryOffset + 12, (uint)data.Length);
        }

        var result = stream.ToArray();
        if (tableOffsets.TryGetValue("head", out var rebuiltHeadOffset))
        {
            WriteU32(result, rebuiltHeadOffset + 8, 0);
            WriteU32(result, rebuiltHeadOffset + 8, unchecked(0xB1B0AFBAu - CalculateTtfChecksum(result)));
        }

        return result;
    }

    private static uint CalculateTtfChecksum(ReadOnlySpan<byte> data)
    {
        uint checksum = 0;
        for (var i = 0; i < data.Length; i += 4)
        {
            uint value = 0;
            for (var j = 0; j < 4; j++)
                value = (value << 8) | (i + j < data.Length ? data[i + j] : 0u);
            checksum = unchecked(checksum + value);
        }
        return checksum;
    }

    // ── TrueType table parsing ─────────────────────────────────────────

    private static (uint offset, uint length) FindTable(byte[] ttf, string tag)
    {
        var numTables = ReadU16(ttf, 4);
        for (var i = 0; i < numTables; i++)
        {
            var entryOff = 12 + i * 16;
            if (entryOff + 16 > ttf.Length) break;
            var t = Encoding.ASCII.GetString(ttf, entryOff, 4);
            if (t == tag)
                return (ReadU32(ttf, entryOff + 8), ReadU32(ttf, entryOff + 12));
        }
        return (0, 0);
    }

    /// <summary>
    /// Reads the font family name (nameID=1) from the TTF 'name' table.
    /// Prefers Windows platform (platformID=3) with Unicode BMP (encodingID=1).
    /// Falls back to Mac Roman (platformID=1).
    /// </summary>
    private static string? ReadFontFamilyName(byte[] ttf)
    {
        var (off, len) = FindTable(ttf, "name");
        if (off == 0 || len == 0) return null;

        var tableOff = (int)off;
        // Format 0/1 header: UInt16 format, UInt16 count, UInt16 stringOffset
        if (tableOff + 6 > ttf.Length) return null;
        var count = ReadU16(ttf, tableOff + 2);
        var stringOffset = tableOff + ReadU16(ttf, tableOff + 4);

        string? windowsName = null;
        string? macName = null;

        for (var i = 0; i < count; i++)
        {
            var recOff = tableOff + 6 + i * 12;
            if (recOff + 12 > ttf.Length) break;

            var platformId = ReadU16(ttf, recOff);
            var encodingId = ReadU16(ttf, recOff + 2);
            var nameId = ReadU16(ttf, recOff + 6);
            var length = ReadU16(ttf, recOff + 8);
            var offset = ReadU16(ttf, recOff + 10);

            if (nameId != 1) continue; // nameID 1 = Font Family name

            var strOff = stringOffset + (int)offset;
            if (strOff + length > ttf.Length) continue;

            if (platformId == 3 && encodingId == 1) // Windows Unicode BMP
            {
                windowsName = Encoding.BigEndianUnicode.GetString(ttf, strOff, length);
            }
            else if (platformId == 1 && encodingId == 0 && macName == null) // Mac Roman
            {
                macName = Encoding.ASCII.GetString(ttf, strOff, length);
            }
        }

        var result = windowsName ?? macName;
        return string.IsNullOrWhiteSpace(result) ? null : result;
    }

    /// <summary>
    /// Parses the cmap table to build a Unicode codepoint → glyph ID mapping.
    /// Prefers format 12 (full Unicode including non-BMP) over format 4 (BMP only).
    /// </summary>
    private static Dictionary<int, ushort> ParseCmapTable(byte[] ttf)
    {
        var map = new Dictionary<int, ushort>();
        var (tableOff, tableLen) = FindTable(ttf, "cmap");
        if (tableOff == 0) return map;

        var off = (int)tableOff;
        var numSubtables = ReadU16(ttf, off + 2);

        // Pass 1: Prefer format 12 subtables (full Unicode including non-BMP emoji).
        // Check platform 3 encoding 10 first, then platform 0 encoding ≥3.
        for (var i = 0; i < numSubtables; i++)
        {
            var stOff = off + 4 + i * 8;
            var platformId = ReadU16(ttf, stOff);
            var encodingId = ReadU16(ttf, stOff + 2);
            var subtableOffset = off + (int)ReadU32(ttf, stOff + 4);

            bool isFullUnicode = (platformId == 3 && encodingId == 10)
                              || (platformId == 0 && encodingId >= 3);
            if (!isFullUnicode) continue;

            var format = ReadU16(ttf, subtableOffset);
            if (format == 12)
            {
                ParseCmapFormat12(ttf, subtableOffset, map);
                if (map.Count > 0) return map;
            }
        }

        // Pass 2: Fall back to format 4 / format 12 in BMP subtables
        for (var i = 0; i < numSubtables; i++)
        {
            var stOff = off + 4 + i * 8;
            var platformId = ReadU16(ttf, stOff);
            var encodingId = ReadU16(ttf, stOff + 2);
            var subtableOffset = off + (int)ReadU32(ttf, stOff + 4);

            bool isUnicodeBmp = (platformId == 3 && encodingId == 1)
                             || (platformId == 0 && encodingId <= 4);
            if (!isUnicodeBmp) continue;

            var format = ReadU16(ttf, subtableOffset);
            if (format == 4)
            {
                ParseCmapFormat4(ttf, subtableOffset, map);
                if (map.Count > 0) return map;
            }
            else if (format == 12)
            {
                ParseCmapFormat12(ttf, subtableOffset, map);
                if (map.Count > 0) return map;
            }
        }

        // Pass 3: Symbol-encoded fonts (e.g. Wingdings, Symbol) only expose a
        // (platformId=3, encodingId=0) subtable mapping codepoints in the U+F000
        // private-use range. Without this pass these fonts load with an empty
        // cmap and their glyphs (e.g. Wingdings F0D8 = ➢ outlined arrowhead) are
        // unreachable, forcing fallback to heavier Segoe UI Symbol U+27A2.
        for (var i = 0; i < numSubtables; i++)
        {
            var stOff = off + 4 + i * 8;
            var platformId = ReadU16(ttf, stOff);
            var encodingId = ReadU16(ttf, stOff + 2);
            var subtableOffset = off + (int)ReadU32(ttf, stOff + 4);

            if (!(platformId == 3 && encodingId == 0)) continue;

            var format = ReadU16(ttf, subtableOffset);
            if (format == 4)
            {
                ParseCmapFormat4(ttf, subtableOffset, map);
                if (map.Count > 0)
                {
                    AddSymbolFontUnicodeAliases(map);
                    return map;
                }
            }
        }

        return map;
    }

    /// <summary>
    /// For Wingdings/Symbol fonts whose glyphs live in the U+F020-F0FE private
    /// use area, also expose the standard Unicode equivalents (e.g. U+27A2 ➢
    /// for Wingdings F0D8) so DOCX numbering bullets remapped to Unicode in
    /// MapBulletChar still resolve to the correct glyph in this font.
    /// </summary>
    private static void AddSymbolFontUnicodeAliases(Dictionary<int, ushort> map)
    {
        // Wingdings PUA → Unicode equivalents used by MapBulletChar in DocxReader
        (int pua, int unicode)[] aliases =
        {
            (0xF0D8, 0x27A2), // ➢ right arrowhead
            (0xF0A7, 0x25AA), // ▪ small black square
            (0xF0A8, 0x25CB), // ○ white circle
            (0xF076, 0x2756), // ❖ black diamond minus white X
            (0xF0FC, 0x2714), // ✔ check mark
            (0xF0FB, 0x2718), // ✘ cross mark
            (0xF0E8, 0x25BA), // ► right-pointing triangle
            (0xF0D2, 0x27A4), // ➤ right arrowhead (filled)
            (0xF0B7, 0x2022), // • bullet (Symbol font)
        };
        foreach (var (pua, unicode) in aliases)
        {
            if (map.TryGetValue(pua, out var gid) && !map.ContainsKey(unicode))
                map[unicode] = gid;
        }
    }

    private static void ParseCmapFormat4(byte[] ttf, int off, Dictionary<int, ushort> map)
    {
        var segCount = ReadU16(ttf, off + 6) / 2;
        var endCodeOff = off + 14;
        var startCodeOff = endCodeOff + segCount * 2 + 2; // +2 for reservedPad
        var idDeltaOff = startCodeOff + segCount * 2;
        var idRangeOff = idDeltaOff + segCount * 2;

        for (var seg = 0; seg < segCount; seg++)
        {
            var endCode = ReadU16(ttf, endCodeOff + seg * 2);
            var startCode = ReadU16(ttf, startCodeOff + seg * 2);
            var idDelta = (short)ReadU16(ttf, idDeltaOff + seg * 2);
            var idRangeOffset = ReadU16(ttf, idRangeOff + seg * 2);

            if (startCode == 0xFFFF) break;

            for (var c = startCode; c <= endCode; c++)
            {
                ushort gid;
                if (idRangeOffset == 0)
                {
                    gid = (ushort)((c + idDelta) & 0xFFFF);
                }
                else
                {
                    var glyphOff = idRangeOff + seg * 2 + idRangeOffset + (c - startCode) * 2;
                    if (glyphOff + 1 >= ttf.Length) continue;
                    gid = ReadU16(ttf, glyphOff);
                    if (gid != 0) gid = (ushort)((gid + idDelta) & 0xFFFF);
                }
                if (gid != 0) map[c] = gid;
            }
        }
    }

    private static void ParseCmapFormat12(byte[] ttf, int off, Dictionary<int, ushort> map)
    {
        var nGroups = (int)ReadU32(ttf, off + 12);
        var groupOff = off + 16;
        for (var i = 0; i < nGroups; i++)
        {
            var startCode = ReadU32(ttf, groupOff + i * 12);
            var endCode = ReadU32(ttf, groupOff + i * 12 + 4);
            var startGlyph = ReadU32(ttf, groupOff + i * 12 + 8);
            // Support non-BMP code points (e.g. emoji at U+1Fxxx) up to 0x10FFFF
            for (uint c = startCode; c <= endCode && c <= 0x10FFFF; c++)
            {
                var gid = (ushort)((startGlyph + (c - startCode)) & 0xFFFF);
                if (gid != 0) map[(int)c] = gid;
            }
        }
    }

    /// <summary>
    /// Parses the 'hmtx' table to extract glyph advance widths.
    /// Returns (advances indexed by glyph id, unitsPerEm).
    /// </summary>
    private static (ushort[] advances, int unitsPerEm) ParseHmtxWidths(byte[] ttf)
    {
        // head table for unitsPerEm
        var (headOff, _) = FindTable(ttf, "head");
        var upm = headOff > 0 ? ReadU16(ttf, (int)headOff + 18) : 1000;

        // hhea table for numOfLongHorMetrics
        var (hheaOff, _) = FindTable(ttf, "hhea");
        var numHMetrics = hheaOff > 0 ? ReadU16(ttf, (int)hheaOff + 34) : 0;

        // maxp table for numGlyphs
        var (maxpOff, _) = FindTable(ttf, "maxp");
        var numGlyphs = maxpOff > 0 ? ReadU16(ttf, (int)maxpOff + 4) : numHMetrics;

        // hmtx table
        var (hmtxOff, hmtxLen) = FindTable(ttf, "hmtx");
        var advances = new ushort[numGlyphs];
        if (hmtxOff > 0)
        {
            var off = (int)hmtxOff;
            ushort lastWidth = 0;
            for (var i = 0; i < numHMetrics && off + 3 < ttf.Length; i++)
            {
                lastWidth = ReadU16(ttf, off);
                advances[i] = lastWidth;
                off += 4; // advanceWidth(2) + lsb(2)
            }
            // Remaining glyphs share the last advance width
            for (var i = numHMetrics; i < numGlyphs; i++)
                advances[i] = lastWidth;
        }
        return (advances, upm);
    }

    /// <summary>
    /// Parses font metrics from head, OS/2, and hhea tables.
    /// </summary>
    private static (int ascent, int descent, int capHeight, int[] bbox) ParseFontMetrics(byte[] ttf)
    {
        var (headOff, _) = FindTable(ttf, "head");
        int[] bbox = [-166, -225, 1000, 931];
        if (headOff > 0)
        {
            bbox = [
                (short)ReadU16(ttf, (int)headOff + 36),
                (short)ReadU16(ttf, (int)headOff + 38),
                (short)ReadU16(ttf, (int)headOff + 40),
                (short)ReadU16(ttf, (int)headOff + 42),
            ];
        }

        var (os2Off, os2Len) = FindTable(ttf, "OS/2");
        if (os2Off > 0)
        {
            var asc = (short)ReadU16(ttf, (int)os2Off + 68);   // sTypoAscender
            var desc = (short)ReadU16(ttf, (int)os2Off + 70);  // sTypoDescender
            var capH = os2Len >= 90 ? (short)ReadU16(ttf, (int)os2Off + 88) : asc; // sCapHeight
            return (asc, desc, capH, bbox);
        }

        // Fallback to hhea
        var (hheaOff, _) = FindTable(ttf, "hhea");
        if (hheaOff > 0)
        {
            var asc = (short)ReadU16(ttf, (int)hheaOff + 4);
            var desc = (short)ReadU16(ttf, (int)hheaOff + 6);
            return (asc, desc, asc, bbox);
        }

        return (718, -207, 718, bbox);
    }

    /// <summary>
    /// Builds the /W (widths) array for the CID font, covering only the Unicode chars used.
    /// Format: [cid1 [w1] cid2 [w2] ...] with widths in 1/1000 em units.
    /// </summary>
    private static string BuildWArray(SortedSet<int> unicodeChars, Dictionary<int, ushort> cmap, ushort[] advances, int upm, Dictionary<int, int>? cpToCid = null)
    {
        var sb = new StringBuilder();
        sb.Append('[');
        foreach (var cp in unicodeChars)
        {
            var cid = cpToCid != null && cpToCid.TryGetValue(cp, out var mapped) ? mapped : cp;
            if (cp == 0x2009)
            {
                // THIN SPACE: force quarter-em width regardless of font's native advance
                sb.Append($"{cid} [250] ");
            }
            else if (cmap.TryGetValue(cp, out var gid) && gid < advances.Length)
            {
                var w = (int)(advances[gid] * 1000L / upm);
                sb.Append($"{cid} [{w}] ");
            }
        }
        sb.Append(']');
        return sb.ToString();
    }

    /// <summary>
    /// Builds a compressed CIDToGIDMap for the specific code points used in this font.
    /// Maps CID → glyph ID; BMP chars use identity CID, non-BMP use PUA CID slots.
    /// </summary>
    private static byte[] BuildCidToGidMap(SortedSet<int> codePoints, Dictionary<int, ushort> cmap, Dictionary<int, int>? cpToCid = null)
    {
        // The map is 65536 entries × 2 bytes = 131072 bytes uncompressed
        var raw = new byte[65536 * 2];
        foreach (var cp in codePoints)
        {
            if (!cmap.TryGetValue(cp, out var gid)) continue;
            var cid = cpToCid != null && cpToCid.TryGetValue(cp, out var mapped) ? mapped : cp;
            if (cid >= 0 && cid < 65536)
            {
                raw[cid * 2] = (byte)(gid >> 8);
                raw[cid * 2 + 1] = (byte)(gid & 0xFF);
            }
        }

        return CompressToZlib(raw);
    }

    // ── Binary read/write helpers ──────────────────────────────────────

    private static ushort ReadU16(byte[] data, int offset)
    {
        return (ushort)((data[offset] << 8) | data[offset + 1]);
    }

    private static uint ReadU32(byte[] data, int offset)
    {
        return ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16)
             | ((uint)data[offset + 2] << 8) | data[offset + 3];
    }

    private static void WriteU16(byte[] data, int offset, ushort value)
    {
        data[offset] = (byte)(value >> 8);
        data[offset + 1] = (byte)(value & 0xFF);
    }

    private static void WriteU32(byte[] data, int offset, uint value)
    {
        data[offset] = (byte)(value >> 24);
        data[offset + 1] = (byte)(value >> 16);
        data[offset + 2] = (byte)(value >> 8);
        data[offset + 3] = (byte)(value & 0xFF);
    }
}

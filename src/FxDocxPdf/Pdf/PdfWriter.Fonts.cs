// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    private void WriteRaw(string text)
    {
        var bytes = System.Text.Encoding.Latin1.GetBytes(text);
        WriteBytes(bytes);
    }

    private void WriteBytes(byte[] bytes)
    {
        _stream.Write(bytes, 0, bytes.Length);
        _position += bytes.Length;
    }

    private static int FindPreferredFontIndex(
        List<(byte[] ttf, Dictionary<int, ushort> cmap, ushort[] advances, int upm, int asc, int desc, int capH, int[] bbox, string name)> loadedFonts,
        string preferredFontName)
    {
        if (UsesLegacySimplifiedChineseFallback(preferredFontName))
        {
            var officeFallback = NormalizeFontName("MS UI Gothic");
            for (var i = 0; i < loadedFonts.Count; i++)
                if (NormalizeFontName(loadedFonts[i].name) == officeFallback)
                    return i;
        }

        var preferred = NormalizeFontName(preferredFontName);
        if (string.IsNullOrEmpty(preferred)) return -1;

        // Pass 1: exact match (highest priority)
        for (var i = 0; i < loadedFonts.Count; i++)
        {
            var candidate = NormalizeFontName(loadedFonts[i].name);
            if (candidate == preferred)
                return i;
        }

        // Pass 2: prefer the regular family face before variants such as Display.
        for (var i = 0; i < loadedFonts.Count; i++)
        {
            var candidate = NormalizeFontName(loadedFonts[i].name);
            if (candidate == preferred + "regular" || candidate == preferred + "normal")
                return i;
        }

        // Pass 3: partial/contains match or alias match
        for (var i = 0; i < loadedFonts.Count; i++)
        {
            var candidate = NormalizeFontName(loadedFonts[i].name);
            if (candidate.Contains(preferred, StringComparison.Ordinal))
                return i;

            if (IsFontAliasMatch(preferred, candidate))
                return i;
        }

        return -1;
    }

    private static bool UsesLegacySimplifiedChineseFallback(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return false;

        return fontName.Contains("方正小标宋", StringComparison.Ordinal)
            || fontName.Contains("FZXiaoBiaoSong", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("仿宋_GB2312", StringComparison.Ordinal)
            || fontName.Contains("FangSong_GB2312", StringComparison.OrdinalIgnoreCase);
    }

    private static string NormalizeFontName(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return string.Empty;

        // Normalize common localized CJK family names to canonical aliases used by
        // Windows font files so preferred DOCX run fonts can be matched reliably.
        if (name.Contains("新細明體", StringComparison.Ordinal)
            || name.Contains("新细明体", StringComparison.Ordinal)
            || name.Contains("pmingliu", StringComparison.OrdinalIgnoreCase))
            return "pmingliu";
        if (name.Contains("細明體", StringComparison.Ordinal)
            || name.Contains("细明体", StringComparison.Ordinal)
            || name.Contains("mingliu", StringComparison.OrdinalIgnoreCase))
            return "mingliu";
        if (name.Contains("標楷體", StringComparison.Ordinal)
            || name.Contains("标楷体", StringComparison.Ordinal)
            || name.Contains("dfkai", StringComparison.OrdinalIgnoreCase)
            || name.Contains("biaukai", StringComparison.OrdinalIgnoreCase))
            return "dfkai";
        if (name.Contains("微軟正黑體", StringComparison.Ordinal)
            || name.Contains("微软正黑体", StringComparison.Ordinal)
            || name.Contains("microsoft jhenghei", StringComparison.OrdinalIgnoreCase)
            || name.Contains("jhenghei", StringComparison.OrdinalIgnoreCase))
            return "microsoftjhenghei";
        if (name.Contains("微軟雅黑", StringComparison.Ordinal)
            || name.Contains("微软雅黑", StringComparison.Ordinal)
            || name.Contains("microsoft yahei", StringComparison.OrdinalIgnoreCase)
            || name.Contains("yahei", StringComparison.OrdinalIgnoreCase))
            return "microsoftyahei";
        if (name.Contains("黑体", StringComparison.Ordinal)
            || name.Contains("simhei", StringComparison.OrdinalIgnoreCase))
            return "simhei";
        if (name.Contains("宋体", StringComparison.Ordinal)
            || name.Contains("simsun", StringComparison.OrdinalIgnoreCase))
            return "simsun";
        if (name.Contains("华文楷体", StringComparison.Ordinal)
            || name.Contains("華文楷體", StringComparison.Ordinal)
            || name.Contains("stkaiti", StringComparison.OrdinalIgnoreCase))
            return "stkaiti";
        if (name.Contains("楷体", StringComparison.Ordinal)
            || name.Contains("楷體", StringComparison.Ordinal)
            || name.Contains("kaiti", StringComparison.OrdinalIgnoreCase)
            || name.Contains("simkai", StringComparison.OrdinalIgnoreCase))
            return "kaiti";
        if (name.Contains("仿宋", StringComparison.Ordinal)
            || name.Contains("fangsong", StringComparison.OrdinalIgnoreCase)
            || name.Contains("simfang", StringComparison.OrdinalIgnoreCase))
            return "fangsong";

        var sb = new StringBuilder(name.Length);
        foreach (var ch in name)
            if (char.IsLetterOrDigit(ch))
                sb.Append(char.ToLowerInvariant(ch));
        return sb.ToString();
    }

    private static bool IsFontAliasMatch(string preferred, string candidate)
    {
        // MingLiU / PMingLiU aliases (Traditional Chinese serif)
        if (preferred.Contains("mingliu", StringComparison.Ordinal) || preferred.Contains("pmingliu", StringComparison.Ordinal))
            return candidate.Contains("mingliu", StringComparison.Ordinal)
                || candidate.Contains("pmingliu", StringComparison.Ordinal);

        // DFKai-SB / BiauKai aliases (Traditional Chinese standard Kai font)
        if (preferred.Contains("dfkai", StringComparison.Ordinal) || preferred.Contains("biaukai", StringComparison.Ordinal))
            return candidate.Contains("kaiu", StringComparison.Ordinal)
                || candidate.Contains("dfkai", StringComparison.Ordinal)
                || candidate.Contains("bkai", StringComparison.Ordinal);

        // Microsoft YaHei aliases
        if (preferred.Contains("microsoftyahei", StringComparison.Ordinal) || preferred.Contains("yahei", StringComparison.Ordinal))
            return candidate.Contains("msyh", StringComparison.Ordinal)
                || candidate.Contains("yahei", StringComparison.Ordinal);

        // Microsoft JhengHei aliases
        if (preferred.Contains("microsoftjhenghei", StringComparison.Ordinal) || preferred.Contains("jhenghei", StringComparison.Ordinal))
            return candidate.Contains("msjh", StringComparison.Ordinal)
                || candidate.Contains("jhenghei", StringComparison.Ordinal);

        return false;
    }

    // ── System font discovery ──────────────────────────────────────────

    /// <summary>
    /// Returns a list of candidate system font paths, ordered by priority.
    /// Multiple fonts are needed to cover different scripts (CJK, Korean, Arabic, emoji).
    /// </summary>
    private static List<string> FindSystemFontCandidates()
    {
        var results = new List<string>();

        if (OperatingSystem.IsWindows())
        {
            var fontDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
            // Priority order: CJK first, then Korean, Arabic-capable, emoji, symbols
            string[] candidates = [
                "kaiu.ttf",       // DFKai-SB / BiauKai (Traditional Chinese)
                "bkai00mp.ttf",   // BiauKai fallback on some Windows installs
                "Dengl.ttf",      // Thin Simplified Chinese fallback for legacy Office fonts
                "mingliu.ttc",    // MingLiU / PMingLiU (Traditional Chinese serif)
                "pmingliu.ttc",   // PMingLiU on some Windows installs
                "msjh.ttc",       // Microsoft JhengHei (Traditional Chinese)
                "msyh.ttc",       // Microsoft YaHei (CJK + Japanese)
                "malgun.ttf",     // Malgun Gothic (Korean)
                "segoeui.ttf",    // Segoe UI (Arabic, Hebrew, Thai, etc.)
                "seguiemj.ttf",   // Segoe UI Emoji
                "cambria.ttc",    // Cambria + Cambria Math (mathematical symbols)
                "seguisym.ttf",   // Segoe UI Symbol
                "simsun.ttc",     // SimSun (CJK fallback)
                "simhei.ttf",     // SimHei (CJK fallback)
                "arial.ttf",      // Arial (broad Latin + some scripts)
                "msgothic.ttc",   // MS Gothic (Japanese fallback)
            ];
            foreach (var name in candidates)
            {
                var p = Path.Combine(fontDir, name);
                if (File.Exists(p)) results.Add(p);
            }
        }
        else if (OperatingSystem.IsMacOS())
        {
            var fontDir = "/System/Library/Fonts";
            string[] candidates = [
                "PingFang.ttc",
                "AppleSDGothicNeo.ttc",
                "STHeiti Medium.ttc",
                "Hiragino Sans GB.ttc",
                "Apple Color Emoji.ttc",
            ];
            foreach (var name in candidates)
            {
                var p = Path.Combine(fontDir, name);
                if (File.Exists(p)) results.Add(p);
            }
        }
        else // Linux and others
        {
            string[] searchDirs = [
                "/usr/share/fonts/truetype/noto",
                "/usr/share/fonts/truetype/wqy",
                "/usr/share/fonts/opentype/noto",
                "/usr/share/fonts/noto-cjk",
                "/usr/share/fonts/google-noto-cjk",
                "/usr/share/fonts/truetype",
                "/usr/share/fonts",
            ];
            string[] names = [
                "NotoSansCJKsc-Regular.ttf",
                "NotoSansCJK-Regular.ttc",
                "NotoSansSC-Regular.otf",
                "NotoColorEmoji.ttf",
                "wqy-microhei.ttc",
                "DroidSansFallbackFull.ttf",
            ];
            foreach (var dir in searchDirs)
                if (Directory.Exists(dir))
                    foreach (var name in names)
                    {
                        var p = Path.Combine(dir, name);
                        if (File.Exists(p) && !results.Contains(p))
                            results.Add(p);
                    }
        }

        return results;
    }

    /// <summary>
    /// Common Latin fonts that are adequately substituted by the built-in Helvetica/Times
    /// Type1 fonts.  These are intentionally excluded from the Type0 system-font-embedding
    /// path so that text using these fonts stays in WinAnsi encoding (direct ASCII in the
    /// PDF content stream), which is important for tests that inspect raw PDF bytes.
    /// Non-standard specialty fonts such as "Franklin Gothic Medium" are NOT in this set
    /// and therefore trigger proper system-font embedding.
    /// </summary>
    private static readonly HashSet<string> _latinFontSubstitutes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "Calibri", "Calibri Light", "Calibri Body",
        "Consolas", "Corbel", "Candara", "Constantia",
        "Arial", "Arial Narrow", "Arial Black",
        // NOTE: "Times New Roman" is intentionally NOT listed here. PdfWriter has only the
        // built-in Helvetica family of Type1 fonts (no built-in Times); listing TNR here
        // would route serif body text through Helvetica, producing visibly sans-serif PDFs.
        // Keep TNR on the system-font embedding path so a real Times TTF is embedded.
        "Verdana", "Tahoma", "Trebuchet MS",
        "Georgia", "Garamond", "Book Antiqua",
        "Courier New",
        "Helvetica", "Helvetica Neue",
        "Segoe UI", "Segoe UI Light", "Segoe UI Semibold",
    };

    private static bool ShouldEmbedPreferredFont(PdfTextBlock block)
    {
        if (string.IsNullOrWhiteSpace(block.PreferredFontName))
            return false;

        return !_latinFontSubstitutes.Contains(block.PreferredFontName)
            || (block.Bold && string.Equals(block.PreferredFontName, "Calibri", StringComparison.OrdinalIgnoreCase));
    }
}

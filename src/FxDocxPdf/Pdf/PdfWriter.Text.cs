// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    /// <summary>
    /// Measures text width using an embedded font's actual glyph advance widths.
    /// Returns the width in points for the given font size, excluding Tc/Tw contributions.
    /// </summary>
    private static double MeasureEmbeddedFontWidth(string text, float fontSize, EmbeddedFontInfo ef)
    {
        double total = 0;
        foreach (var ch in text)
        {
            int cp = ch;
            if (cp == 0x2009) { total += ef.Upm / 4.0; continue; } // THIN SPACE: quarter-em
            if (ef.Cmap.TryGetValue(cp, out var gid) && gid < ef.GlyphAdvances.Length)
                total += ef.GlyphAdvances[gid];
            else
                total += ef.Upm / 2; // fallback: half em
        }
        return total * fontSize / ef.Upm;
    }

    /// <summary>
    /// Measures the natural rendering width of text in Helvetica at the given font size.
    /// Uses the standard Helvetica character width table.
    /// </summary>
    private static double MeasureTextWidth(string text, float fontSize, float charSpacing = 0, bool bold = false)
    {
        double total = 0;
        foreach (var ch in text)
        {
            var w = bold ? HelveticaBoldCharWidth(ch) : HelveticaCharWidth(ch);
            total += w;
        }
        var result = total * fontSize / 1000.0;
        // Tc adds charSpacing points per character (except after the last)
        if (charSpacing != 0 && text.Length > 1)
            result += charSpacing * (text.Length - 1);
        return result;
    }

    /// <summary>
    /// Measures the natural rendering width of text using the actual embedded font metrics.
    /// Returns -1 if the font cannot measure all characters (caller should fall back to Helvetica).
    /// </summary>
    private static double MeasureEmbeddedFontWidth(string text, float fontSize, float charSpacing, EmbeddedFontInfo font)
    {
        double total = 0;
        foreach (var ch in text)
        {
            if (ch == '\u2009') { total += font.Upm / 4.0; continue; } // THIN SPACE: quarter-em
            if (!font.Cmap.TryGetValue(ch, out var gid))
                return -1; // character not in font
            var advance = gid < font.GlyphAdvances.Length ? font.GlyphAdvances[gid] : 0;
            total += advance;
        }
        var result = total * fontSize / font.Upm;
        if (charSpacing != 0 && text.Length > 1)
            result += charSpacing * (text.Length - 1);
        return result;
    }

    /// <summary>Returns Helvetica (regular) character width in 1/1000 em units.</summary>
    private static int HelveticaCharWidth(char ch) => ch switch
    {
        ' ' => 278, '!' => 278, '"' => 355, '#' => 556, '$' => 556, '%' => 889,
        '&' => 667, '\'' => 191, '(' => 333, ')' => 333, '*' => 389, '+' => 584,
        ',' => 278, '-' => 333, '.' => 278, '/' => 278,
        >= '0' and <= '9' => 556,
        ':' => 278, ';' => 278, '<' => 584, '=' => 584, '>' => 584, '?' => 556,
        '@' => 1015,
        'A' => 667, 'B' => 667, 'C' => 722, 'D' => 722, 'E' => 667, 'F' => 611,
        'G' => 778, 'H' => 722, 'I' => 278, 'J' => 500, 'K' => 667, 'L' => 556,
        'M' => 833, 'N' => 722, 'O' => 778, 'P' => 667, 'Q' => 778, 'R' => 722,
        'S' => 667, 'T' => 611, 'U' => 722, 'V' => 667, 'W' => 944, 'X' => 667,
        'Y' => 667, 'Z' => 611,
        '[' => 278, '\\' => 278, ']' => 278, '^' => 469, '_' => 556, '`' => 333,
        'a' => 556, 'b' => 556, 'c' => 500, 'd' => 556, 'e' => 556, 'f' => 278,
        'g' => 556, 'h' => 556, 'i' => 222, 'j' => 222, 'k' => 500, 'l' => 222,
        'm' => 833, 'n' => 556, 'o' => 556, 'p' => 556, 'q' => 556, 'r' => 333,
        's' => 500, 't' => 278, 'u' => 556, 'v' => 500, 'w' => 722, 'x' => 500,
        'y' => 500, 'z' => 500,
        '{' => 334, '|' => 260, '}' => 334, '~' => 584,
        '\u2009' => 250, // THIN SPACE: quarter-em for autoSpaceDE
        _ => IsFullWidthCharPdf(ch) ? 1000 : 556
    };

    /// <summary>Returns Helvetica-Bold character width in 1/1000 em units.</summary>
    internal static int HelveticaBoldCharWidth(char ch) => ch switch
    {
        ' ' => 278, '!' => 333, '"' => 474, '#' => 556, '$' => 556, '%' => 889,
        '&' => 722, '\'' => 238, '(' => 333, ')' => 333, '*' => 389, '+' => 584,
        ',' => 278, '-' => 333, '.' => 278, '/' => 278,
        >= '0' and <= '9' => 556,
        ':' => 333, ';' => 333, '<' => 584, '=' => 584, '>' => 584, '?' => 611,
        '@' => 975,
        'A' => 722, 'B' => 722, 'C' => 722, 'D' => 722, 'E' => 667, 'F' => 611,
        'G' => 778, 'H' => 722, 'I' => 278, 'J' => 556, 'K' => 722, 'L' => 611,
        'M' => 833, 'N' => 722, 'O' => 778, 'P' => 667, 'Q' => 778, 'R' => 722,
        'S' => 667, 'T' => 611, 'U' => 722, 'V' => 667, 'W' => 944, 'X' => 667,
        'Y' => 667, 'Z' => 611,
        '[' => 333, '\\' => 278, ']' => 333, '^' => 584, '_' => 556, '`' => 333,
        'a' => 556, 'b' => 611, 'c' => 556, 'd' => 611, 'e' => 556, 'f' => 333,
        'g' => 611, 'h' => 611, 'i' => 278, 'j' => 278, 'k' => 556, 'l' => 278,
        'm' => 889, 'n' => 611, 'o' => 611, 'p' => 611, 'q' => 611, 'r' => 389,
        's' => 556, 't' => 333, 'u' => 611, 'v' => 556, 'w' => 778, 'x' => 556,
        'y' => 556, 'z' => 500,
        '{' => 389, '|' => 280, '}' => 389, '~' => 584,
        '\u2009' => 250, // THIN SPACE: quarter-em for autoSpaceDE
        _ => IsFullWidthCharPdf(ch) ? 1000 : 556
    };

    /// <summary>
    /// Returns true for CJK and fullwidth characters that occupy ~1em width.
    /// </summary>
    private static bool IsFullWidthCharPdf(char c)
    {
        return (c >= 0x1100 && c <= 0x115F)  // Hangul Jamo
            || (c >= 0x2E80 && c <= 0x9FFF)  // CJK
            || (c >= 0xAC00 && c <= 0xD7AF)  // Hangul Syllables
            || (c >= 0xF900 && c <= 0xFAFF)  // CJK Compat
            || (c >= 0xFE30 && c <= 0xFE4F)  // CJK Compat Forms
            || (c >= 0xFF01 && c <= 0xFF60)  // Fullwidth Forms
            || (c >= 0xFFE0 && c <= 0xFFE6); // Fullwidth Signs
    }

    // CJK punctuation with ink occupying the LEFT half of the glyph box and
    // empty space on the RIGHT side. When followed by a left-empty punct,
    // Word's compressPunctuation rule collapses the empty halves so the
    // right-empty punct's advance is reduced to half-width.
    private static bool IsRightEmptyCjkPunct(int cp) =>
        cp == 0x3001 // 、 ideographic comma
        || cp == 0x3002 // 。 ideographic full stop
        || cp == 0xFF0C // ， fullwidth comma
        || cp == 0xFF0E // ． fullwidth full stop
        || cp == 0xFF1A // ： fullwidth colon
        || cp == 0xFF1B // ； fullwidth semicolon
        || cp == 0xFF01 // ！ fullwidth exclamation
        || cp == 0xFF1F // ？ fullwidth question
        || cp == 0xFF09 // ） fullwidth right paren
        || cp == 0xFF3D // ］ fullwidth right bracket
        || cp == 0xFF5D // ｝ fullwidth right brace
        || cp == 0x300D // 」
        || cp == 0x300F // 』
        || cp == 0x3011 // 】
        || cp == 0x3015 // 〕
        || cp == 0x3017 // 〗
        || cp == 0x3019 // 〙
        || cp == 0x301B // 〛
        || cp == 0x3009 // 〉
        || cp == 0x300B // 》
        ;

    // CJK punctuation with ink occupying the RIGHT half of the glyph box
    // (i.e., empty space on the LEFT side). When preceded by a right-empty
    // punct, the pair compresses.
    private static bool IsLeftEmptyCjkPunct(int cp) =>
        cp == 0xFF08 // （
        || cp == 0xFF3B // ［
        || cp == 0xFF5B // ｛
        || cp == 0x300C // 「
        || cp == 0x300E // 『
        || cp == 0x3010 // 【
        || cp == 0x3014 // 〔
        || cp == 0x3016 // 〖
        || cp == 0x3018 // 〘
        || cp == 0x301A // 〚
        || cp == 0x3008 // 〈
        || cp == 0x300A // 《
        ;

    /// <summary>
    /// Implements Word's compressPunctuation rule: when a right-empty CJK
    /// punctuation (e.g. 。 ， 、) is immediately followed by a left-empty
    /// CJK punctuation (e.g. （ 「), the empty halves overlap. Reduce the
    /// preceding punctuation's advance to half-width by emitting positive
    /// TJ kerning of 500 (units of 1/1000 em).
    /// </summary>
    private static int CjkPunctCompressKerning(int curCp, int nextCp)
    {
        if (IsRightEmptyCjkPunct(curCp) && IsLeftEmptyCjkPunct(nextCp))
            return 500;
        return 0;
    }

    /// <summary>
    /// Returns true if a code point is in a common emoji range, used to prefer
    /// the dedicated emoji font over CJK fonts that have placeholder glyphs.
    /// </summary>
    private static bool IsEmojiRange(int cp)
    {
        return cp >= 0x1F000                          // Supplemental Symbols, Emoticons, etc.
            || (cp >= 0x2600 && cp <= 0x26FF)         // Miscellaneous Symbols (☀ ★ ☎)
            // Note: U+2700–U+27BF (Dingbats, e.g. ➢ ➤ ✓ ✗) is intentionally excluded.
            // Word/Wingdings bullets like ➢ are mapped into this range and look best
            // rendered with a plain text font (Cambria/Times) rather than the emoji
            // font, which would produce stylised 3D-filled glyphs that don't match
            // the reference document's outlined arrow appearance.
            || (cp >= 0x2300 && cp <= 0x23FF)         // Misc Technical (⌚ etc.)
            || (cp >= 0x2B50 && cp <= 0x2B55)         // Stars, circles
            || (cp >= 0xFE00 && cp <= 0xFE0F);        // Variation Selectors
    }

    /// <summary>
    /// Returns true if a character can be rendered using F1 (Helvetica/WinAnsiEncoding)
    /// directly—either it's in the Latin-1 range (≤0xFF) or it's a known Unicode
    /// character that EscapePdfString can map to a WinAnsiEncoding byte or ASCII
    /// replacement.  Characters returning false need the F2 CID/Unicode font.
    /// </summary>
    private static bool IsWinAnsiHandled(char ch)
    {
        if (ch <= '\xFF') return true;
        return ch is '\u2012' or '\u2013' or '\u2014'      // figure/en/em dash
                  or '\u2018' or '\u2019'                   // smart single quotes
                  or '\u201C' or '\u201D'                   // smart double quotes
                  or '\u2026'                               // ellipsis
                  or '\u2022'                               // bullet
                  or '\u2264' or '\u2265'                   // ≤ ≥
                  or '\u2122'                               // trademark
                  or '\u20AC';                              // euro sign
    }

    /// <summary>
    /// Splits text into segments: (text, isUnicode) where isUnicode=true means
    /// the segment contains characters above U+00FF that need the F2 CID font.
    /// Adjacent characters of the same "class" are grouped together.
    /// </summary>
    private static List<(string text, bool isUnicode)> SplitTextIntoFontSegments(string text)
    {
        var result = new List<(string, bool)>();
        if (string.IsNullOrEmpty(text)) return result;

        var sb = new StringBuilder();
        bool? currentIsUnicode = null;

        foreach (var ch in text)
        {
            var needsUnicode = !IsWinAnsiHandled(ch);
            if (currentIsUnicode == null)
            {
                currentIsUnicode = needsUnicode;
                sb.Append(ch);
            }
            else if (currentIsUnicode == needsUnicode)
            {
                sb.Append(ch);
            }
            else
            {
                result.Add((sb.ToString(), currentIsUnicode.Value));
                sb.Clear();
                sb.Append(ch);
                currentIsUnicode = needsUnicode;
            }
        }

        if (sb.Length > 0)
            result.Add((sb.ToString(), currentIsUnicode!.Value));

        return result;
    }

    /// <summary>
    /// Builds a ToUnicode CMap stream for Identity-H encoded Unicode text.
    /// Maps each Unicode code point to itself (since Identity-H uses Unicode code points as glyph IDs).
    /// </summary>
    private static string BuildToUnicodeCMap(IEnumerable<int> codePoints, Dictionary<int, int>? cpToCid = null)
    {
        var chars = codePoints.ToList();
        var sb = new StringBuilder();
        sb.Append("/CIDInit /ProcSet findresource begin\n");
        sb.Append("12 dict begin\n");
        sb.Append("begincmap\n");
        sb.Append("/CIDSystemInfo\n");
        sb.Append("<< /Registry (Adobe)\n");
        sb.Append("/Ordering (UCS)\n");
        sb.Append("/Supplement 0\n");
        sb.Append(">> def\n");
        sb.Append("/CMapName /Adobe-Identity-UCS def\n");
        sb.Append("/CMapType 2 def\n");
        sb.Append("1 begincodespacerange\n");
        sb.Append("<0000> <FFFF>\n");
        sb.Append("endcodespacerange\n");

        // Write in chunks of 100 (PDF limit per beginbfchar block)
        const int chunkSize = 100;
        for (var offset = 0; offset < chars.Count; offset += chunkSize)
        {
            var chunk = chars.Skip(offset).Take(chunkSize).ToList();
            sb.Append($"{chunk.Count} beginbfchar\n");
            foreach (var cp in chunk)
            {
                var cid = cpToCid != null && cpToCid.TryGetValue(cp, out var mapped) ? mapped : cp;
                if (cp <= 0xFFFF)
                {
                    sb.Append($"<{cid:X4}> <{cp:X4}>\n");
                }
                else
                {
                    // Non-BMP: CID is a PUA value; Unicode target is UTF-16 surrogate pair
                    var hi = 0xD800 + ((cp - 0x10000) >> 10);
                    var lo = 0xDC00 + ((cp - 0x10000) & 0x3FF);
                    sb.Append($"<{cid:X4}> <{hi:X4}{lo:X4}>\n");
                }
            }
            sb.Append("endbfchar\n");
        }

        sb.Append("endcmap\n");
        sb.Append("CMapName currentdict /CMap defineresource pop\n");
        sb.Append("end\nend\n");
        return sb.ToString();
    }

    private static string EscapePdfString(string text)
    {
        // Map Unicode characters to WinAnsiEncoding byte values where possible.
        // Characters in 0x80–0x9F range are correctly decoded by PDF readers
        // when WinAnsiEncoding is declared on the font.
        var normalized = new System.Text.StringBuilder(text.Length);
        foreach (var ch in text)
        {
            normalized.Append(ch switch
            {
                '\u2013' or '\u2012' => (char)0x96,        // en-dash
                '\u2014' => (char)0x97,                     // em-dash
                '\u2018' => (char)0x91,                     // left single quote
                '\u2019' => (char)0x92,                     // right single quote
                '\u201C' => (char)0x93,                     // left double quote
                '\u201D' => (char)0x94,                     // right double quote
                '\u2026' => (char)0x85,                     // ellipsis
                '\u2022' => (char)0x95,                     // bullet
                '\u2020' => (char)0x86,                     // dagger
                '\u2021' => (char)0x87,                     // double dagger
                '\u2030' => (char)0x89,                     // per mille
                '\u0160' => (char)0x8A,                     // S-caron
                '\u0152' => (char)0x8C,                     // OE ligature
                '\u017D' => (char)0x8E,                     // Z-caron
                '\u0161' => (char)0x9A,                     // s-caron
                '\u0153' => (char)0x9C,                     // oe ligature
                '\u017E' => (char)0x9E,                     // z-caron
                '\u0178' => (char)0x9F,                     // Y-diaeresis
                '\u2122' => (char)0x99,                     // trademark
                '\u20AC' => (char)0x80,                     // euro sign
                '\u00A0' => ' ',                            // non-breaking space
                '\u0060' => '\'',                           // backtick → apostrophe
                '\u00B7' => '\u00B7',                       // middle dot (already in WinAnsi)
                '\u00D7' => '\u00D7',                       // multiplication sign (already in WinAnsi)
                '\u00F7' => '\u00F7',                       // division sign (already in WinAnsi)
                '\u2264' => "<=",                           // ≤
                '\u2265' => ">=",                           // ≥
                '\u00B0' => '\u00B0',                       // degree sign (already in WinAnsi)
                '\u00AE' => (char)0xAE,                     // registered trademark (already in WinAnsi)
                '\u00A3' => '\u00A3',                       // pound sign (already in WinAnsi)
                '\u00A5' => '\u00A5',                       // yen sign (already in WinAnsi)
                _ when ch > '\xFF' => "",                   // skip: non-Latin1 chars are handled by F2 font
                _ => ch
            });
        }
        return normalized.ToString()
            .Replace("\\", "\\\\")
            .Replace("(", "\\(")
            .Replace(")", "\\)")
            .Replace("\r", "\\r")
            .Replace("\n", "\\n");
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

internal static partial class DocxToPdfConverter
{
    /// <summary>
    /// Gets character width using the appropriate font metrics for word-wrap layout.
    /// </summary>
    private static int GetWrapCharWidth(char ch, bool useCalibriWidths = true)
    {
        return useCalibriWidths ? GetCalibrCharWidth(ch) : GetHelveticaCharWidth(ch);
    }

    /// <summary>
    /// Resolves {PAGE}, {PAGE:roman}, {PAGE:ROMAN}, {NUMPAGES} placeholders.
    /// </summary>
    private static string ResolvePagePlaceholders(string text, int pageNum, int totalPages)
    {
        if (text.Contains("{PAGE:roman}"))
            text = text.Replace("{PAGE:roman}", ToRoman(pageNum, false));
        else if (text.Contains("{PAGE:ROMAN}"))
            text = text.Replace("{PAGE:ROMAN}", ToRoman(pageNum, true));
        text = text.Replace("{PAGE}", pageNum.ToString());
        text = text.Replace("{NUMPAGES}", totalPages.ToString());
        return text;
    }

    private static string ToRoman(int number, bool uppercase)
    {
        if (number <= 0) return number.ToString();
        var sb = new System.Text.StringBuilder();
        int[] values = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
        string[] symbols = { "m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i" };
        for (int i = 0; i < values.Length; i++)
        {
            while (number >= values[i])
            {
                sb.Append(symbols[i]);
                number -= values[i];
            }
        }
        return uppercase ? sb.ToString().ToUpperInvariant() : sb.ToString();
    }

    /// <summary>
    /// Computes the actual rendered width matching PdfWriter.MeasureTextWidth,
    /// using HelveticaBold metrics for bold text (no Latin fraction reduction).
    /// </summary>
    private static float EstimateRenderedWidth(string text, float fontSize, bool bold, float charSpacing = 0)
    {
        float totalUnits = 0;
        foreach (var ch in text)
            totalUnits += bold ? PdfWriter.HelveticaBoldCharWidth(ch) : GetHelveticaCharWidth(ch);
        var width = fontSize * totalUnits / 1000f;
        if (charSpacing != 0 && text.Length > 1)
            width += charSpacing * (text.Length - 1);
        return width;
    }

    /// <summary>
    /// Estimates text width using override character widths (e.g. Century Gothic).
    /// No Latin‐fraction reduction is applied because the widths already match the actual font.
    /// </summary>
    private static float EstimateOverrideTextWidth(string text, float fontSize, bool bold, float charSpacing)
    {
        var widths = s_overrideWidths!;
        float totalUnits = 0;
        for (int i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            if (char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                totalUnits += 500;
                i++;
                continue;
            }
            if (ch < ' ') continue;
            if (ch == '\u2009') { totalUnits += 250; continue; }
            if (ch >= ' ' && ch <= '~')
                totalUnits += widths[ch - ' '];
            else
                totalUnits += GetHelveticaCharWidth(ch); // CJK / other Unicode fallback
        }
        if (bold) totalUnits *= 1.03f;
        var width = fontSize * totalUnits / 1000f;
        if (charSpacing != 0 && text.Length > 1)
            width += charSpacing * (text.Length - 1);
        return width;
    }

    /// <summary>
    /// Estimates the rendered width of a text string using Helvetica font metrics.
    /// </summary>
    private static float EstimateTextWidth(string text, float fontSize, float charSpacing = 0)
    {
        float totalUnits = 0;
        bool hasCjk = false;
        foreach (var c in text)
            if (c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c)) { hasCjk = true; break; }
        for (int i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            // Handle surrogate pairs as single characters (Mathematical symbols, emoji, etc.)
            if (char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                totalUnits += 500; // approximate width for SMP characters (math symbols etc.)
                i++; // skip low surrogate
            }
            else
            {
                totalUnits += (hasCjk && ch == ' ') ? 500 : GetHelveticaCharWidth(ch);
            }
        }
        var width = fontSize * totalUnits / 1000f;
        if (charSpacing != 0 && text.Length > 1)
            width += charSpacing * (text.Length - 1);
        return width;
    }

    /// <summary>
    /// Estimates text width using Calibri font metrics (for word-wrap layout matching Word/LibreOffice).
    /// </summary>
    private static float EstimateCalibrTextWidth(string text, float fontSize, bool bold = false, float charSpacing = 0)
    {
        float latinUnits = 0;
        float cjkUnits = 0;
        // Tracks the count of letters/digits — these are the characters
        // affected by font kerning (kerning pairs are almost exclusively
        // between letters or letter+digit sequences). Punctuation and spaces
        // carry their own designed advance and are NOT shrunk by the global
        // kerning approximation. This separation matters for serif-in-Calibri
        // (Times) wrap because citation/reference lists are punctuation-heavy
        // and otherwise get their estimated width pulled below Word's measured
        // width.
        int kernableLetterCount = 0;
        // When text contains CJK characters, the PDF renderer uses CJK fonts for the
        // entire text block (including ASCII spaces). CJK fonts render space at 500/1000,
        // not at the Calibri width (226/1000). Detect CJK context to use correct metrics.
        // However, spaces between Latin-only characters should use Calibri width to
        // produce line breaks that match Word/LibreOffice reference output.
        bool hasCjk = false;
        foreach (var c in text)
            if (c >= '\u2E80' && !char.IsHighSurrogate(c) && !char.IsLowSurrogate(c)) { hasCjk = true; break; }
        // For serif runs (Times New Roman etc.) in a Calibri-default document, use
        // Times-Roman ASCII width metrics for the Latin portion. Calibri vs Times
        // ratios vary character-by-character (Times caps/punctuation are noticeably
        // wider than Calibri while Times lowercase is comparable), so a uniform
        // multiplier on Calibri widths cannot match Word's wrap consistently across
        // body paragraphs (lots of lowercase) and citation lines (many uppercase
        // initials, commas, periods, parentheses).
        bool useTimesWidths = s_serifRunInCalibri;
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            // Handle surrogate pairs as single characters
            if (char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                latinUnits += 500; // approximate width for SMP characters
                i++;
                continue;
            }
            var w = useTimesWidths ? GetTimesCharWidth(ch) : GetCalibrCharWidth(ch);
            if (w == 1000 && ch >= '\u2E80') // CJK full-width characters
                cjkUnits += w;
            else if (hasCjk && ch == ' ')
            {
                // Use CJK space width only when adjacent to a CJK/fullwidth character.
                // Spaces between Latin characters use Calibri/Times width for accurate wrapping.
                bool adjCjk = false;
                if (i > 0) { var p = text[i - 1]; adjCjk |= GetCalibrCharWidth(p) == 1000 && p >= '\u2E80'; }
                if (!adjCjk && i + 1 < text.Length) { var n = text[i + 1]; adjCjk |= GetCalibrCharWidth(n) == 1000 && n >= '\u2E80'; }
                if (adjCjk)
                    cjkUnits += 500;
                else
                {
                    latinUnits += w;
                    // space — non-kernable
                }
            }
            else
            {
                latinUnits += w;
                if (useTimesWidths
                    && (ch >= 'A' && ch <= 'Z' || ch >= 'a' && ch <= 'z' || ch >= '0' && ch <= '9'))
                    kernableLetterCount++;
            }
        }
        // Calibri Bold is ~3% wider than Calibri Regular on average.
        // Times New Roman Bold is ~6-8% wider than Times Regular at the same
        // point size; the Times width table above is for Regular weight, so apply
        // a +6% bump for serif-in-Calibri bold (vs +3% for plain Calibri bold).
        if (bold)
        {
            latinUnits *= useTimesWidths ? 1.06f : 1.03f;
        }
        // Approximate kerning/hinting reduction: actual rendered text is ~2.3% narrower
        // than raw glyph-width sum due to font-level kerning pairs and grid fitting.
        // Only apply to Latin characters; CJK fonts have no inter-character kerning.
        // For serif-in-Calibri (Times) path, use a per-letter constant (≈8.8 width
        // units per kernable letter/digit) instead of a flat percentage. Empirically
        // this matches Word's measured Times rendering across both 14pt body
        // narrative (lots of lowercase letters) and 12pt citation lines (lots of
        // punctuation), where a uniform percentage either over- or under-shoots.
        if (useTimesWidths)
            latinUnits -= kernableLetterCount * 8.8f;
        else
            latinUnits *= 0.977f;
        var totalUnits = latinUnits + cjkUnits;
        var width = fontSize * totalUnits / 1000f;
        if (charSpacing != 0 && text.Length > 1)
            width += charSpacing * (text.Length - 1);
        return width;
    }

    private static int GetHelveticaCharWidth(char ch)
    {
        if (ch < ' ') return 0; // control characters (\n, \r, \t, etc.)
        if (ch == '\u2009') return 250; // THIN SPACE: quarter-em for autoSpaceDE
        if (ch >= ' ' && ch <= '~')
            return HelveticaWidths[ch - ' '];
        if (ch >= '\u4E00' && ch <= '\u9FFF'    // CJK Unified Ideographs
            || ch >= '\u3400' && ch <= '\u4DBF'  // CJK Extension A
            || ch >= '\u3000' && ch <= '\u303F'  // CJK Symbols and Punctuation
            || ch >= '\u3040' && ch <= '\u309F'  // Hiragana
            || ch >= '\u30A0' && ch <= '\u30FF'  // Katakana
            || ch >= '\uF900' && ch <= '\uFAFF'  // CJK Compatibility Ideographs
            || ch >= '\uFF00' && ch <= '\uFFEF') // Halfwidth and Fullwidth Forms
            return 1000;
        return 500; // fallback for other Unicode chars
    }

    private static int GetCalibrCharWidth(char ch)
    {
        if (ch < ' ') return 0;
        if (ch >= ' ' && ch <= '~')
            return CalibrWidths[ch - ' '];
        if (ch >= '\u4E00' && ch <= '\u9FFF'
            || ch >= '\u3400' && ch <= '\u4DBF'
            || ch >= '\u3000' && ch <= '\u303F'
            || ch >= '\u3040' && ch <= '\u309F'
            || ch >= '\u30A0' && ch <= '\u30FF'
            || ch >= '\uF900' && ch <= '\uFAFF'
            || ch >= '\uFF00' && ch <= '\uFFEF')
            return 1000;
        return (int)(GetHelveticaCharWidth(ch) * CalibriWidthScale);
    }

    /// <summary>
    /// CJK kinsoku: characters that must not start a line (closing/trailing punctuation).
    /// </summary>
    private static bool IsNoStartChar(char ch) =>
        ch is '\u3001' or '\u3002'   // 、。
            or '\uFF0C' or '\uFF0E'  // ，．
            or '\uFF01' or '\uFF1F'  // ！？
            or '\uFF1B' or '\uFF1A'  // ；：
            or '\uFF09' or '\u3009'  // ）〉
            or '\u300B' or '\u300D'  // 》」
            or '\u300F' or '\u3011'  // 』】
            or '\uFF3D' or '\uFF5D'; // ］｝

    /// <summary>
    /// CJK kinsoku: characters that must not end a line (opening/leading punctuation).
    /// These characters are pushed to the next line so the opening bracket stays
    /// attached to the text it introduces.
    /// </summary>
    private static bool IsNoEndChar(char ch) =>
        ch is '\uFF08' or '\u3008'   // （〈
            or '\u300A' or '\u300C'  // 《「
            or '\u300E' or '\u3010'  // 『【
            or '\uFF3B' or '\uFF5B'  // ［｛
            or '\u3014';             // 〔

    /// <summary>
    /// Inserts a space between Latin-script words and CJK characters to approximate
    /// Word/LibreOffice inter-script spacing, but avoids aggressive insertion for
    /// short labels and pure numeric tokens (e.g. "A期", "500字").
    /// When <paramref name="autoSpaceDE"/> is true (OOXML default), inserts spaces
    /// between Latin words and CJK characters (e.g. "如PECVD" → "如 PECVD").
    /// When <paramref name="autoSpaceDN"/> is true (OOXML default), also inserts
    /// spaces between digit sequences and CJK ideographs (e.g. "2025年" → "2025 年").
    /// NOTE: paragraph-level <c>w:autoSpaceDE</c>/<c>w:autoSpaceDN</c>=0 is intentionally
    /// ignored. Modern Word (compatibilityMode 15) renders the inter-script gap regardless
    /// — the visual balancing is driven by document-level compat flags such as
    /// <c>balanceSingleByteDoubleByteWidth</c> and <c>useFELayout</c>, which are present
    /// in virtually every Word-authored docx and override the paragraph-level "off" flag.
    /// </summary>
    private static string AddInterScriptSpacing(string text, bool autoSpaceDE = true, bool autoSpaceDN = true)
    {
        if (string.IsNullOrEmpty(text) || text.Length < 2) return text;
        // Always apply inter-script spacing to mirror Word's modern rendering. The
        // paragraph-level flags are kept in the API for back-compat / future use but
        // do not gate the visual gap.
        var sb = new System.Text.StringBuilder(text.Length + 8);
        sb.Append(text[0]);
        for (var i = 1; i < text.Length; i++)
        {
            if (ShouldInsertInterScriptSpace(text, i))
            {
                // Use THIN SPACE so the inter-script gap is not treated as a word
                // boundary by WordWrap (Split(' ')) and is not expanded by justify
                // word spacing.  Word's autoSpaceDE is visual spacing only – it does
                // NOT create a line-break opportunity.
                sb.Append('\u2009');
            }
            else if (ShouldInsertDigitCjkSpace(text, i))
            {
                sb.Append('\u2009'); // THIN SPACE: ~1/4 em, not expanded by justified word spacing
            }
            sb.Append(text[i]);
        }
        return sb.ToString();
    }

    private static bool IsLatinOrDigit(char c) => c is >= '0' and <= '9' or >= 'A' and <= 'Z' or >= 'a' and <= 'z';
    private static bool IsLatinLetter(char c) => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z';
    private static bool IsCjkIdeograph(char c) => c is >= '\u4E00' and <= '\u9FFF' or >= '\u3400' and <= '\u4DBF';
    private static bool IsAsciiDigit(char c) => c is >= '0' and <= '9';

    /// <summary>
    /// Returns true when a space should be inserted at <paramref name="boundaryIndex"/>
    /// to implement OOXML autoSpaceDN (digit↔CJK ideograph spacing).
    /// Word inserts spacing in both directions: digit→CJK (e.g. "2025年" → "2025 年")
    /// and CJK→digit (e.g. "共20" → "共 20"). Decimal sequences (e.g. "1.2") are
    /// treated as a single numeric token so "1.2倍" → "1.2 倍" and "给1.2" → "给 1.2".
    /// </summary>
    private static bool ShouldInsertDigitCjkSpace(string text, int boundaryIndex)
    {
        if (boundaryIndex <= 0 || boundaryIndex >= text.Length) return false;
        var left = text[boundaryIndex - 1];
        var right = text[boundaryIndex];
        // digit→CJK or CJK→digit
        if (IsAsciiDigit(left) && IsCjkIdeograph(right)) return true;
        if (IsCjkIdeograph(left) && IsAsciiDigit(right)) return true;
        // Allow decimal point inside a numeric token: CJK→'.'→digit (e.g. "给.1" - rare),
        // and digit→'.'→CJK is handled by treating '.' as part of the number elsewhere.
        // For "1.2倍": boundary at 倍 has left='2' (digit) → handled above.
        // For "给1.2倍": boundary at '1' has left='给' (CJK), right='1' (digit) → handled.
        return false;
    }

    private static bool ShouldInsertInterScriptSpace(string text, int boundaryIndex)
    {
        // boundaryIndex points to the right-side character; left is boundaryIndex - 1.
        if (boundaryIndex <= 0 || boundaryIndex >= text.Length) return false;

        var left = text[boundaryIndex - 1];
        var right = text[boundaryIndex];
        var hasBoundary = (IsLatinOrDigit(left) && IsCjkIdeograph(right))
            || (IsCjkIdeograph(left) && IsLatinOrDigit(right));
        if (!hasBoundary) return false;

        var leftLatinLen = IsLatinOrDigit(left)
            ? CountContiguousLatinOrDigitLeft(text, boundaryIndex - 1)
            : 0;
        var rightLatinLen = IsLatinOrDigit(right)
            ? CountContiguousLatinOrDigitRight(text, boundaryIndex)
            : 0;

        // Only insert around actual Latin words, not one-letter labels.
        if (leftLatinLen < 2 && rightLatinLen < 2)
            return false;

        // Keep numeric+CJK compact to avoid "500 字"-style over-spacing.
        if (leftLatinLen > 0 && IsAsciiDigitsOnly(text, boundaryIndex - leftLatinLen, leftLatinLen))
            return false;
        if (rightLatinLen > 0 && IsAsciiDigitsOnly(text, boundaryIndex, rightLatinLen))
            return false;

        // At least one side should be a letter token.
        var leftHasLetter = leftLatinLen > 0 && ContainsAsciiLetter(text, boundaryIndex - leftLatinLen, leftLatinLen);
        var rightHasLetter = rightLatinLen > 0 && ContainsAsciiLetter(text, boundaryIndex, rightLatinLen);
        return leftHasLetter || rightHasLetter;
    }

    /// <summary>
    /// Cross-run analogue of <see cref="ShouldInsertInterScriptSpace"/>+<see cref="ShouldInsertDigitCjkSpace"/>:
    /// returns true when a Latin/digit↔CJK transition spans two runs and a thin-space
    /// gap should therefore be inserted at the boundary. Used by the multi-format
    /// renderer for left/justified paragraphs (centered/right paths use a 0.5em
    /// half-CJK gap instead).
    /// </summary>
    private static bool NeedInterRunInterScriptSpace(string prevText, string nextText)
    {
        if (string.IsNullOrEmpty(prevText) || string.IsNullOrEmpty(nextText)) return false;
        var left = prevText[^1];
        var right = nextText[0];
        // digit↔CJK: always insert (matches autoSpaceDN within-run behavior).
        if (IsAsciiDigit(left) && IsCjkIdeograph(right)) return true;
        if (IsCjkIdeograph(left) && IsAsciiDigit(right)) return true;
        // Latin letter↔CJK: defer to the existing letter-token rule.
        return NeedInterRunScriptGap(prevText, nextText);
    }

    /// <summary>
    /// Checks whether a CJK half-width space gap should be inserted between two
    /// consecutive runs at a Latin↔CJK script boundary. Mirrors the conditions
    /// in <see cref="ShouldInsertInterScriptSpace"/> but operates across runs.
    /// </summary>
    private static bool NeedInterRunScriptGap(string prevText, string nextText)
    {
        if (string.IsNullOrEmpty(prevText) || string.IsNullOrEmpty(nextText)) return false;
        var left = prevText[^1];
        var right = nextText[0];
        var hasBoundary = (IsLatinOrDigit(left) && IsCjkIdeograph(right))
            || (IsCjkIdeograph(left) && IsLatinOrDigit(right));
        if (!hasBoundary) return false;

        if (IsLatinOrDigit(left))
        {
            var len = CountContiguousLatinOrDigitLeft(prevText, prevText.Length - 1);
            if (len < 2) return false;
            if (IsAsciiDigitsOnly(prevText, prevText.Length - len, len)) return false;
            if (!ContainsAsciiLetter(prevText, prevText.Length - len, len)) return false;
        }
        if (IsLatinOrDigit(right))
        {
            var len = CountContiguousLatinOrDigitRight(nextText, 0);
            if (len < 2) return false;
            if (IsAsciiDigitsOnly(nextText, 0, len)) return false;
            if (!ContainsAsciiLetter(nextText, 0, len)) return false;
        }
        return true;
    }

    private static int CountContiguousLatinOrDigitLeft(string text, int start)
    {
        var count = 0;
        for (var i = start; i >= 0 && IsLatinOrDigit(text[i]); i--)
            count++;
        return count;
    }

    private static int CountContiguousLatinOrDigitRight(string text, int start)
    {
        var count = 0;
        for (var i = start; i < text.Length && IsLatinOrDigit(text[i]); i++)
            count++;
        return count;
    }

    private static bool IsAsciiDigitsOnly(string text, int start, int length)
    {
        for (var i = start; i < start + length; i++)
            if (text[i] < '0' || text[i] > '9')
                return false;
        return true;
    }

    private static bool ContainsAsciiLetter(string text, int start, int length)
    {
        for (var i = start; i < start + length; i++)
            if (IsLatinLetter(text[i]))
                return true;
        return false;
    }

    // Helvetica character widths for ASCII 32..126 (in thousandths of a unit)
    private static readonly int[] HelveticaWidths =
    [
        278, // ' ' (32)
        278, // !
        355, // "
        556, // #
        556, // $
        889, // %
        667, // &
        191, // '
        333, // (
        333, // )
        389, // *
        584, // +
        278, // ,
        333, // -
        278, // .
        278, // /
        556, 556, 556, 556, 556, 556, 556, 556, 556, 556, // 0-9
        278, // :
        278, // ;
        584, // <
        584, // =
        584, // >
        556, // ?
        1015, // @
        667, 667, 722, 722, 667, 611, 778, 722, 278, // A-I
        500, 667, 556, 833, 722, 778, 667, 778, 722, 667, // J-S
        611, 722, 667, 944, 667, 667, 611, // T-Z
        278, // [
        278, // backslash
        278, // ]
        469, // ^
        556, // _
        333, // `
        556, 556, 500, 556, 556, 278, 556, 556, 222, // a-i
        222, 500, 222, 833, 556, 556, 556, 556, 333, 500, // j-s
        278, 556, 500, 722, 500, 500, 500, // t-z
        334, // {
        260, // |
        334, // }
        584, // ~
    ];

    // Times-Roman (Times New Roman Regular) character widths for ASCII 32..126
    // (in thousandths of a unit). Sourced from Adobe Type 1 Times-Roman AFM —
    // matches Times New Roman TTF advance widths within ~1 unit. Used by
    // EstimateCalibrTextWidth when a serif run lives inside a Calibri-default
    // document so wrap decisions reflect Times glyph advances (Times caps and
    // punctuation are noticeably wider than Calibri while Times lowercase is
    // comparable).
    private static readonly int[] TimesRomanWidths =
    [
        250, 333, 408, 500, 500, 833, 778, 180, 333, 333, // ' ' to )
        500, 564, 250, 333, 250, 278,                     // * to /
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, // 0-9
        278, 278, 564, 564, 564, 444, 921,                // : to @
        722, 667, 667, 722, 611, 556, 722, 722, 333,      // A-I
        389, 722, 611, 889, 722, 722, 556, 722, 667, 556, // J-S
        611, 722, 722, 944, 722, 722, 611,                // T-Z
        333, 278, 333, 469, 500, 333,                     // [ to `
        444, 500, 444, 500, 444, 333, 500, 500, 278,      // a-i
        278, 500, 278, 778, 500, 500, 500, 500, 333, 389, // j-s
        278, 500, 500, 722, 500, 500, 444,                // t-z
        480, 200, 480, 541,                               // { to ~
    ];

    private static int GetTimesCharWidth(char ch)
    {
        if (ch < ' ') return 0;
        if (ch == '\u2009') return 250; // THIN SPACE: quarter-em
        if (ch >= ' ' && ch <= '~')
            return TimesRomanWidths[ch - ' '];
        if (ch >= '\u4E00' && ch <= '\u9FFF'
            || ch >= '\u3400' && ch <= '\u4DBF'
            || ch >= '\u3000' && ch <= '\u303F'
            || ch >= '\u3040' && ch <= '\u309F'
            || ch >= '\u30A0' && ch <= '\u30FF'
            || ch >= '\uF900' && ch <= '\uFAFF'
            || ch >= '\uFF00' && ch <= '\uFFEF')
            return 1000;
        // For non-ASCII Latin punctuation (curly quotes, en/em dash, etc.), fall
        // back to Calibri widths — Times TTF advances for these are close enough
        // and we already maintain a Calibri table for the full BMP fallback.
        return GetCalibrCharWidth(ch);
    }

    // Calibri Regular character widths for ASCII 32..126 (in thousandths of a unit)
    // Extracted from Calibri.ttf (UPM=2048, scaled to 1000 units)
    private static readonly int[] CalibrWidths =
    [
        226, 326, 401, 498, 507, 715, 682, 221, 303, 303, // ' ' to )
        498, 498, 250, 306, 252, 386, // * to /
        507, 507, 507, 507, 507, 507, 507, 507, 507, 507, // 0-9
        268, 268, 498, 498, 498, 463, 894, // : to @
        579, 544, 533, 615, 488, 459, 631, 623, 252, // A-I
        319, 520, 420, 855, 646, 662, 517, 673, 543, 459, // J-S
        487, 642, 567, 890, 519, 487, 468, // T-Z
        307, 386, 307, 498, 498, 291, // [ to `
        479, 525, 423, 525, 498, 305, 471, 525, 229, // a-i
        239, 455, 229, 799, 525, 527, 525, 525, 349, 391, // j-s
        335, 525, 452, 715, 433, 453, 395, // t-z
        314, 460, 314, 498, // { to ~
    ];

    // Century Gothic character widths for ASCII 32..126 (in thousandths of a unit)
    // Extracted from CenturyGothic.ttf via Windows GDI ABC widths (UPM=2048, scaled to 1000 units)
    private static readonly int[] CenturyGothicWidths =
    [
        277, 295, 309, 720, 554, 775, 757, 198, 369, 369, // ' ' to )
        425, 606, 277, 332, 277, 437, // * to /
        554, 554, 554, 554, 554, 554, 554, 554, 554, 554, // 0-9
        277, 277, 606, 606, 606, 591, 867, // : to @
        740, 574, 813, 744, 536, 485, 872, 683, 226, // A-I
        482, 591, 462, 919, 740, 869, 592, 871, 607, 498, // J-S
        426, 655, 702, 960, 609, 592, 480, // T-Z
        351, 605, 351, 672, 500, 378, // [ to `
        683, 682, 647, 685, 650, 314, 673, 610, 200, // a-i
        203, 502, 200, 938, 610, 655, 682, 682, 301, 388, // j-s
        339, 608, 554, 831, 480, 536, 425, // t-z
        351, 672, 351, 606, // { to ~
    ];

    // Montserrat SemiBold character widths for ASCII 32..126 (in thousandths of a unit)
    // Montserrat is a geometric sans-serif (Google Font) that is wider than Helvetica,
    // especially in SemiBold/Bold weights.  These values approximate the actual glyph
    // advance widths, enabling accurate word wrapping for Montserrat-based documents.
    private static readonly int[] MontserratWidths =
    [
        260, 292, 458, 630, 610, 833, 730, 242, 330, 330, // ' ' to )
        471, 630, 260, 385, 260, 381, // * to /
        620, 620, 620, 620, 620, 620, 620, 620, 620, 620, // 0-9
        260, 260, 630, 630, 630, 535, 948, // : to @
        666, 666, 672, 730, 600, 572, 730, 747, 284, // A-I
        462, 646, 552, 887, 747, 757, 642, 757, 653, 586, // J-S
        576, 727, 642, 947, 608, 590, 581, // T-Z
        330, 381, 330, 530, 490, 365, // [ to `
        586, 631, 534, 631, 588, 340, 611, 618, 259, // a-i
        259, 557, 270, 930, 618, 622, 631, 631, 394, 494, // j-s
        377, 618, 532, 800, 520, 532, 506, // t-z
        366, 284, 366, 630, // { to ~
    ];

    private static bool IsCenturyGothicLikeFont(string? fontName) =>
        !string.IsNullOrEmpty(fontName)
        && fontName.Contains("Century Gothic", StringComparison.OrdinalIgnoreCase);

    private static bool IsMontserratFont(string? fontName) =>
        !string.IsNullOrEmpty(fontName)
        && fontName.Contains("Montserrat", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Returns the appropriate per-character width override table for fonts with
    /// significantly different glyph widths from Helvetica, or null for standard fonts.
    /// </summary>
    private static int[]? GetFontOverrideWidths(string? fontName) =>
        IsCenturyGothicLikeFont(fontName) ? CenturyGothicWidths
        : IsMontserratFont(fontName) ? MontserratWidths
        : null;

    /// <summary>
    /// Returns true for wide geometric sans-serif fonts whose Latin glyphs are
    /// significantly wider than Calibri, requiring Helvetica-based width estimation
    /// for accurate word wrapping.  Excludes CJK, serif, and standard sans-serif
    /// families (Arial, Helvetica) where Calibri-based estimation works well.
    /// </summary>
    private static bool IsWideSansSerifFont(string? fontName)
    {
        if (string.IsNullOrEmpty(fontName)) return false;
        return fontName.Contains("Montserrat", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Century Gothic", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Futura", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Comfortaa", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Poppins", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Raleway", StringComparison.OrdinalIgnoreCase)
            || fontName.Contains("Franklin Gothic", StringComparison.OrdinalIgnoreCase)
            // AvenirNext LT Pro / Avenir: theme minorFont in some Office templates
            // (e.g. "Modern Living"). Not bundled with Windows so it falls back to
            // Helvetica at render time; treat it as a wide-sans-serif so wrap
            // estimation uses Helvetica metrics with mild reduction.
            || fontName.Contains("Avenir", StringComparison.OrdinalIgnoreCase);
    }
}

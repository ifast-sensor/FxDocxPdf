// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    // ── Arabic text shaping ─────────────────────────────────────────────

    /// <summary>
    /// Arabic Presentation Forms-B mapping.
    /// Each tuple: (isolated, final, initial, medial). 0 = form not available.
    /// </summary>
    private static readonly Dictionary<int, (int iso, int fin, int ini, int med)> ArabicFormMap = new()
    {
        [0x0621] = (0xFE80, 0, 0, 0),                     // HAMZA
        [0x0622] = (0xFE81, 0xFE82, 0, 0),                // ALEF WITH MADDA ABOVE
        [0x0623] = (0xFE83, 0xFE84, 0, 0),                // ALEF WITH HAMZA ABOVE
        [0x0624] = (0xFE85, 0xFE86, 0, 0),                // WAW WITH HAMZA ABOVE
        [0x0625] = (0xFE87, 0xFE88, 0, 0),                // ALEF WITH HAMZA BELOW
        [0x0626] = (0xFE89, 0xFE8A, 0xFE8B, 0xFE8C),     // YEH WITH HAMZA ABOVE
        [0x0627] = (0xFE8D, 0xFE8E, 0, 0),                // ALEF
        [0x0628] = (0xFE8F, 0xFE90, 0xFE91, 0xFE92),     // BEH
        [0x0629] = (0xFE93, 0xFE94, 0, 0),                // TEH MARBUTA
        [0x062A] = (0xFE95, 0xFE96, 0xFE97, 0xFE98),     // TEH
        [0x062B] = (0xFE99, 0xFE9A, 0xFE9B, 0xFE9C),     // THEH
        [0x062C] = (0xFE9D, 0xFE9E, 0xFE9F, 0xFEA0),     // JEEM
        [0x062D] = (0xFEA1, 0xFEA2, 0xFEA3, 0xFEA4),     // HAH
        [0x062E] = (0xFEA5, 0xFEA6, 0xFEA7, 0xFEA8),     // KHAH
        [0x062F] = (0xFEA9, 0xFEAA, 0, 0),                // DAL
        [0x0630] = (0xFEAB, 0xFEAC, 0, 0),                // THAL
        [0x0631] = (0xFEAD, 0xFEAE, 0, 0),                // REH
        [0x0632] = (0xFEAF, 0xFEB0, 0, 0),                // ZAIN
        [0x0633] = (0xFEB1, 0xFEB2, 0xFEB3, 0xFEB4),     // SEEN
        [0x0634] = (0xFEB5, 0xFEB6, 0xFEB7, 0xFEB8),     // SHEEN
        [0x0635] = (0xFEB9, 0xFEBA, 0xFEBB, 0xFEBC),     // SAD
        [0x0636] = (0xFEBD, 0xFEBE, 0xFEBF, 0xFEC0),     // DAD
        [0x0637] = (0xFEC1, 0xFEC2, 0xFEC3, 0xFEC4),     // TAH
        [0x0638] = (0xFEC5, 0xFEC6, 0xFEC7, 0xFEC8),     // ZAH
        [0x0639] = (0xFEC9, 0xFECA, 0xFECB, 0xFECC),     // AIN
        [0x063A] = (0xFECD, 0xFECE, 0xFECF, 0xFED0),     // GHAIN
        [0x0641] = (0xFED1, 0xFED2, 0xFED3, 0xFED4),     // FEH
        [0x0642] = (0xFED5, 0xFED6, 0xFED7, 0xFED8),     // QAF
        [0x0643] = (0xFED9, 0xFEDA, 0xFEDB, 0xFEDC),     // KAF
        [0x0644] = (0xFEDD, 0xFEDE, 0xFEDF, 0xFEE0),     // LAM
        [0x0645] = (0xFEE1, 0xFEE2, 0xFEE3, 0xFEE4),     // MEEM
        [0x0646] = (0xFEE5, 0xFEE6, 0xFEE7, 0xFEE8),     // NOON
        [0x0647] = (0xFEE9, 0xFEEA, 0xFEEB, 0xFEEC),     // HEH
        [0x0648] = (0xFEED, 0xFEEE, 0, 0),                // WAW
        [0x0649] = (0xFEEF, 0xFEF0, 0, 0),                // ALEF MAKSURA
        [0x064A] = (0xFEF1, 0xFEF2, 0xFEF3, 0xFEF4),     // YEH
    };

    /// <summary>
    /// Returns the Arabic joining type for a code point.
    /// 0=Non-Joining, 1=Right-Joining, 2=Dual-Joining, 3=Join-Causing, 4=Transparent
    /// </summary>
    private static int GetArabicJoiningType(int cp)
    {
        if (cp == 0x0640 || cp == 0x200D) return 3; // TATWEEL, ZWJ
        if ((cp >= 0x064B && cp <= 0x065F) || cp == 0x0670) return 4; // diacritics
        if (!ArabicFormMap.TryGetValue(cp, out var forms)) return 0;
        return forms.ini != 0 ? 2 : forms.fin != 0 ? 1 : 0;
    }

    /// <summary>
    /// Can character at position i join with the character before it (toward string start)?
    /// Requires: character i is R or D, and nearest non-transparent predecessor is D or C.
    /// </summary>
    private static bool ArabicCanJoinBefore(List<int> cps, int i)
    {
        var jt = GetArabicJoiningType(cps[i]);
        if (jt != 1 && jt != 2) return false; // must be R or D to receive
        for (var j = i - 1; j >= 0; j--)
        {
            var pjt = GetArabicJoiningType(cps[j]);
            if (pjt == 4) continue; // transparent, skip
            return pjt == 2 || pjt == 3; // D or C can transmit
        }
        return false;
    }

    /// <summary>
    /// Can character at position i join with the character after it (toward string end)?
    /// Requires: character i is D, and nearest non-transparent successor is R, D, or C.
    /// </summary>
    private static bool ArabicCanJoinAfter(List<int> cps, int i)
    {
        var jt = GetArabicJoiningType(cps[i]);
        if (jt != 2) return false; // must be D to transmit
        for (var j = i + 1; j < cps.Count; j++)
        {
            var njt = GetArabicJoiningType(cps[j]);
            if (njt == 4) continue; // transparent, skip
            return njt == 1 || njt == 2 || njt == 3; // R, D, or C can receive
        }
        return false;
    }

    /// <summary>
    /// Shapes Arabic text by replacing base Arabic code points with their
    /// contextual Presentation Forms-B equivalents. Also handles Lam-Alef ligatures.
    /// Non-Arabic characters pass through unchanged.
    /// </summary>
    private static List<int> ShapeArabicCodePoints(List<int> cps)
    {
        var result = new List<int>(cps.Count);
        for (var i = 0; i < cps.Count; i++)
        {
            var cp = cps[i];
            if (!ArabicFormMap.ContainsKey(cp))
            {
                result.Add(cp);
                continue;
            }

            // Check for Lam-Alef ligature: Lam (0x0644) followed by an Alef variant
            if (cp == 0x0644 && i + 1 < cps.Count)
            {
                var next = cps[i + 1];
                int ligIso = 0, ligFin = 0;
                if (next == 0x0627) { ligIso = 0xFEFB; ligFin = 0xFEFC; }
                else if (next == 0x0622) { ligIso = 0xFEF5; ligFin = 0xFEF6; }
                else if (next == 0x0623) { ligIso = 0xFEF7; ligFin = 0xFEF8; }
                else if (next == 0x0625) { ligIso = 0xFEF9; ligFin = 0xFEFA; }
                if (ligIso != 0)
                {
                    result.Add(ArabicCanJoinBefore(cps, i) ? ligFin : ligIso);
                    i++; // skip the alef
                    continue;
                }
            }

            var forms = ArabicFormMap[cp];
            var jb = ArabicCanJoinBefore(cps, i);
            var ja = ArabicCanJoinAfter(cps, i);

            int shaped;
            if (jb && ja && forms.med != 0) shaped = forms.med;
            else if (jb && forms.fin != 0) shaped = forms.fin;
            else if (ja && forms.ini != 0) shaped = forms.ini;
            else shaped = forms.iso != 0 ? forms.iso : cp;

            result.Add(shaped);
        }
        return result;
    }

    /// <summary>
    /// Checks if a glyph ID has actual outline data (contours) in the glyf table.
    /// Returns true for CFF fonts or when tables can't be found (assumes glyph exists).
    /// Filters out glyphs that have a glyf entry but zero contours (empty placeholders).
    /// </summary>
    private static bool HasUsableGlyph(byte[] ttf, int codePoint, ushort gid)
    {
        if (codePoint is ' ' or 0x00A0 or 0x2009) return true;
        return HasGlyphOutline(ttf, gid);
    }

    private static bool CanSubsetTrueTypeFont(byte[] ttf)
        => FindTable(ttf, "glyf").offset != 0
            && FindTable(ttf, "loca").offset != 0
            && FindTable(ttf, "head").offset != 0
            && FindTable(ttf, "maxp").offset != 0;

    private static bool HasGlyphOutline(byte[] ttf, ushort gid)
    {
        var (glyfOff, _) = FindTable(ttf, "glyf");
        var (locaOff, _) = FindTable(ttf, "loca");
        if (glyfOff == 0 || locaOff == 0) return true; // CFF font — assume OK
        var (headOff, _) = FindTable(ttf, "head");
        var (maxpOff, _) = FindTable(ttf, "maxp");
        if (headOff == 0 || maxpOff == 0) return true;
        var numGlyphs = ReadU16(ttf, (int)maxpOff + 4);
        if (gid >= numGlyphs) return false;
        var isLong = ReadU16(ttf, (int)headOff + 50) == 1;
        uint o1, o2;
        if (isLong)
        {
            o1 = ReadU32(ttf, (int)locaOff + gid * 4);
            o2 = ReadU32(ttf, (int)locaOff + (gid + 1) * 4);
        }
        else
        {
            o1 = (uint)(ReadU16(ttf, (int)locaOff + gid * 2) * 2);
            o2 = (uint)(ReadU16(ttf, (int)locaOff + (gid + 1) * 2) * 2);
        }
        if (o1 == o2) return false; // no glyph data at all
        // Check numberOfContours: >0 = simple glyph, <0 = composite glyph, 0 = empty
        var glyphDataOff = (int)(glyfOff + o1);
        if (glyphDataOff + 2 > ttf.Length) return false;
        var numberOfContours = (short)ReadU16(ttf, glyphDataOff);
        return numberOfContours != 0;
    }
}

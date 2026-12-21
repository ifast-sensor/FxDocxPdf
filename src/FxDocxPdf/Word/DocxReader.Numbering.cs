// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    /// <summary>
    /// Maps a bullet character from Wingdings/Symbol font encoding to a Unicode equivalent.
    /// </summary>
    private static string MapBulletChar(string? lvlText, string? fontName)
    {
        if (string.IsNullOrEmpty(lvlText))
            return "\u2022"; // fallback bullet

        var ch = lvlText[0];

        if (fontName != null && fontName.Contains("Wingdings", StringComparison.OrdinalIgnoreCase))
        {
            // Wingdings PUA → Unicode mappings (common bullets)
            return ch switch
            {
                '\uf0d8' => "\u27A2", // ➢ right arrowhead
                '\uf0a7' => "\u25AA", // ▪ small black square
                '\uf0a8' => "\u25CB", // ○ white circle
                '\uf076' => "\u2756", // ❖ black diamond minus white X
                '\uf0FC' => "\u2714", // ✔ check mark
                '\uf0FB' => "\u2718", // ✘ cross mark
                '\uf0E8' => "\u25BA", // ► right-pointing triangle
                '\uf0D2' => "\u27A4", // ➤ right arrowhead (filled)
                _ => "\u2022", // fallback
            };
        }

        if (fontName != null && fontName.Contains("Symbol", StringComparison.OrdinalIgnoreCase))
        {
            return ch switch
            {
                '\uf0b7' => "\u2022", // • bullet
                '\uf0a7' => "\u2666", // ♦ diamond
                '\uf0B0' => "\u2218", // ∘ ring operator
                _ => "\u2022",
            };
        }

        // For standard fonts, use the character as-is if printable
        if (ch >= ' ')
            return lvlText;

        return "\u2022"; // fallback
    }

    private static Dictionary<string, DocxNumberingDef> ReadNumbering(ZipArchive archive)
    {
        var result = new Dictionary<string, DocxNumberingDef>();
        var entry = archive.GetEntry("word/numbering.xml");
        if (entry == null) return result;

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        // Read abstract numbering definitions: abstractNumId → list of level defs
        var abstractDefs = new Dictionary<string, List<DocxNumberingLevelDef>>();
        foreach (var absNum in doc.Descendants(W + "abstractNum"))
        {
            var absId = absNum.Attribute(W + "abstractNumId")?.Value;
            if (string.IsNullOrEmpty(absId)) continue;

            var levels = new List<DocxNumberingLevelDef>();
            foreach (var lvl in absNum.Elements(W + "lvl"))
            {
                var ilvl = int.TryParse(lvl.Attribute(W + "ilvl")?.Value, out var iv) ? iv : 0;
                var numFmt = lvl.Element(W + "numFmt")?.Attribute(W + "val")?.Value ?? "decimal";
                var lvlText = lvl.Element(W + "lvlText")?.Attribute(W + "val")?.Value ?? "%1.";
                // OOXML w:suff: separator between the level's auto-number and the
                // body text. Default is "tab"; explicit "space" or "nothing"
                // suppresses the auto-tab snap so body text follows the number
                // immediately. Used by the renderer to decide whether to advance
                // to the next default tab stop for inherited-indent list paragraphs.
                var lvlSuff = lvl.Element(W + "suff")?.Attribute(W + "val")?.Value ?? "tab";
                var startVal = int.TryParse(lvl.Element(W + "start")?.Attribute(W + "val")?.Value, out var sv) ? sv : 1;
                // Read level indentation (pPr/ind) for hanging indent support
                float lvlIndentLeft = 0, lvlHanging = 0;
                var lvlInd = lvl.Element(W + "pPr")?.Element(W + "ind");
                if (lvlInd != null)
                {
                    if (int.TryParse(lvlInd.Attribute(W + "left")?.Value, out var li))
                        lvlIndentLeft = li / 20f;
                    if (int.TryParse(lvlInd.Attribute(W + "hanging")?.Value, out var lh))
                        lvlHanging = lh / 20f;
                }
                float? lvlTabStop = null;
                var numTab = lvl.Element(W + "pPr")?.Element(W + "tabs")?.Elements(W + "tab")
                    .FirstOrDefault(tab => tab.Attribute(W + "val")?.Value == "num");
                if (float.TryParse(numTab?.Attribute(W + "pos")?.Value, out var tabPos))
                    lvlTabStop = tabPos / 20f;
                // Read bullet font name from rPr/rFonts (e.g. Wingdings, Symbol)
                var lvlRPr = lvl.Element(W + "rPr");
                var lvlFontName = lvlRPr?.Element(W + "rFonts")?.Attribute(W + "ascii")?.Value;
                // Read bold from numbering level rPr (used for list label rendering)
                var lvlBoldEl = lvlRPr?.Element(W + "b");
                var lvlBold = lvlBoldEl != null && lvlBoldEl.Attribute(W + "val")?.Value is not ("0" or "false");
                levels.Add(new DocxNumberingLevelDef(ilvl, numFmt, lvlText, startVal, lvlIndentLeft, lvlHanging, lvlFontName, lvlBold, lvlSuff, lvlTabStop));
            }
            abstractDefs[absId] = levels;
        }

        // Map num IDs to abstract definitions
        foreach (var num in doc.Descendants(W + "num"))
        {
            var numId = num.Attribute(W + "numId")?.Value;
            if (string.IsNullOrEmpty(numId)) continue;

            var absRef = num.Element(W + "abstractNumId")?.Attribute(W + "val")?.Value;
            var levels = new List<DocxNumberingLevelDef>();
            if (!string.IsNullOrEmpty(absRef) && abstractDefs.TryGetValue(absRef, out var abLevels))
                levels = abLevels;

            var format = levels.Count > 0 ? levels[0].NumFmt : "decimal";
            result[numId] = new DocxNumberingDef(format, levels);
        }

        return result;
    }
}

// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static void EmitPageFieldPlaceholder(string instruction, List<DocxRun> runs, bool bold, bool italic, float fontSize, PdfColor? color)
    {
        var fieldType = GetFieldInstructionType(instruction);
        if (fieldType != "PAGE" && fieldType != "NUMPAGES")
            return;

        var placeholder = fieldType == "PAGE" ? "{PAGE}" : "{NUMPAGES}";
        if (fieldType == "PAGE")
        {
            var instr = instruction.Trim();
            if (instr.Contains("\\* roman", StringComparison.OrdinalIgnoreCase))
                placeholder = instr.Contains("\\* ROMAN") ? "{PAGE:ROMAN}" : "{PAGE:roman}";
        }

        runs.Add(new DocxRun(placeholder, bold, italic, fontSize, color));
    }

    private static void ExpandTocPlaceholders(List<DocxElement> elements, DocxPageLayout? pageLayout)
    {
        var placeholderIndexes = new List<int>();
        for (var i = 0; i < elements.Count; i++)
        {
            if (elements[i] is DocxTocPlaceholder)
                placeholderIndexes.Add(i);
        }
        if (placeholderIndexes.Count == 0)
            return;

        var headingEntries = CollectTocHeadingEntries(elements);
        for (var pi = placeholderIndexes.Count - 1; pi >= 0; pi--)
        {
            var index = placeholderIndexes[pi];
            var placeholder = (DocxTocPlaceholder)elements[index];
            var generated = new List<DocxElement>();
            var rightTab = Math.Max(72f, (pageLayout?.PageWidth ?? 612f) - (pageLayout?.MarginLeft ?? 72f) - (pageLayout?.MarginRight ?? 72f));

            var tocEntries = headingEntries
                .Where(entry => entry.Level >= placeholder.MinLevel && entry.Level <= placeholder.MaxLevel)
                .ToList();

            for (var entryIndex = 0; entryIndex < tocEntries.Count; entryIndex++)
            {
                var entry = tocEntries[entryIndex];
                var indent = Math.Max(0, entry.Level - 1) * 12f;
                generated.Add(new DocxParagraph(
                    Runs: [new DocxRun(entry.Text + "\t" + entry.PageNumber)],
                    Images: [],
                    SpacingAfter: entryIndex == tocEntries.Count - 1 ? 24f : 0f,
                    IndentLeft: indent,
                    StyleId: "TOC" + entry.Level,
                    FontSize: 11,
                    LineSpacing: 24f,
                    LineSpacingAbsolute: true,
                    LineSpacingExact: true,
                    TabStops: [new DocxTabStop(rightTab, "right", "dot")],
                    OutlineLevel: -1));
            }

            elements.RemoveAt(index);
            if (generated.Count > 0)
                elements.InsertRange(index, generated);
        }
    }

    private static List<(int Level, string Text, int PageNumber)> CollectTocHeadingEntries(List<DocxElement> elements)
    {
        var entries = new List<(int Level, string Text, int PageNumber)>();
        var pageNumber = 1;
        foreach (var element in elements)
        {
            if (element is not DocxParagraph paragraph)
                continue;

            if (paragraph.HasPageBreakBefore)
                pageNumber++;

            var headingLevel = GetTocHeadingLevel(paragraph);
            if (headingLevel is >= 1 and <= 9)
            {
                var text = string.Concat(paragraph.Runs.Select(r => r.Text)).Trim();
                if (!string.IsNullOrWhiteSpace(text))
                    entries.Add((headingLevel.Value, text, pageNumber));
            }

            if (paragraph.HasPageBreakAfter)
                pageNumber++;
            if (paragraph.SectionBreak != null && !string.Equals(paragraph.SectionBreak.SectionType, "continuous", StringComparison.OrdinalIgnoreCase))
                pageNumber++;
        }
        return entries;
    }

    private static int? GetTocHeadingLevel(DocxParagraph paragraph)
    {
        if (paragraph.OutlineLevel is >= 0 and <= 8)
            return paragraph.OutlineLevel + 1;

        if (string.IsNullOrEmpty(paragraph.StyleId) || paragraph.StyleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase))
            return null;

        var styleId = paragraph.StyleId;
        if (styleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase))
        {
            var suffix = styleId.Substring("Heading".Length);
            if (int.TryParse(suffix, out var level) && level is >= 1 and <= 9)
                return level;
        }

        return null;
    }

    private static int ReadOutlineLevel(XElement? pPr)
    {
        var outline = pPr?.Element(W + "outlineLvl")?.Attribute(W + "val")?.Value;
        return int.TryParse(outline, out var level) ? level : -1;
    }

    private static bool IsTocFieldWithoutCachedResult(XElement pElement, out int minLevel, out int maxLevel)
    {
        minLevel = 1;
        maxLevel = 9;
        var fieldDepth = 0;
        var inInstruction = false;
        var instruction = "";
        var sawToc = false;
        var sawCachedResult = false;

        foreach (var child in UnwrapSdt(pElement.Elements()))
        {
            if (child.Name != W + "r")
                continue;

            var fldChar = child.Element(W + "fldChar");
            if (fldChar != null)
            {
                var type = fldChar.Attribute(W + "fldCharType")?.Value;
                if (type == "begin")
                {
                    fieldDepth++;
                    inInstruction = true;
                    instruction = "";
                    sawCachedResult = false;
                    continue;
                }
                if (type == "separate")
                {
                    if (IsTocInstruction(instruction))
                    {
                        sawToc = true;
                        (minLevel, maxLevel) = ReadTocOutlineRange(instruction);
                    }
                    inInstruction = false;
                    continue;
                }
                if (type == "end")
                {
                    if (!sawToc && IsTocInstruction(instruction))
                    {
                        sawToc = true;
                        (minLevel, maxLevel) = ReadTocOutlineRange(instruction);
                    }
                    fieldDepth = Math.Max(0, fieldDepth - 1);
                    inInstruction = fieldDepth > 0;
                    continue;
                }
            }

            var instrText = child.Element(W + "instrText");
            if (instrText != null && inInstruction)
            {
                instruction += instrText.Value;
                continue;
            }

            if (fieldDepth > 0 && !inInstruction && !string.IsNullOrWhiteSpace(child.Element(W + "t")?.Value))
                sawCachedResult = true;
        }

        return sawToc && !sawCachedResult;
    }

    private static bool IsTocInstruction(string instruction)
    {
        var trimmed = instruction.TrimStart();
        return trimmed.StartsWith("TOC", StringComparison.OrdinalIgnoreCase)
            && (trimmed.Length == 3 || char.IsWhiteSpace(trimmed[3]));
    }

    private static (int MinLevel, int MaxLevel) ReadTocOutlineRange(string instruction)
    {
        var match = System.Text.RegularExpressions.Regex.Match(instruction, @"\\o\s+""(?<min>\d+)\s*-\s*(?<max>\d+)""", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (!match.Success)
            return (1, 9);

        var min = int.TryParse(match.Groups["min"].Value, out var parsedMin) ? parsedMin : 1;
        var max = int.TryParse(match.Groups["max"].Value, out var parsedMax) ? parsedMax : 9;
        min = Math.Clamp(min, 1, 9);
        max = Math.Clamp(max, min, 9);
        return (min, max);
    }

    /// <summary>
    /// Linearize OMML (Office Math Markup Language) element into compact inline text.
    /// Handles fractions, subscripts, superscripts, summations, and delimiters.
    /// </summary>
    private static string LinearizeOmml(XElement element)
    {
        var sb = new System.Text.StringBuilder();
        LinearizeOmmlCore(element, sb);
        return sb.ToString();
    }

    private static void LinearizeOmmlCore(XElement el, System.Text.StringBuilder sb)
    {
        if (el.Name == M + "f") // Fraction: num/den
        {
            var num = el.Element(M + "num");
            var den = el.Element(M + "den");
            if (num != null) LinearizeOmmlCore(num, sb);
            sb.Append('/');
            if (den != null) LinearizeOmmlCore(den, sb);
            return;
        }
        if (el.Name == M + "nary") // N-ary (summation, product, etc.)
        {
            var naryPr = el.Element(M + "naryPr");
            var chr = naryPr?.Element(M + "chr")?.Attribute(M + "val")?.Value ?? "\u2211"; // default Σ
            var sub = el.Element(M + "sub");
            var sup = el.Element(M + "sup");
            var e = el.Element(M + "e");
            sb.Append(chr);
            if (sub != null) { sb.Append('('); LinearizeOmmlCore(sub, sb); sb.Append(')'); }
            if (sup != null) { sb.Append("^("); LinearizeOmmlCore(sup, sb); sb.Append(')'); }
            sb.Append(' ');
            if (e != null) LinearizeOmmlCore(e, sb);
            return;
        }
        if (el.Name == M + "d") // Delimiter (parentheses, brackets)
        {
            var dPr = el.Element(M + "dPr");
            var begChr = dPr?.Element(M + "begChr")?.Attribute(M + "val")?.Value ?? "(";
            var endChr = dPr?.Element(M + "endChr")?.Attribute(M + "val")?.Value ?? ")";
            sb.Append(begChr);
            foreach (var de in el.Elements(M + "e"))
                LinearizeOmmlCore(de, sb);
            sb.Append(endChr);
            return;
        }
        if (el.Name == M + "sSub") // Subscript
        {
            var e = el.Element(M + "e");
            var sub = el.Element(M + "sub");
            if (e != null) LinearizeOmmlCore(e, sb);
            if (sub != null) LinearizeOmmlCore(sub, sb);
            return;
        }
        if (el.Name == M + "sSup") // Superscript
        {
            var e = el.Element(M + "e");
            var sup = el.Element(M + "sup");
            if (e != null) LinearizeOmmlCore(e, sb);
            if (sup != null) { sb.Append('^'); LinearizeOmmlCore(sup, sb); }
            return;
        }
        if (el.Name == M + "sSubSup") // Sub-superscript
        {
            var e = el.Element(M + "e");
            var sub = el.Element(M + "sub");
            var sup = el.Element(M + "sup");
            if (e != null) LinearizeOmmlCore(e, sb);
            if (sub != null) LinearizeOmmlCore(sub, sb);
            if (sup != null) { sb.Append('^'); LinearizeOmmlCore(sup, sb); }
            return;
        }
        if (el.Name == M + "r") // Math run: extract text
        {
            foreach (var mt in el.Elements(M + "t"))
            {
                if (!string.IsNullOrEmpty(mt.Value))
                    sb.Append(mt.Value);
            }
            return;
        }
        if (el.Name == M + "func") // Function (sin, cos, lim, etc.)
        {
            var fName = el.Element(M + "fName");
            var e = el.Element(M + "e");
            if (fName != null) LinearizeOmmlCore(fName, sb);
            if (e != null) LinearizeOmmlCore(e, sb);
            return;
        }
        if (el.Name == M + "rad") // Radical (square root)
        {
            sb.Append("\u221A(");
            var e = el.Element(M + "e");
            if (e != null) LinearizeOmmlCore(e, sb);
            sb.Append(')');
            return;
        }
        // For container elements (oMathPara, oMath, e, num, den, sub, sup, etc.), recurse into children
        foreach (var child in el.Elements())
            LinearizeOmmlCore(child, sb);
    }
}

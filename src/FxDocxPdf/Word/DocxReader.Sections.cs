// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static DocxPageLayout? ReadPageLayout(XElement body)
    {
        var sectPr = body.Element(W + "sectPr");
        if (sectPr == null) return null;
        return ParseSectionProperties(sectPr);
    }

    private static string? ReadHeaderFooter(XElement body, Dictionary<string, string> relationships,
        ZipArchive archive, Dictionary<string, DocxStyleInfo> styles, Dictionary<string, DocxNumberingDef> numbering,
        string refElementName, string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null,
        Dictionary<string, DocxTableStyleInfo>? tableStyles = null)
    {
        var sectPr = body.Element(W + "sectPr");
        if (sectPr == null) return null;

        var hfRef = sectPr.Element(W + refElementName);
        if (hfRef == null) return null;

        var rId = hfRef.Attribute(R + "id")?.Value;
        if (string.IsNullOrEmpty(rId) || !relationships.TryGetValue(rId, out var target))
            return null;

        var path = target.StartsWith("/") ? target.TrimStart('/') : "word/" + target;
        var entry = archive.GetEntry(path);
        if (entry == null) return null;

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        var texts = new List<string>();
        foreach (var p in doc.Descendants(W + "p"))
        {
            // Skip paragraphs inside mc:Fallback to avoid duplicate text box content
            if (p.Ancestors(MC + "Fallback").Any()) continue;

            var para = ReadParagraph(p, styles, numbering, relationships, archive, null, defaultLatinFontName, defaultEastAsiaFontName);
            if (para != null)
            {
                var text = string.Concat(para.Runs.Select(r => r.Text));
                if (!string.IsNullOrEmpty(text))
                    texts.Add(text);
            }
        }

        return texts.Count > 0 ? string.Join("\n", texts) : null;
    }

    private static List<DocxRun>? ReadHeaderFooterRuns(XElement body, Dictionary<string, string> relationships,
        ZipArchive archive, Dictionary<string, DocxStyleInfo> styles, Dictionary<string, DocxNumberingDef> numbering,
        string refElementName, string? defaultLatinFontName = null, string? defaultEastAsiaFontName = null)
    {
        var sectPr = body.Element(W + "sectPr");
        if (sectPr == null) return null;

        var hfRef = sectPr.Element(W + refElementName);
        if (hfRef == null) return null;

        var rId = hfRef.Attribute(R + "id")?.Value;
        if (string.IsNullOrEmpty(rId) || !relationships.TryGetValue(rId, out var target))
            return null;

        var path = target.StartsWith("/") ? target.TrimStart('/') : "word/" + target;
        var entry = archive.GetEntry(path);
        if (entry == null) return null;

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        var allRuns = new List<DocxRun>();
        foreach (var p in doc.Descendants(W + "p"))
        {
            // Skip paragraphs inside mc:Fallback to avoid duplicate text box content
            if (p.Ancestors(MC + "Fallback").Any()) continue;

            var para = ReadParagraph(p, styles, numbering, relationships, archive, null, defaultLatinFontName, defaultEastAsiaFontName);
            if (para != null && para.Runs.Count > 0)
            {
                if (allRuns.Count > 0)
                    allRuns.Add(new DocxRun("\n", false, false, 0, null));
                allRuns.AddRange(para.Runs);
            }
        }

        return allRuns.Count > 0 ? allRuns : null;
    }

    private static List<DocxShape> ReadHeaderFooterShapes(
        XElement body,
        Dictionary<string, string> relationships,
        ZipArchive archive,
        string refElementName,
        Dictionary<string, string>? themeColors = null)
    {
        var sectPr = body.Element(W + "sectPr");
        if (sectPr == null) return [];

        var hfRef = sectPr.Element(W + refElementName);
        if (hfRef == null) return [];

        var rId = hfRef.Attribute(R + "id")?.Value;
        if (string.IsNullOrEmpty(rId) || !relationships.TryGetValue(rId, out var target))
            return [];

        var path = ResolveWordRelationshipTarget(target);
        var entry = archive.GetEntry(path);
        if (entry == null) return [];

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);
        var shapes = new List<DocxShape>();

        foreach (var drawing in doc.Descendants(W + "drawing"))
        {
            shapes.AddRange(ReadAnchorShapes(drawing, themeColors));
        }

        return shapes;
    }

    /// <summary>
    /// Reads header/footer content as full document elements (paragraphs + tables)
    /// using the header/footer-specific relationships for image resolution.
    /// </summary>
    private static List<DocxElement> ReadHeaderFooterElements(
        XElement body, Dictionary<string, string> relationships, ZipArchive archive,
        Dictionary<string, DocxStyleInfo> styles, Dictionary<string, DocxNumberingDef> numbering,
        string refElementName, string? defaultFontName, string? defaultEastAsiaFontName,
        Dictionary<string, DocxTableStyleInfo>? tableStyles = null)
    {
        var sectPr = body.Element(W + "sectPr");
        if (sectPr == null) return [];
        return ReadHeaderFooterElementsFromSectPr(sectPr, relationships, archive, styles, numbering, refElementName, defaultFontName, defaultEastAsiaFontName, tableStyles);
    }

    private static List<DocxElement> ReadHeaderFooterElementsFromSectPr(
        XElement sectPr, Dictionary<string, string> relationships, ZipArchive archive,
        Dictionary<string, DocxStyleInfo> styles, Dictionary<string, DocxNumberingDef> numbering,
        string refElementName, string? defaultFontName, string? defaultEastAsiaFontName,
        Dictionary<string, DocxTableStyleInfo>? tableStyles = null, string? typeFilter = null)
    {

        XElement? hfRef = null;
        foreach (var candidate in sectPr.Elements(W + refElementName))
        {
            var t = candidate.Attribute(W + "type")?.Value;
            // OOXML: type defaults to "default" when absent.
            var normalized = string.IsNullOrEmpty(t) ? "default" : t;
            if (typeFilter == null)
            {
                // Legacy behavior: prefer default type, fall back to the first reference seen.
                if (normalized == "default") { hfRef = candidate; break; }
                hfRef ??= candidate;
            }
            else if (string.Equals(normalized, typeFilter, StringComparison.OrdinalIgnoreCase))
            {
                hfRef = candidate;
                break;
            }
        }
        if (hfRef == null) return [];

        var rId = hfRef.Attribute(R + "id")?.Value;
        if (string.IsNullOrEmpty(rId) || !relationships.TryGetValue(rId, out var target))
            return [];

        var path = ResolveWordRelationshipTarget(target);
        var entry = archive.GetEntry(path);
        if (entry == null) return [];

        // Read header/footer-specific relationships for image resolution
        var hfRelsPath = GetRelationshipsPath(path);
        var hfRels = ReadPartRelationships(archive, hfRelsPath);

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);
        var root = doc.Root;
        if (root == null) return [];

        var elements = new List<DocxElement>();
        foreach (var child in UnwrapSdt(root.Elements()))
        {
            if (child.Name == W + "p")
            {
                var paragraph = ReadParagraph(child, styles, numbering, hfRels, archive, null, defaultFontName, defaultEastAsiaFontName);
                if (paragraph != null)
                    elements.Add(paragraph);
            }
            else if (child.Name == W + "tbl")
            {
                var table = ReadTable(child, styles, numbering, hfRels, archive, defaultFontName, defaultEastAsiaFontName, tableStyles);
                if (table != null)
                    elements.Add(table);
            }
        }

        // Extract text box content from anchor drawings (e.g., page numbers in positioned text boxes)
        foreach (var anchor in root.Descendants(WP + "anchor"))
        {
            // Skip anchors inside mc:Fallback to avoid duplicate content
            if (anchor.Ancestors(MC + "Fallback").Any()) continue;

            var txbx = anchor.Descendants(WPS + "txbx").FirstOrDefault();
            var txbxContent = txbx?.Element(W + "txbxContent");
            if (txbxContent == null) continue;

            // Determine alignment from anchor horizontal positioning
            var posH = anchor.Element(WP + "positionH");
            var hAlign = posH?.Element(WP + "align")?.Value;
            string? alignment = hAlign switch
            {
                "right" or "outside" => "right",
                "center" => "center",
                "left" or "inside" => "left",
                _ => null
            };
            // If no explicit align, infer from posOffset relative to page
            if (alignment == null && posH?.Attribute("relativeFrom")?.Value == "page")
            {
                var posOffsetStr = posH.Element(WP + "posOffset")?.Value;
                if (long.TryParse(posOffsetStr, out var posOffsetEmu))
                {
                    // A4 page width ≈ 7560000 EMU; centered if offset is 30-70% of page width
                    const long typicalPageWidthEmu = 7560000;
                    var fraction = (double)posOffsetEmu / typicalPageWidthEmu;
                    if (fraction >= 0.30 && fraction <= 0.70)
                        alignment = "center";
                    else if (fraction > 0.70)
                        alignment = "right";
                }
            }

            // Text area of the box: extent minus bodyPr insets (OOXML default 0.1in left/right).
            const float emuPerPt = 12700f;
            var bodyPr = anchor.Descendants(WPS + "bodyPr").FirstOrDefault();
            var lIns = (long.TryParse(bodyPr?.Attribute("lIns")?.Value, out var li) ? li : 91440) / emuPerPt;
            var rIns = (long.TryParse(bodyPr?.Attribute("rIns")?.Value, out var ri) ? ri : 91440) / emuPerPt;
            var boxWidth = long.TryParse(anchor.Element(WP + "extent")?.Attribute("cx")?.Value, out var cx) ? cx / emuPerPt : 0f;
            // Only column/margin-relative offsets map onto the margin-based header layout;
            // page-relative and aligned boxes keep the inferred-alignment path above.
            long offEmu = 0;
            var hasMarginOffset = alignment == null
                && posH?.Attribute("relativeFrom")?.Value is "column" or "margin"
                && long.TryParse(posH.Element(WP + "posOffset")?.Value, out offEmu);
            var boxOffset = offEmu / emuPerPt;

            foreach (var txbxP in txbxContent.Elements(W + "p"))
            {
                var txbxPara = ReadParagraph(txbxP, styles, numbering, hfRels, archive, null, defaultFontName, defaultEastAsiaFontName);
                if (txbxPara == null) continue;
                if (alignment != null)
                    txbxPara = txbxPara with { Alignment = alignment };
                if (hasMarginOffset && boxWidth > lIns + rIns)
                    txbxPara = txbxPara with
                    {
                        IndentLeft = boxOffset + lIns + txbxPara.IndentLeft,
                        TextBoxWidth = boxWidth - lIns - rIns - txbxPara.IndentLeft - txbxPara.IndentRight,
                    };
                elements.Add(txbxPara);
            }
        }

        return elements;
    }

    private static DocxPageLayout ParseSectionProperties(XElement sectPr)
    {
        const float twipsToPoints = 1f / 20f;

        var pgSz = sectPr.Element(W + "pgSz");
        var pgMar = sectPr.Element(W + "pgMar");

        var pageWidth = 612f;
        var pageHeight = 792f;
        if (pgSz != null)
        {
            if (float.TryParse(pgSz.Attribute(W + "w")?.Value, out var pw)) pageWidth = pw * twipsToPoints;
            if (float.TryParse(pgSz.Attribute(W + "h")?.Value, out var ph)) pageHeight = ph * twipsToPoints;
        }

        var marginTop = 72f;
        var marginBottom = 72f;
        var marginLeft = 72f;
        var marginRight = 72f;
        if (pgMar != null)
        {
            if (float.TryParse(pgMar.Attribute(W + "top")?.Value, out var mt)) marginTop = mt * twipsToPoints;
            if (float.TryParse(pgMar.Attribute(W + "bottom")?.Value, out var mb)) marginBottom = mb * twipsToPoints;
            if (float.TryParse(pgMar.Attribute(W + "left")?.Value, out var ml)) marginLeft = ml * twipsToPoints;
            if (float.TryParse(pgMar.Attribute(W + "right")?.Value, out var mr)) marginRight = mr * twipsToPoints;
        }

        // Parse document grid for CJK line snapping
        float gridLinePitch = 0;
        var docGrid = sectPr.Element(W + "docGrid");
        if (docGrid != null)
        {
            var gridType = docGrid.Attribute(W + "type")?.Value;
            if (gridType is "lines" or "linesAndChars" or "snapToChars")
            {
                if (float.TryParse(docGrid.Attribute(W + "linePitch")?.Value, out var lp) && lp > 0)
                    gridLinePitch = lp * twipsToPoints;
            }
        }

        // Parse header/footer margins
        float headerMargin = marginTop / 2;
        float footerMargin = marginBottom / 2;
        if (pgMar != null)
        {
            if (float.TryParse(pgMar.Attribute(W + "header")?.Value, out var hm)) headerMargin = hm * twipsToPoints;
            if (float.TryParse(pgMar.Attribute(W + "footer")?.Value, out var fm)) footerMargin = fm * twipsToPoints;
        }

        // Parse section type (nextPage, continuous, evenPage, oddPage)
        var sectionType = "nextPage";
        var typeEl = sectPr.Element(W + "type");
        if (typeEl != null)
        {
            var typeVal = typeEl.Attribute(W + "val")?.Value;
            if (!string.IsNullOrEmpty(typeVal))
                sectionType = typeVal;
        }

        // Parse column layout
        int columnCount = 1;
        float columnSpacing = 36f;
        float[]? columnWidths = null;
        float[]? columnGaps = null;
        var colsEl = sectPr.Element(W + "cols");
        if (colsEl != null)
        {
            if (int.TryParse(colsEl.Attribute(W + "num")?.Value, out var cn) && cn > 1)
                columnCount = cn;
            if (float.TryParse(colsEl.Attribute(W + "space")?.Value, out var cs) && cs > 0)
                columnSpacing = cs * twipsToPoints;

            // Parse individual column widths for unequal-width layouts
            var equalWidth = colsEl.Attribute(W + "equalWidth")?.Value;
            if (equalWidth == "0")
            {
                var colElements = colsEl.Elements(W + "col").ToArray();
                if (colElements.Length > 0)
                {
                    columnWidths = new float[colElements.Length];
                    columnGaps = new float[colElements.Length];
                    for (int i = 0; i < colElements.Length; i++)
                    {
                        if (float.TryParse(colElements[i].Attribute(W + "w")?.Value, out var cw))
                            columnWidths[i] = cw * twipsToPoints;
                        if (float.TryParse(colElements[i].Attribute(W + "space")?.Value, out var cgs))
                            columnGaps[i] = cgs * twipsToPoints;
                    }
                    // Infer column count from col elements if not explicitly set
                    if (columnCount <= 1)
                        columnCount = colElements.Length;
                }
            }
        }

        // Parse page number start
        int pageNumStart = -1;
        var pgNumType = sectPr.Element(W + "pgNumType");
        if (pgNumType != null)
        {
            if (int.TryParse(pgNumType.Attribute(W + "start")?.Value, out var pns))
                pageNumStart = pns;
        }

        // Parse titlePg flag — when set, the first page of the section uses a
        // distinct first-page header/footer (or none when no first reference is given).
        bool titlePg = sectPr.Element(W + "titlePg") != null;

        return new DocxPageLayout(pageWidth, pageHeight, marginTop, marginBottom, marginLeft, marginRight, gridLinePitch, headerMargin, footerMargin, sectionType, columnCount, columnSpacing, pageNumStart, columnWidths, columnGaps, titlePg);
    }

    /// <summary>
    /// Parses word/footnotes.xml and returns a dictionary of footnote definitions (normal footnotes only).
    /// </summary>
    private static Dictionary<string, DocxFootnote>? ReadFootnotes(ZipArchive archive, Dictionary<string, DocxStyleInfo> styles,
        string? defaultFontName, string? defaultEastAsiaFontName)
    {
        var entry = archive.GetEntry("word/footnotes.xml");
        if (entry == null) return null;

        XDocument doc;
        using (var stream = entry.Open())
            doc = XDocument.Load(stream);

        var result = new Dictionary<string, DocxFootnote>();
        int seqNum = 0; // sequential number for normal footnotes

        foreach (var fn in doc.Root!.Elements(W + "footnote"))
        {
            var fnId = fn.Attribute(W + "id")?.Value;
            var fnType = fn.Attribute(W + "type")?.Value;
            if (string.IsNullOrEmpty(fnId)) continue;
            // Skip separator and continuationSeparator (type != null means special)
            if (fnType != null) continue;

            seqNum++;
            var runs = new List<DocxRun>();
            float fontSize = 10f; // default footnote text size

            foreach (var p in fn.Elements(W + "p"))
            {
                // Check paragraph style for footnote text size
                var pStyle = p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val")?.Value;
                var paragraphFontName = defaultFontName;
                if (!string.IsNullOrEmpty(pStyle) && styles.TryGetValue(pStyle, out var fnStyle))
                {
                    if (fnStyle.FontSize > 0) fontSize = fnStyle.FontSize;
                    if (!string.IsNullOrWhiteSpace(fnStyle.FontName)) paragraphFontName = fnStyle.FontName;
                }

                foreach (var r in p.Elements(W + "r"))
                {
                    var runFontSize = fontSize;
                    var runFontName = paragraphFontName;
                    var verticalPosition = 0f;
                    var rPr = r.Element(W + "rPr");
                    var runStyleId = rPr?.Element(W + "rStyle")?.Attribute(W + "val")?.Value;
                    string? verticalAlign = null;
                    if (!string.IsNullOrEmpty(runStyleId) && styles.TryGetValue(runStyleId, out var runStyle))
                    {
                        if (runStyle.FontSize > 0) runFontSize = runStyle.FontSize;
                        if (!string.IsNullOrWhiteSpace(runStyle.FontName)) runFontName = runStyle.FontName;
                        verticalAlign = runStyle.VerticalAlign;
                    }
                    if (float.TryParse(rPr?.Element(W + "sz")?.Attribute(W + "val")?.Value,
                        System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var sizeHalfPoints))
                        runFontSize = sizeHalfPoints / 2f;
                    var rFonts = rPr?.Element(W + "rFonts");
                    runFontName = rFonts?.Attribute(W + "ascii")?.Value
                        ?? rFonts?.Attribute(W + "hAnsi")?.Value
                        ?? runFontName;
                    verticalAlign = rPr?.Element(W + "vertAlign")?.Attribute(W + "val")?.Value ?? verticalAlign;
                    if (verticalAlign == "superscript")
                    {
                        verticalPosition = runFontSize * 0.33f;
                        runFontSize *= 2f / 3f;
                    }
                    else if (verticalAlign == "subscript")
                    {
                        verticalPosition = -runFontSize * 0.2f;
                        runFontSize *= 2f / 3f;
                    }

                    var text = "";
                    foreach (var child in r.Elements())
                    {
                        if (child.Name == W + "t")
                            text += child.Value;
                        else if (child.Name == W + "footnoteRef")
                            text += seqNum.ToString(); // Self-reference: display the footnote number
                    }
                    if (!string.IsNullOrEmpty(text))
                        runs.Add(new DocxRun(text, FontSize: runFontSize, FontName: runFontName,
                            VerticalPosition: verticalPosition));
                }
            }

            result[fnId] = new DocxFootnote(fnId, fontSize, runs);
        }

        return result.Count > 0 ? result : null;
    }

    private static Dictionary<string, string> ReadRelationships(ZipArchive archive)
    {
        return ReadPartRelationships(archive, "word/_rels/document.xml.rels");
    }

    private static Dictionary<string, string> ReadPartRelationships(ZipArchive archive, string relsPath)
    {
        var rels = new Dictionary<string, string>();
        var entry = archive.GetEntry(relsPath);
        if (entry == null) return rels;

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);

        foreach (var rel in doc.Descendants(REL + "Relationship"))
        {
            var id = rel.Attribute("Id")?.Value;
            var target = rel.Attribute("Target")?.Value;
            if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                rels[id] = target;
        }

        return rels;
    }
}

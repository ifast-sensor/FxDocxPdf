// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

/// <summary>
/// Reads basic content from Word (.docx) files.
/// Supports reading paragraphs, tables, and embedded images without external dependencies.
/// </summary>
internal static partial class DocxReader
{
    private static readonly string[] VietnameseToneCompositions =
    [
        "aàáảãạ", "AÀÁẢÃẠ", "ăằắẳẵặ", "ĂẰẮẲẴẶ", "âầấẩẫậ", "ÂẦẤẨẪẬ",
        "eèéẻẽẹ", "EÈÉẺẼẸ", "êềếểễệ", "ÊỀẾỂỄỆ", "iìíỉĩị", "IÌÍỈĨỊ",
        "oòóỏõọ", "OÒÓỎÕỌ", "ôồốổỗộ", "ÔỒỐỔỖỘ", "ơờớởỡợ", "ƠỜỚỞỠỢ",
        "uùúủũụ", "UÙÚỦŨỤ", "ưừứửữự", "ƯỪỨỬỮỰ", "yỳýỷỹỵ", "YỲÝỶỸỴ",
    ];

    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static readonly XNamespace REL = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    private static readonly XNamespace WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    private static readonly XNamespace WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    /// <summary>
    /// Per-document context for resolving SDT (content control) data bindings and
    /// glossary placeholder doc-parts. Loaded once per Read() call.
    /// </summary>
    private sealed class SdtContext
    {
        // storeItemID (with braces, upper-case GUID) -> custom XML data store
        public Dictionary<string, XDocument> XmlStores { get; } = new(StringComparer.OrdinalIgnoreCase);
        // glossary docPart name -> inline runs extracted from its docPartBody paragraphs
        public Dictionary<string, IList<XElement>> InlinePlaceholders { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    [ThreadStatic] private static SdtContext? _sdtContext;

    private static SdtContext LoadSdtContext(ZipArchive archive)
    {
        var ctx = new SdtContext();

        // docProps/core.xml uses a reserved storeItemID for SDT data-binding.
        var coreEntry = archive.GetEntry("docProps/core.xml");
        if (coreEntry != null)
        {
            try
            {
                using var s = coreEntry.Open();
                ctx.XmlStores["{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"] = XDocument.Load(s);
            }
            catch { /* ignore malformed core.xml */ }
        }

        // customXml/itemPropsN.xml -> ds:datastoreItem ds:itemID maps to customXml/itemN.xml
        XNamespace dsNs = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
        foreach (var e in archive.Entries)
        {
            var path = e.FullName.Replace('\\', '/');
            if (!path.StartsWith("customXml/itemProps", StringComparison.OrdinalIgnoreCase) ||
                !path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                continue;
            try
            {
                XDocument props;
                using (var s = e.Open())
                    props = XDocument.Load(s);
                var item = props.Descendants(dsNs + "datastoreItem").FirstOrDefault();
                var id = item?.Attribute(dsNs + "itemID")?.Value;
                if (string.IsNullOrEmpty(id)) continue;
                var itemPath = System.Text.RegularExpressions.Regex.Replace(
                    path, "itemProps", "item", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                var itemEntry = archive.GetEntry(itemPath);
                if (itemEntry == null) continue;
                using var s2 = itemEntry.Open();
                ctx.XmlStores[id!] = XDocument.Load(s2);
            }
            catch { /* ignore individual store failures */ }
        }

        // Glossary docParts provide placeholder text shown when a bound SDT resolves to empty.
        var glossaryEntry = archive.GetEntry("word/glossary/document.xml");
        if (glossaryEntry != null)
        {
            try
            {
                XDocument glossDoc;
                using (var s = glossaryEntry.Open())
                    glossDoc = XDocument.Load(s);
                foreach (var dp in glossDoc.Descendants(W + "docPart"))
                {
                    var name = dp.Element(W + "docPartPr")?.Element(W + "name")?.Attribute(W + "val")?.Value;
                    if (string.IsNullOrEmpty(name)) continue;
                    var body = dp.Element(W + "docPartBody");
                    if (body == null) continue;
                    var runs = new List<XElement>();
                    foreach (var p in body.Elements(W + "p"))
                    {
                        foreach (var r in p.Elements(W + "r"))
                            runs.Add(r);
                    }
                    if (runs.Count > 0)
                        ctx.InlinePlaceholders[name!] = runs;
                }
            }
            catch { /* ignore malformed glossary */ }
        }

        return ctx;
    }

    private static string? ResolveSdtBoundValue(XElement sdtPr)
    {
        var ctx = _sdtContext;
        if (ctx == null) return null;
        var dataBinding = sdtPr.Element(W + "dataBinding");
        if (dataBinding == null) return null;
        var storeItemID = dataBinding.Attribute(W + "storeItemID")?.Value;
        var xpath = dataBinding.Attribute(W + "xpath")?.Value;
        var prefixMappings = dataBinding.Attribute(W + "prefixMappings")?.Value ?? "";
        if (string.IsNullOrEmpty(storeItemID) || string.IsNullOrEmpty(xpath)) return null;
        if (!ctx.XmlStores.TryGetValue(storeItemID, out var doc) || doc.Root == null) return null;

        var nsMgr = new System.Xml.XmlNamespaceManager(new System.Xml.NameTable());
        foreach (System.Text.RegularExpressions.Match m in System.Text.RegularExpressions.Regex.Matches(
            prefixMappings, @"xmlns:([\w-]+)\s*=\s*['""]([^'""]+)['""]"))
        {
            try { nsMgr.AddNamespace(m.Groups[1].Value, m.Groups[2].Value); } catch { }
        }

        try
        {
            var node = System.Xml.XPath.Extensions.XPathEvaluate(doc, xpath, nsMgr);
            if (node is IEnumerable<object> seq)
            {
                foreach (var n in seq)
                {
                    if (n is XElement xe) return xe.Value;
                    if (n is XAttribute xa) return xa.Value;
                    if (n is XText xt) return xt.Value;
                }
                return null;
            }
            return node?.ToString();
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Unwraps SDT (Structured Document Tag) and mc:AlternateContent elements
    /// by replacing them with their inner children. SDTs with a w:dataBinding
    /// resolve their bound XML value; if the bound value is empty and a
    /// w:placeholder/w:docPart references a glossary entry, the placeholder
    /// runs are emitted instead of the cached sdtContent (which Word may have
    /// stamped with the local user name on last open).
    /// </summary>
    private static IEnumerable<XElement> UnwrapSdt(IEnumerable<XElement> elements)
    {
        foreach (var el in elements)
        {
            if (el.Name == W + "sdt")
            {
                var sdtPr = el.Element(W + "sdtPr");
                var content = el.Element(W + "sdtContent");
                var hasDataBinding = sdtPr?.Element(W + "dataBinding") != null;

                if (hasDataBinding && sdtPr != null && content != null && _sdtContext != null)
                {
                    var bound = ResolveSdtBoundValue(sdtPr);
                    bool isInline = content.Elements(W + "r").Any() && !content.Elements(W + "p").Any();

                    if (string.IsNullOrEmpty(bound))
                    {
                        // Bound value is empty -> use placeholder docPart text if available.
                        var placeholderName = sdtPr.Element(W + "placeholder")?.Element(W + "docPart")?.Attribute(W + "val")?.Value;
                        if (!string.IsNullOrEmpty(placeholderName) &&
                            _sdtContext.InlinePlaceholders.TryGetValue(placeholderName!, out var phRuns) &&
                            phRuns.Count > 0 && isInline)
                        {
                            foreach (var r in phRuns)
                                yield return r;
                            continue;
                        }
                        // Otherwise fall through to default sdtContent unwrap.
                    }
                    else if (isInline)
                    {
                        // Replace cached run text with the live bound value, preserving rPr from
                        // the first existing run if present.
                        var firstRun = content.Elements(W + "r").FirstOrDefault();
                        var rPr = firstRun?.Element(W + "rPr");
                        var newRun = new XElement(W + "r");
                        if (rPr != null) newRun.Add(new XElement(rPr));
                        newRun.Add(new XElement(W + "t",
                            new XAttribute(XNamespace.Xml + "space", "preserve"),
                            bound));
                        yield return newRun;
                        continue;
                    }
                }

                if (content != null)
                {
                    foreach (var inner in UnwrapSdt(content.Elements()))
                        yield return inner;
                }
            }
            else if (el.Name == MC + "AlternateContent")
            {
                // Prefer mc:Choice content over mc:Fallback
                var choice = el.Element(MC + "Choice");
                if (choice != null)
                {
                    foreach (var inner in UnwrapSdt(choice.Elements()))
                        yield return inner;
                }
            }
            else
            {
                yield return el;
            }
        }
    }

    /// <summary>
    /// Reads a DOCX file and returns a structured document model.
    /// </summary>
    internal static DocxDocument Read(Stream stream)
    {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

        // SDT data-binding / glossary placeholder context (must be loaded before any
        // UnwrapSdt call, including footnotes/headers/body).
        _sdtContext = LoadSdtContext(archive);
        try
        {
            return ReadCore(archive);
        }
        finally
        {
            _sdtContext = null;
        }
    }

    /// <summary>
    /// Reads the opened DOCX package (relationships, styles, numbering, theme
    /// colours, footnotes, settings and the body elements) into a
    /// <see cref="DocxDocument"/>.
    /// </summary>
    private static DocxDocument ReadCore(ZipArchive archive)
    {
        // Read relationships to resolve image references
        var relationships = ReadRelationships(archive);

        // Read styles
        var (styles, defaultLineSpacing, defaultLineSpacingAbsolute, defaultFontName, defaultEastAsiaFontName, tableStyles) = ReadStyles(archive);

        // Read numbering definitions (for list bullets/numbers)
        var numbering = ReadNumbering(archive);

        // Read theme colors for resolving schemeClr references
        var themeColors = ReadThemeColors(archive);

        // Read footnotes
        var footnotes = ReadFootnotes(archive, styles, defaultFontName, defaultEastAsiaFontName);

        // Read settings.xml for defaultTabStop (used for list-label tab-suffix snapping).
        // Word's spec default is 720 twips (36pt); CJK templates often override to 480 (24pt).
        float defaultTabStopPt = 36f;
        int compatibilityMode = 15;
        var settingsEntry = archive.GetEntry("word/settings.xml");
        if (settingsEntry != null)
        {
            try
            {
                using var settingsStream = settingsEntry.Open();
                var settingsDoc = XDocument.Load(settingsStream);
                var dts = settingsDoc.Descendants(W + "defaultTabStop").FirstOrDefault();
                var dtsVal = dts?.Attribute(W + "val")?.Value;
                if (int.TryParse(dtsVal, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var dtsTwips) && dtsTwips > 0)
                    defaultTabStopPt = dtsTwips / 20f;
                var compatibility = settingsDoc.Descendants(W + "compatSetting")
                    .FirstOrDefault(element => element.Attribute(W + "name")?.Value == "compatibilityMode");
                if (int.TryParse(compatibility?.Attribute(W + "val")?.Value, out var parsedCompatibilityMode))
                    compatibilityMode = parsedCompatibilityMode;
            }
            catch { /* ignore malformed settings */ }
        }

        // Read main document
        var entry = archive.GetEntry("word/document.xml");
        if (entry == null)
            throw new InvalidDataException("The package is missing word/document.xml.");

        XDocument doc;
        using (var docStream = entry.Open())
            doc = XDocument.Load(docStream);
        var body = doc.Root?.Name == W + "document" ? doc.Root.Element(W + "body") : null;
        if (body == null)
            throw new InvalidDataException("The DOCX main part has no document body.");

        var elements = new List<DocxElement>();
        var styleListCounter = 0; // counter for style-based numbered lists

        foreach (var child in UnwrapSdt(body.Elements()))
        {
            if (child.Name == W + "p")
            {
                var runNodes = child.Elements(W + "r").ToList();
                var allRunsHostTextBox = runNodes.Count > 0
                    && runNodes.All(r => r.Descendants(W + "txbxContent").Any());

                // Extract text box paragraphs from anchor drawings (before the containing paragraph)
                float textBoxSpacing = 0;
                bool emittedVisibleTextBoxParagraph = false;
                var seenTextBoxPositions = new HashSet<(int, int)>(); // dedup by position
                List<DocxFloatingTextBox>? floatingTextBoxes = null;
                foreach (var shape in child.Descendants(V + "shape"))
                {
                    var txbxContent = shape.Descendants(W + "txbxContent").FirstOrDefault();
                    if (txbxContent == null)
                        continue;

                    var shapeStyle = ParseVmlStyle(shape.Attribute("style")?.Value);
                    if (!shapeStyle.TryGetValue("position", out var position)
                        || !position.Equals("absolute", StringComparison.OrdinalIgnoreCase))
                        continue;

                    var x = ParseVmlPointLength(shapeStyle, "margin-left");
                    var y = ParseVmlPointLength(shapeStyle, "margin-top");
                    var width = ParseVmlPointLength(shapeStyle, "width");
                    var height = ParseVmlPointLength(shapeStyle, "height");
                    if (width <= 0 || height <= 0)
                        continue;

                    var floatingParas = new List<DocxParagraph>();
                    foreach (var tp in UnwrapSdt(txbxContent.Elements()).Where(element => element.Name == W + "p"))
                    {
                        var tbPara = ReadParagraph(tp, styles, numbering, relationships, archive, themeColors,
                            defaultFontName, defaultEastAsiaFontName);
                        if (tbPara != null)
                            floatingParas.Add(tbPara with { IsTextBoxFlow = false, TextBoxWidth = width });
                    }

                    if (floatingParas.Count > 0)
                    {
                        floatingTextBoxes ??= [];
                        floatingTextBoxes.Add(new DocxFloatingTextBox(x, y, width, height, floatingParas,
                            HRelativeFrom: "margin", VRelativeFrom: "paragraph", AnchorAtParagraphTop: true));
                    }
                }
                foreach (var anchor in child.Descendants(WP + "anchor"))
                {
                    var txbx = anchor.Descendants(WPS + "txbx").FirstOrDefault();
                    if (txbx == null) continue;
                    var txbxContent = txbx.Element(W + "txbxContent");
                    if (txbxContent == null) continue;

                    // Check wrap mode
                    bool isWrapTopBottom = anchor.Element(WP + "wrapTopAndBottom") != null;
                    bool isWrapNone = !isWrapTopBottom
                        && anchor.Element(WP + "wrapSquare") == null
                        && anchor.Element(WP + "wrapTight") == null
                        && anchor.Element(WP + "wrapThrough") == null;

                    // Deduplicate text boxes at the same position (e.g. multiple identical anchors)
                    {
                        var dedupPosH = anchor.Element(WP + "positionH");
                        var dedupPosV = anchor.Element(WP + "positionV");
                        int hVal = 0, vVal = 0;
                        if (dedupPosH != null)
                        {
                            var off = dedupPosH.Element(WP + "posOffset");
                            if (off != null && int.TryParse(off.Value, out var h)) hVal = h;
                        }
                        if (dedupPosV != null)
                        {
                            var off = dedupPosV.Element(WP + "posOffset");
                            if (off != null && int.TryParse(off.Value, out var v)) vVal = v;
                        }
                        var posKey = (hVal / 1000, vVal / 1000); // round to avoid floating-point differences
                        if (!seenTextBoxPositions.Add(posKey))
                            continue; // skip duplicate text box at same position
                    }

                    // Read anchor position (positionH/V can be wrapped in mc:AlternateContent)
                    var tbPlacement = ReadAnchorPlacement(anchor, "column", "paragraph");
                    float anchorOffsetPt = tbPlacement.OffY / 914400f * 72f;
                    string vRelativeFrom = tbPlacement.VRel;
                    string? vAlign = tbPlacement.VAlign;
                    float anchorXPt = tbPlacement.OffX / 914400f * 72f;
                    string hRelativeFrom = tbPlacement.HRel;
                    string? hAlign = tbPlacement.HAlign;
                    float extentHeightPt = 0;
                    float extentWidthPt = 0;
                    var extent = anchor.Element(WP + "extent");
                    if (extent != null)
                    {
                        if (long.TryParse(extent.Attribute("cy")?.Value, out var cy))
                            extentHeightPt = cy / 914400f * 72f;
                        if (long.TryParse(extent.Attribute("cx")?.Value, out var cx))
                            extentWidthPt = cx / 914400f * 72f;
                    }

                    // A text box inside a wpg group is placed by its own rectangle inside the group frame,
                    // not by the whole group frame.
                    var txbxWsp = txbx.Ancestors(WPS + "wsp").FirstOrDefault();
                    float groupFrameWidthPt = 0, groupFrameHeightPt = 0, childOffsetXPt = 0, childOffsetYPt = 0;
                    if (txbxWsp != null && TryGetGroupChildRect(txbxWsp, out var gcX, out var gcY, out var gcW, out var gcH))
                    {
                        groupFrameWidthPt = extentWidthPt;
                        groupFrameHeightPt = extentHeightPt;
                        childOffsetXPt = gcX / 914400f * 72f;
                        childOffsetYPt = gcY / 914400f * 72f;
                        extentWidthPt = gcW / 914400f * 72f;
                        extentHeightPt = gcH / 914400f * 72f;
                    }

                    // Read text box outline (border) and fill from shape properties
                    DocxTextBoxBorder? textBoxBorder = null;
                    PdfColor? textBoxFillColor = null;
                    // When the anchor contains a group shape (wgp), the individual shapes
                    // in the group already render their own fills via ReadAnchorShapes /
                    // ProcessGroupChildren.  Extracting fill from the wsp here would
                    // duplicate the background rectangle and paint over child shapes.
                    bool anchorHasGroupShape = anchor.Descendants(WPG + "wgp").Any();
                    var wsp = txbxWsp ?? anchor.Descendants(WPS + "wsp").FirstOrDefault();
                    if (wsp != null)
                    {
                        var spPr = wsp.Element(WPS + "spPr") ?? wsp.Element(A + "spPr");
                        // Parse shape fill (background) — skip for group shapes
                        var shapeFill = !anchorHasGroupShape ? spPr?.Element(A + "solidFill") : null;
                        if (shapeFill != null)
                        {
                            var (fc, _) = ResolveSolidFill(shapeFill, themeColors);
                            textBoxFillColor = fc;
                        }
                        var ln = spPr?.Element(A + "ln");
                        if (ln != null)
                        {
                            var lnFill = ln.Element(A + "solidFill");
                            if (lnFill != null)
                            {
                                var (resolvedLn, _) = ResolveSolidFill(lnFill, themeColors);
                                var lnColor = resolvedLn ?? new PdfColor(0, 0, 0);
                                float lnWidth = 0.5f; // default
                                if (int.TryParse(ln.Attribute("w")?.Value, out var lnW))
                                    lnWidth = lnW / 914400f * 72f;
                                if (lnWidth < 0.25f) lnWidth = 0.5f;

                                textBoxBorder = new DocxTextBoxBorder(lnWidth, lnColor, anchorXPt, extentWidthPt, extentHeightPt, anchorOffsetPt);
                            }
                        }
                    }

                    // Parse bodyPr text insets (defaults: lIns=91440, tIns=45720 EMU)
                    float topInsetPt = 3.6f;  // 45720 EMU default
                    float leftInsetPt = 7.2f; // 91440 EMU default
                    float? rightInsetPt = null;
                    var bodyPr = wsp?.Element(WPS + "bodyPr");
                    if (bodyPr != null)
                    {
                        if (long.TryParse(bodyPr.Attribute("tIns")?.Value, out var tIns))
                            topInsetPt = tIns / 914400f * 72f;
                        if (long.TryParse(bodyPr.Attribute("lIns")?.Value, out var lIns))
                            leftInsetPt = lIns / 914400f * 72f;
                        if (long.TryParse(bodyPr.Attribute("rIns")?.Value, out var rIns))
                            rightInsetPt = rIns / 914400f * 72f;
                    }
                    float textRectTrimPt = wsp?.Element(WPS + "spPr")?.Element(A + "prstGeom")?.Attribute("prst")?.Value == "homePlate"
                        ? Math.Min(extentWidthPt, extentHeightPt) * 0.25f
                        : 0f;

                    // A wrapTopAndBottom text box whose vertical anchor is relative to the
                    // page or margin sits at an absolute page position (LibreOffice maps
                    // relativeFrom="page" to RelOrientation::PAGE_FRAME in
                    // writerfilter/dmapper/GraphicHelpers.cxx and wrapTopAndBottom to
                    // WrapTextMode_NONE in writerfilter/dmapper/GraphicImport.cxx).  Its
                    // posOffset is a page coordinate, not a gap before the box, so emitting
                    // the content as flow paragraphs would insert that offset as bogus
                    // spacing.  Render it as a floating box instead; the converter resumes
                    // the text flow below the box (see RenderFloatingTextBoxes).
                    // Every ST_RelFromV value other than paragraph and line (page, margin,
                    // topMargin, bottomMargin, insideMargin, outsideMargin) is a page-based
                    // reference; the floating renderer already positions those.
                    bool isAbsoluteWrapTopBottom = isWrapTopBottom
                        && vRelativeFrom != "paragraph" && vRelativeFrom != "line";

                    if (isWrapNone || isAbsoluteWrapTopBottom)
                    {
                        // wrapNone text boxes are positioned absolutely and do not
                        // consume space in the main flow per the OOXML spec.
                        // Skip ghost flow; only render as floating overlay.
                        // The document's own empty paragraphs provide vertical spacing.
                        bool skipGhostFlow = true;

                        // wrapNone dual-render: emit content as ghost flow paragraphs for layout
                        // (advance Y but don't render text), AND create floating textbox for
                        // visual overlay at the absolute position.
                        var floatingParas = new List<DocxParagraph>();
                        bool firstContent = true;
                        foreach (var tp in UnwrapSdt(txbxContent.Elements()).Where(e => e.Name == W + "p"))
                        {
                            var tbPara = ReadParagraph(tp, styles, numbering, relationships, archive, themeColors);
                            if (tbPara != null)
                            {
                                var hasVisibleContent = tbPara.Images.Count > 0
                                    || tbPara.Shading != null
                                    || tbPara.Runs.Any(r => !string.IsNullOrWhiteSpace(r.Text));

                                tbPara = tbPara with { IndentLeft = 0, IndentRight = 0, IndentFirstLine = 0, IsTextBoxFlow = true, TextBoxWidth = extentWidthPt };

                                if (firstContent && hasVisibleContent && anchorOffsetPt > 0)
                                    tbPara = tbPara with { SpacingBefore = tbPara.SpacingBefore + anchorOffsetPt, ForceSpacingBefore = true };
                                if (firstContent && hasVisibleContent && textBoxBorder != null)
                                    tbPara = tbPara with { TextBoxBorder = textBoxBorder };
                                if (!skipGhostFlow)
                                {
                                    elements.Add(tbPara);
                                    if (hasVisibleContent)
                                        emittedVisibleTextBoxParagraph = true;
                                }
                                if (hasVisibleContent)
                                    firstContent = false;

                                // Also collect for floating overlay
                                var overlayPara = tbPara with { IsTextBoxFlow = false };
                                // Uncoloured runs take the shape style's fontRef colour.
                                var fontRef = wsp?.Element(WPS + "style")?.Element(A + "fontRef");
                                var fontRefColor = fontRef?.Element(A + "schemeClr") ?? fontRef?.Element(A + "srgbClr");
                                if (fontRefColor != null)
                                {
                                    var (styleTextColor, _) = ResolveSolidFill(new XElement(A + "solidFill", fontRefColor), themeColors);
                                    if (styleTextColor != null)
                                        overlayPara = overlayPara with
                                        {
                                            Runs = overlayPara.Runs.Select(r => r.Color == null ? r with { Color = styleTextColor } : r).ToList()
                                        };
                                }
                                floatingParas.Add(overlayPara);
                            }
                        }
                        if (floatingParas.Count > 0)
                        {
                            floatingTextBoxes ??= new List<DocxFloatingTextBox>();
                            floatingTextBoxes.Add(new DocxFloatingTextBox(anchorXPt, anchorOffsetPt, extentWidthPt, extentHeightPt, floatingParas, textBoxBorder, hRelativeFrom, vRelativeFrom, textBoxFillColor, topInsetPt, leftInsetPt, hAlign, vAlign, IsWrapTopBottom: isWrapTopBottom,
                                HPct: tbPlacement.HPct, VPct: tbPlacement.VPct,
                                AnchorWidthPt: groupFrameWidthPt, AnchorHeightPt: groupFrameHeightPt,
                                ChildOffsetXPt: childOffsetXPt, ChildOffsetYPt: childOffsetYPt,
                                RightInsetPt: rightInsetPt, TextRectTrimPt: textRectTrimPt));
                        }
                    }
                    else
                    {
                        // wrapTopAndBottom / wrapSquare / etc.: emit as flow paragraphs
                        bool firstContent = true;
                        foreach (var tp in txbxContent.Elements(W + "p"))
                        {
                            var tbPara = ReadParagraph(tp, styles, numbering, relationships, archive, themeColors);
                            if (tbPara != null)
                            {
                                var hasVisibleContent = tbPara.Images.Count > 0
                                    || tbPara.Shading != null
                                    || tbPara.Runs.Any(r => !string.IsNullOrWhiteSpace(r.Text));

                                tbPara = tbPara with { IndentLeft = 0, IndentRight = 0, IndentFirstLine = 0 };

                                if (firstContent && hasVisibleContent && anchorOffsetPt > 0)
                                    tbPara = tbPara with { SpacingBefore = tbPara.SpacingBefore + anchorOffsetPt, ForceSpacingBefore = true };
                                if (firstContent && hasVisibleContent && textBoxBorder != null)
                                    tbPara = tbPara with { TextBoxBorder = textBoxBorder };
                                elements.Add(tbPara);
                                if (hasVisibleContent)
                                    emittedVisibleTextBoxParagraph = true;
                                if (hasVisibleContent)
                                    firstContent = false;
                            }
                        }
                        if (isWrapTopBottom)
                            textBoxSpacing += anchorOffsetPt;
                    }
                }

                // Parse connector/line shapes from anchors (straightConnector1, line)
                List<DocxConnectorLine>? connectorLines = null;
                foreach (var anchor in child.Descendants(WP + "anchor"))
                {
                    var wspEl = anchor.Descendants(WPS + "wsp").FirstOrDefault();
                    if (wspEl == null) continue;
                    if (anchor.Descendants(WPS + "txbx").Any()) continue; // already handled as text box

                    var spPrEl = wspEl.Element(WPS + "spPr") ?? wspEl.Element(A + "spPr");
                    if (spPrEl == null) continue;
                    var prstGeomEl = spPrEl.Element(A + "prstGeom");
                    var prst = prstGeomEl?.Attribute("prst")?.Value;
                    if (prst != "straightConnector1" && prst != "line") continue;

                    // Position
                    var cPosH = anchor.Element(WP + "positionH");
                    var cPosV = anchor.Element(WP + "positionV");
                    float cXPt = 0, cYPt = 0;
                    string cHRel = "column", cVRel = "paragraph";
                    if (cPosH != null)
                    {
                        cHRel = cPosH.Attribute("relativeFrom")?.Value ?? "column";
                        var off = cPosH.Element(WP + "posOffset");
                        if (off != null && long.TryParse(off.Value, out var hEmu))
                            cXPt = hEmu / 914400f * 72f;
                    }
                    if (cPosV != null)
                    {
                        cVRel = cPosV.Attribute("relativeFrom")?.Value ?? "paragraph";
                        var off = cPosV.Element(WP + "posOffset");
                        if (off != null && long.TryParse(off.Value, out var vEmu))
                            cYPt = vEmu / 914400f * 72f;
                    }

                    // Extent
                    float cWPt = 0, cHPt = 0;
                    var cExtent = anchor.Element(WP + "extent");
                    if (cExtent != null)
                    {
                        if (long.TryParse(cExtent.Attribute("cx")?.Value, out var cx))
                            cWPt = cx / 914400f * 72f;
                        if (long.TryParse(cExtent.Attribute("cy")?.Value, out var cy))
                            cHPt = cy / 914400f * 72f;
                    }

                    // Check for flip in xfrm
                    var xfrm = spPrEl.Element(A + "xfrm");
                    bool flipH = xfrm?.Attribute("flipH")?.Value == "1";
                    bool flipV = xfrm?.Attribute("flipV")?.Value == "1";

                    // Compute line endpoints
                    float x1 = cXPt, y1 = cYPt;
                    float x2 = cXPt + cWPt, y2 = cYPt + cHPt;
                    if (flipH) { x1 = cXPt + cWPt; x2 = cXPt; }
                    if (flipV) { y1 = cYPt + cHPt; y2 = cYPt; }

                    // Line properties
                    var lnEl = spPrEl.Element(A + "ln");
                    float lineW = 1f; // default
                    if (lnEl != null && int.TryParse(lnEl.Attribute("w")?.Value, out var lnWEmu))
                        lineW = lnWEmu / 914400f * 72f;
                    if (lineW < 0.25f) lineW = 0.75f;

                    // Dash pattern
                    float[]? dashArr = null;
                    var prstDash = lnEl?.Element(A + "prstDash");
                    if (prstDash != null)
                    {
                        var dashVal = prstDash.Attribute("val")?.Value;
                        dashArr = dashVal switch
                        {
                            "dash" => new[] { 4f * lineW, 3f * lineW },
                            "sysDash" => new[] { 3f * lineW, 1f * lineW },
                            "dot" => new[] { lineW, lineW },
                            "dashDot" => new[] { 4f * lineW, 2f * lineW, lineW, 2f * lineW },
                            "lgDash" => new[] { 8f * lineW, 3f * lineW },
                            _ => null
                        };
                    }

                    // Arrow heads
                    bool hasTailArrow = false, hasHeadArrow = false;
                    var tailEnd = lnEl?.Element(A + "tailEnd");
                    if (tailEnd != null && tailEnd.Attribute("type")?.Value is "triangle" or "arrow" or "stealth")
                        hasTailArrow = true;
                    var headEnd = lnEl?.Element(A + "headEnd");
                    if (headEnd != null && headEnd.Attribute("type")?.Value is "triangle" or "arrow" or "stealth")
                        hasHeadArrow = true;

                    // Resolve line color: try direct solidFill in ln, then style lnRef
                    PdfColor lineColor = new PdfColor(0, 0, 0); // default black
                    var lnFillEl = lnEl?.Element(A + "solidFill");
                    if (lnFillEl != null)
                    {
                        var (c, _) = ResolveSolidFill(lnFillEl, themeColors);
                        if (c != null) lineColor = c.Value;
                    }
                    else
                    {
                        // Try style element
                        var styleEl = wspEl.Element(WPS + "style");
                        var lnRef = styleEl?.Element(A + "lnRef");
                        var lnRefFill = lnRef?.Element(A + "schemeClr") ?? lnRef?.Element(A + "srgbClr");
                        if (lnRefFill != null)
                        {
                            // Create a temporary solidFill-like wrapper for ResolveSolidFill
                            var tempFill = new XElement(A + "solidFill", lnRefFill);
                            var (c, _) = ResolveSolidFill(tempFill, themeColors);
                            if (c != null) lineColor = c.Value;
                        }
                    }

                    connectorLines ??= new List<DocxConnectorLine>();
                    connectorLines.Add(new DocxConnectorLine(x1, y1, x2, y2, lineW, lineColor, dashArr, hasTailArrow, hasHeadArrow, cHRel, cVRel));
                }

                var isEmptyTocField = IsTocFieldWithoutCachedResult(child, out var tocMinLevel, out var tocMaxLevel);
                var paragraph = ReadParagraph(child, styles, numbering, relationships, archive, themeColors, defaultFontName, defaultEastAsiaFontName);
                if (paragraph != null)
                {
                    if (isEmptyTocField && paragraph.Runs.Count == 0 && paragraph.Images.Count == 0)
                    {
                        elements.Add(new DocxTocPlaceholder(tocMinLevel, tocMaxLevel));
                        continue;
                    }

                    // Host paragraphs for anchored textboxes may contain synthetic fallback
                    // runs that duplicate textbox text; skip these when textbox content
                    // was already emitted as standalone paragraphs.
                    // For floating textboxes (wrapNone), still emit the host paragraph
                    // (with its spacing) to preserve vertical layout.
                    if (emittedVisibleTextBoxParagraph && allRunsHostTextBox)
                    {
                        // Even when skipping the host paragraph's runs, still emit a
                        // minimal paragraph if there are floating textboxes that need
                        // to be attached (they render at absolute positions as overlays).
                        if (floatingTextBoxes != null || connectorLines != null)
                        {
                            var emptyHost = paragraph with { Runs = [], FloatingTextBoxes = floatingTextBoxes, ConnectorLines = connectorLines };
                            elements.Add(emptyHost);
                        }
                        continue;
                    }

                    // Add text box displacement as SpacingBefore on the containing paragraph
                    if (textBoxSpacing > 0)
                    {
                        paragraph = paragraph with { SpacingBefore = paragraph.SpacingBefore + textBoxSpacing };
                    }
                    // Attach floating textboxes to the host paragraph for rendering at absolute positions
                    if (floatingTextBoxes != null)
                    {
                        paragraph = paragraph with { FloatingTextBoxes = floatingTextBoxes };
                    }
                    // Attach connector lines to the host paragraph
                    if (connectorLines != null)
                    {
                        paragraph = paragraph with { ConnectorLines = connectorLines };
                    }
                    // Fix up style-based numbered list counter
                    if (paragraph.IsNumberedList && paragraph.ListText == "1.")
                    {
                        styleListCounter++;
                        paragraph = paragraph with { ListText = styleListCounter + "." };
                    }
                    else if (!paragraph.IsNumberedList)
                    {
                        styleListCounter = 0;
                    }
                    elements.Add(paragraph);
                }
            }
            else if (child.Name == W + "tbl")
            {
                var table = ReadTable(child, styles, numbering, relationships, archive, defaultFontName, defaultEastAsiaFontName, tableStyles);
                if (table != null)
                    elements.Add(table);
            }
        }

        // Read page layout from sectPr
        var pageLayout = ReadPageLayout(body);
        ExpandTocPlaceholders(elements, pageLayout);

        // Read header/footer content
        var headerText = ReadHeaderFooter(body, relationships, archive, styles, numbering, "headerReference", defaultFontName, defaultEastAsiaFontName, tableStyles);
        var footerText = ReadHeaderFooter(body, relationships, archive, styles, numbering, "footerReference", defaultFontName, defaultEastAsiaFontName, tableStyles);
        var headerShapes = ReadHeaderFooterShapes(body, relationships, archive, "headerReference", themeColors);
        var footerShapes = ReadHeaderFooterShapes(body, relationships, archive, "footerReference", themeColors);
        var headerRuns = ReadHeaderFooterRuns(body, relationships, archive, styles, numbering, "headerReference", defaultFontName, defaultEastAsiaFontName);
        var footerRuns = ReadHeaderFooterRuns(body, relationships, archive, styles, numbering, "footerReference", defaultFontName, defaultEastAsiaFontName);
        var headerElements = ReadHeaderFooterElements(body, relationships, archive, styles, numbering, "headerReference", defaultFontName, defaultEastAsiaFontName, tableStyles);
        var footerElements = ReadHeaderFooterElements(body, relationships, archive, styles, numbering, "footerReference", defaultFontName, defaultEastAsiaFontName, tableStyles);
        // First-page-specific header/footer (used when sectPr has <w:titlePg/>).
        // Returns an empty list (not null) when titlePg is set but no first-type reference exists,
        // signaling "render no header/footer on the first page".
        List<DocxElement>? firstPageHeaderElements = null;
        List<DocxElement>? firstPageFooterElements = null;
        if (pageLayout?.TitlePg == true)
        {
            var bodySectPr = body.Element(W + "sectPr");
            if (bodySectPr != null)
            {
                var fhe = ReadHeaderFooterElementsFromSectPr(bodySectPr, relationships, archive, styles, numbering, "headerReference", defaultFontName, defaultEastAsiaFontName, tableStyles, typeFilter: "first");
                var ffe = ReadHeaderFooterElementsFromSectPr(bodySectPr, relationships, archive, styles, numbering, "footerReference", defaultFontName, defaultEastAsiaFontName, tableStyles, typeFilter: "first");
                firstPageHeaderElements = fhe;
                firstPageFooterElements = ffe;
            }
        }
        // Read per-section footer elements from paragraph-level sectPr
        List<List<DocxElement>?>? sectionFooterElements = null;
        foreach (var element in elements)
        {
            if (element is DocxParagraph p && p.SectionBreak != null)
            {
                // Find the corresponding paragraph XML to extract sectPr
                // Match by searching body paragraphs with sectPr in pPr
                sectionFooterElements ??= new List<List<DocxElement>?>();
                // Default: no section-specific footer (will inherit body footer)
                sectionFooterElements.Add(null);
            }
        }
        // Now actually read the footer elements from each paragraph's sectPr
        if (sectionFooterElements != null)
        {
            int sIdx = 0;
            foreach (var pEl in UnwrapSdt(body.Elements()).Where(e => e.Name == W + "p"))
            {
                var pPr = pEl.Element(W + "pPr");
                var sectPrEl = pPr?.Element(W + "sectPr");
                if (sectPrEl == null) continue;
                if (sIdx < sectionFooterElements.Count)
                {
                    var secFooter = ReadHeaderFooterElementsFromSectPr(sectPrEl, relationships, archive, styles, numbering, "footerReference", defaultFontName, defaultEastAsiaFontName, tableStyles);
                    sectionFooterElements[sIdx] = secFooter.Count > 0 ? secFooter : null;
                }
                sIdx++;
            }
            // Add body sectPr footer as the last section entry
            sectionFooterElements.Add(footerElements.Count > 0 ? footerElements : null);

            // Footer inheritance: fill null entries with the most recent non-null footer
            List<DocxElement>? lastFooter = null;
            for (int i = 0; i < sectionFooterElements.Count; i++)
            {
                if (sectionFooterElements[i] != null)
                    lastFooter = sectionFooterElements[i];
                else if (lastFooter != null)
                    sectionFooterElements[i] = lastFooter;
            }
        }

        return new DocxDocument(elements, pageLayout, headerText, footerText, headerShapes, footerShapes, headerRuns, footerRuns,
            defaultLineSpacing, defaultLineSpacingAbsolute, defaultFontName, defaultEastAsiaFontName,
            headerElements.Count > 0 ? headerElements : null, footerElements.Count > 0 ? footerElements : null,
            sectionFooterElements, footnotes,
            defaultTabStopPt,
            firstPageHeaderElements,
            firstPageFooterElements,
            compatibilityMode);
    }
}

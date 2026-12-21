// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

/// <summary>Represents a parsed DOCX document.</summary>
internal sealed record DocxDocument(
    List<DocxElement> Elements,
    DocxPageLayout? PageLayout = null,
    string? HeaderText = null,
    string? FooterText = null,
    List<DocxShape>? HeaderShapes = null,
    List<DocxShape>? FooterShapes = null,
    List<DocxRun>? HeaderRuns = null,
    List<DocxRun>? FooterRuns = null,
    float DefaultLineSpacing = 0,
    bool DefaultLineSpacingAbsolute = false,
    string? DefaultFontName = null,
    string? DefaultEastAsiaFontName = null,
    List<DocxElement>? HeaderElements = null,
    List<DocxElement>? FooterElements = null,
    List<List<DocxElement>?>? SectionFooterElements = null,
    Dictionary<string, DocxFootnote>? Footnotes = null,
    float DefaultTabStopPt = 36f,
    List<DocxElement>? FirstPageHeaderElements = null,
    List<DocxElement>? FirstPageFooterElements = null,
    int CompatibilityMode = 15
);

/// <summary>Page layout settings from sectPr.</summary>
internal sealed record DocxPageLayout(
    float PageWidth = 612,
    float PageHeight = 792,
    float MarginTop = 72,
    float MarginBottom = 72,
    float MarginLeft = 72,
    float MarginRight = 72,
    float GridLinePitch = 0,
    float HeaderMargin = 36,
    float FooterMargin = 36,
    string SectionType = "nextPage",
    int ColumnCount = 1,
    float ColumnSpacing = 36,
    int PageNumStart = -1,
    float[]? ColumnWidths = null,
    float[]? ColumnGaps = null,
    bool TitlePg = false
);

/// <summary>Base type for document elements (paragraphs, tables).</summary>
internal abstract record DocxElement;

internal sealed record DocxTocPlaceholder(int MinLevel = 1, int MaxLevel = 9) : DocxElement;

/// <summary>Represents a paragraph in a DOCX document.</summary>
internal sealed record DocxParagraph(
    List<DocxRun> Runs,
    List<DocxImage> Images,
    string Alignment = "left",
    float SpacingBefore = 0,
    float SpacingAfter = -1,
    float LineSpacing = 0,
    bool LineSpacingAbsolute = false,
    bool LineSpacingExact = false,
    float IndentLeft = 0,
    float IndentRight = 0,
    float IndentFirstLine = 0,
    bool IsBulletList = false,
    bool IsNumberedList = false,
    int ListLevel = 0,
    string? ListText = null,
    bool ListTextBold = false,
    string? StyleId = null,
    bool Bold = false,
    bool Italic = false,
    float FontSize = 0,
    PdfColor? Color = null,
    bool HasPageBreakBefore = false,
    bool HasPageBreakAfter = false,
    PdfColor? Shading = null,
    List<DocxTabStop>? TabStops = null,
    DocxPageLayout? SectionBreak = null,
    DocxBorders? Borders = null,
    List<DocxShape>? Shapes = null,
    bool ForceSpacingBefore = false,
    DocxTextBoxBorder? TextBoxBorder = null,
    bool ContextualSpacing = false,
    bool SnapToGrid = true,
    List<DocxFloatingTextBox>? FloatingTextBoxes = null,
    bool IsTextBoxFlow = false,
    float TextBoxWidth = 0,
    bool ParagraphMarkUnderline = false,
    string? ParagraphFontName = null,
    bool KeepNext = false,
    bool AutoSpaceDE = true,
    bool AutoSpaceDN = true,
    bool HasLastRenderedPageBreak = false,
    List<DocxConnectorLine>? ConnectorLines = null,
    // Font name declared by the numbering level rPr (e.g. "Wingdings", "Symbol").
    // Used so the bullet glyph is rendered with that family rather than falling
    // back to the run/text font, which often lacks the Wingdings-style glyph
    // that Word actually paints for codepoints like F0D8 (➢).
    string? ListFontName = null,
    // True when the paragraph's pPr/spacing/@after attribute was explicitly set
    // (vs inherited from style or docDefaults). Used so explicit paragraph spacing
    // wins over table style spacing per OOXML cascade order.
    bool SpacingAfterExplicit = false,
    // True when the paragraph's pPr/spacing/@before is explicitly set at the
    // paragraph level, OR when it is inherited from a non-Normal pStyle that
    // defines its own spacing-before. Used so the renderer can apply explicit
    // table-cell heading spacing-before (e.g., pStyle="TableHeading") at the
    // top of a cell while still suppressing inherited Normal/docDefault before
    // (which Word/LibreOffice collapse at cell boundaries).
    bool SpacingBeforeExplicit = false,
    // True when pPr/ind explicitly sets left/start/hanging numerically at the
    // paragraph level. When false (i.e., the list paragraph inherits its indent
    // from numbering or style), Word's auto-numbering "suff=tab" advances the
    // body text past the list label to the next default tab stop.
    bool HasExplicitListIndent = false,
    // OOXML w:suff for the resolved numbering level: "tab" (default), "space",
    // or "nothing". Renderer uses this to gate the auto-tab snap so body text
    // follows the number immediately when suff is "space" or "nothing".
    string ListSuff = "tab",
    // Numbering-level w:tab w:val="num" position. Ordinary paragraph tabs do
    // not position the automatic-numbering suffix.
    float? ListTabStop = null,
    int OutlineLevel = -1,
    float StyleIndentFirstLine = 0
) : DocxElement;

/// <summary>Represents a single border edge.  Width=0 is a sentinel for an
/// explicit OOXML "nil"/"none" border that suppresses inheritance.</summary>
internal sealed record DocxBorderEdge(
    float Width,        // in points; 0 means explicit "nil" (suppress inherited border)
    PdfColor Color,
    float Space = 0,
    string Style = "single"
)
{
    public static readonly DocxBorderEdge Nil = new(0f, new PdfColor(0, 0, 0));
}

/// <summary>Represents paragraph borders (top, bottom, left, right).</summary>
internal sealed record DocxBorders(
    DocxBorderEdge? Top = null,
    DocxBorderEdge? Bottom = null,
    DocxBorderEdge? Left = null,
    DocxBorderEdge? Right = null
);

/// <summary>Represents a tab stop definition.</summary>
internal sealed record DocxTabStop(
    float Position,
    string Alignment = "left",
    string Leader = "none"
);

/// <summary>Represents a run of formatted text.</summary>
internal sealed record DocxRun(
    string Text,
    bool Bold = false,
    bool Italic = false,
    float FontSize = 0,
    PdfColor? Color = null,
    bool IsPageBreak = false,
    bool Underline = false,
    float CharSpacing = 0,
    string? FontName = null,
    bool HasExplicitUnderlineDecl = false,
    bool IsColumnBreak = false,
    float VerticalPosition = 0,
    string? FootnoteId = null,
    PdfColor? Shading = null,
    string? Link = null
);

/// <summary>Represents a footnote definition parsed from word/footnotes.xml.</summary>
internal sealed record DocxFootnote(
    string Id,
    float FontSize,
    List<DocxRun> Runs
);

/// <summary>Represents an embedded image.</summary>
internal sealed record DocxImage(
    ImageContent Content,
    long WidthEmu = 0,
    long HeightEmu = 0,
    bool IsAnchor = false,
    long OffsetXEmu = 0,
    long OffsetYEmu = 0,
    bool IsBehindDoc = false,
    string? RelativeFromH = null,
    string? RelativeFromV = null,
    bool IsWrapTopBottom = false,
    string? Name = null,
    string? AlternativeText = null,
    string? SourcePath = null
);

/// <summary>Represents a connector line or straight line shape.</summary>
internal sealed record DocxConnectorLine(
    float X1Pt,
    float Y1Pt,
    float X2Pt,
    float Y2Pt,
    float LineWidthPt,
    PdfColor Color,
    float[]? DashPattern = null,
    bool HasTailArrow = false,
    bool HasHeadArrow = false,
    string HRelativeFrom = "column",
    string VRelativeFrom = "paragraph"
);

/// <summary>
/// Represents a floating text box with an absolute position: a wrapNone box, or a
/// wrapTopAndBottom box whose vertical anchor is relative to the page or margin.
/// </summary>
internal sealed record DocxFloatingTextBox(
    float XPt,
    float YPt,
    float WidthPt,
    float HeightPt,
    List<DocxParagraph> Paragraphs,
    DocxTextBoxBorder? Border = null,
    string HRelativeFrom = "column",
    string VRelativeFrom = "paragraph",
    PdfColor? FillColor = null,
    float TopInsetPt = 3.6f,
    float LeftInsetPt = 7.2f,
    string? HAlign = null,
    string? VAlign = null,
    bool AnchorAtParagraphTop = false,
    // True for a wrapTopAndBottom anchor rendered as a floating box: text may not
    // flow beside it, so the converter resumes the flow below the box bottom.
    bool IsWrapTopBottom = false,
    double? HPct = null,
    double? VPct = null,
    // Text box inside a wpg group: size of the whole group frame and this box's offset inside it.
    float AnchorWidthPt = 0,
    float AnchorHeightPt = 0,
    float ChildOffsetXPt = 0,
    float ChildOffsetYPt = 0,
    float? RightInsetPt = null,
    // Width removed from the right of the text area by the preset geometry (homePlate tip).
    float TextRectTrimPt = 0
);

/// <summary>Represents a text box outline border (rectangle drawn around text box content).</summary>
internal sealed record DocxTextBoxBorder(
    float LineWidth,
    PdfColor Color,
    float BoxXPt,
    float BoxWidthPt,
    float BoxHeightPt,
    float VerticalOffsetPt
);

/// <summary>Represents a normalized point in a custom shape path.</summary>
internal sealed record DocxPolygonPoint(
    float X,
    float Y
);

/// <summary>Represents one custom geometry path composed of one or more subpaths.</summary>
internal sealed record DocxCustomPath(
    List<List<DocxPolygonPoint>> Subpaths,
    bool UseEvenOddFill = false
);

/// <summary>Represents an anchor shape (filled rectangle or frame).</summary>
internal sealed record DocxShape(
    long WidthEmu,
    long HeightEmu,
    long OffsetXEmu,
    long OffsetYEmu,
    PdfColor FillColor,
    float Alpha = 1f,
    string? PresetGeometry = null,
    float FrameThicknessRatio = 0.125f,
    List<DocxCustomPath>? CustomPaths = null,
    PdfColor? StrokeColor = null,
    float StrokeWidthEmu = 0f,
    bool FillOnly = true,
    bool HasFill = true,
    // Anchor reference for page-relative positioning (defaults keep the legacy margin-relative behaviour).
    string HRelativeFrom = "margin",
    string VRelativeFrom = "margin",
    string? HAlign = null,
    string? VAlign = null,
    // posOffset-less percentage position (wp14:pctPos*Offset, 1000ths of a percent) of the anchor frame.
    double? HPct = null,
    double? VPct = null,
    // Size of the whole anchor frame, needed to centre/align a group relative to the page or margin.
    long AnchorWidthEmu = 0,
    long AnchorHeightEmu = 0
);

/// <summary>Represents a table.</summary>
internal sealed record DocxTable(
    List<DocxTableRow> Rows,
    List<float> ColumnWidths,
    bool HasBorders = true,
    float CellMarginLeft = 5.4f,
    float CellMarginRight = 5.4f,
    float CellMarginTop = 0f,
    float CellMarginBottom = 0f,
    string Alignment = "left",
    DocxBorderEdge? BorderInsideH = null,
    DocxBorderEdge? BorderInsideV = null,
    DocxBorderEdge? BorderTop = null,
    DocxBorderEdge? BorderBottom = null,
    DocxBorderEdge? BorderLeft = null,
    DocxBorderEdge? BorderRight = null,
    float StyleLineSpacing = -1,
    float StyleSpacingAfter = -1,
    float IndentLeft = 0,
    bool IndentLeftExplicit = false,
    float CellSpacing = 0
) : DocxElement;

/// <summary>Represents a table row.</summary>
internal sealed record DocxTableRow(List<DocxTableCell> Cells, float Height = 0, bool HeightExact = false, int GridBefore = 0, bool IsHeader = false);

/// <summary>Represents a table cell.</summary>
internal sealed record DocxTableCell(
    List<DocxParagraph> Paragraphs,
    float Width = 0,
    int GridSpan = 1,
    PdfColor? Shading = null,
    DocxBorders? Borders = null,
    bool IsVMergeContinue = false,
    bool IsVMergeRestart = false,
    string VerticalAlignment = "top",
    float CellMarginTop = -1f,
    float CellMarginBottom = -1f,
    float CellMarginLeft = -1f,
    float CellMarginRight = -1f
);

/// <summary>Style definition from styles.xml.</summary>
internal sealed record DocxStyleInfo(
    float FontSize = 11f,
    bool Bold = false,
    bool Italic = false,
    PdfColor? Color = null,
    string Alignment = "",
    float SpacingBefore = 0,
    float SpacingAfter = -1,
    bool Caps = false,
    float LineSpacing = 0,
    bool LineSpacingAbsolute = false,
    bool LineSpacingExact = false,
    bool ContextualSpacing = false,
    string? FontName = null,
    float CharSpacing = 0,
    bool KeepNext = false,
    string? VerticalAlign = null,
    float IndentLeft = 0,
    float IndentRight = 0,
    float IndentFirstLine = 0,
    bool HasIndentLeft = false,
    bool HasIndentRight = false,
    bool HasIndentFirstLine = false
);

/// <summary>Table style definition from styles.xml.</summary>
internal sealed record DocxTableStyleInfo(
    bool HasBorders = false,
    DocxBorderEdge? BorderTop = null,
    DocxBorderEdge? BorderBottom = null,
    DocxBorderEdge? BorderLeft = null,
    DocxBorderEdge? BorderRight = null,
    DocxBorderEdge? BorderInsideH = null,
    DocxBorderEdge? BorderInsideV = null,
    PdfColor? Band1HorzShading = null,
    PdfColor? Band2HorzShading = null,
    DocxBorders? FirstRowBorders = null,
    DocxBorders? FirstColBorders = null,
    float CellMarginTop = -1,
    float CellMarginBottom = -1,
    float CellMarginLeft = -1,
    float CellMarginRight = -1,
    float ParagraphSpacingAfter = -1,
    float ParagraphLineSpacing = -1,
    DocxBorders? Band1HorzBorders = null,
    DocxBorders? Band2HorzBorders = null
);

/// <summary>Numbering definition for lists.</summary>
internal sealed class DocxNumberingDef
{
    public string Format { get; }
    public List<DocxNumberingLevelDef> Levels { get; }
    private readonly Dictionary<int, int> _counters = new();

    public DocxNumberingDef(string format, List<DocxNumberingLevelDef>? levels = null)
    {
        Format = format;
        Levels = levels ?? [];
    }

    public string FormatListText(int ilvl)
    {
        var level = Levels.FirstOrDefault(l => l.Ilvl == ilvl) ?? Levels.FirstOrDefault();
        if (level == null)
        {
            var c = IncrementCounter(ilvl, 1);
            return c + ".";
        }

        var counter = IncrementCounter(ilvl, level.Start);
        // Replace all level placeholders (%1, %2, ...) with their respective counter values.
        // %1 = ilvl 0, %2 = ilvl 1, etc.  Iterate 9→1 to avoid partial matches.
        var text = level.LvlText;
        for (var i = 9; i >= 1; i--)
        {
            var placeholder = "%" + i;
            if (!text.Contains(placeholder)) continue;
            var levelIdx = i - 1;
            if (levelIdx == ilvl)
            {
                text = text.Replace(placeholder, FormatNumber(counter, level.NumFmt));
            }
            else
            {
                var refLevel = Levels.FirstOrDefault(l => l.Ilvl == levelIdx);
                var refFmt = refLevel?.NumFmt ?? "decimal";
                var refCounter = _counters.TryGetValue(levelIdx, out var rc) ? rc : 0;
                // When a parent-level counter was never explicitly set (e.g. TOC
                // multi-level lists where chapter headings lack numPr), fall back
                // to the level's start value so "%1.%2" renders "1.1" not ".1".
                if (refCounter == 0 && refLevel != null)
                    refCounter = refLevel.Start;
                text = text.Replace(placeholder, refCounter > 0 ? FormatNumber(refCounter, refFmt) : "");
            }
        }
        return text;
    }

    private int IncrementCounter(int ilvl, int startVal)
    {
        // Word restarts deeper list levels when a parent level advances.
        foreach (var level in _counters.Keys.Where(k => k > ilvl).ToList())
            _counters.Remove(level);

        if (!_counters.TryGetValue(ilvl, out var current))
        {
            _counters[ilvl] = startVal;
            return startVal;
        }
        _counters[ilvl] = current + 1;
        return current + 1;
    }

    private static string FormatNumber(int num, string fmt) => fmt switch
    {
        "decimal" => num.ToString(),
        "upperLetter" => num >= 1 && num <= 26 ? ((char)('A' + num - 1)).ToString() : num.ToString(),
        "lowerLetter" => num >= 1 && num <= 26 ? ((char)('a' + num - 1)).ToString() : num.ToString(),
        "upperRoman" => ToRoman(num),
        "lowerRoman" => ToRoman(num).ToLowerInvariant(),
        "japaneseCounting" or "chineseCounting" or "chineseCountingThousand" or "taiwaneseCountingThousand" or "taiwaneseCounting" =>
            FormatChineseCounting(num),
        "ideographTraditional" =>
            num >= 1 && num <= 10 ? "\u7532\u4e59\u4e19\u4e01\u620a\u5df1\u5e9a\u8f9b\u58ec\u7678"[num - 1].ToString() : num.ToString(),
        _ => num.ToString()
    };

    private static string FormatChineseCounting(int num)
    {
        if (num <= 0 || num > 9999) return num.ToString();
        string[] d = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
        if (num <= 10) return num == 10 ? "十" : d[num];
        if (num < 20) return "十" + d[num - 10];
        if (num < 100)
        {
            var t = num / 10; var o = num % 10;
            return d[t] + "十" + (o > 0 ? d[o] : "");
        }
        if (num < 1000)
        {
            var h = num / 100; var rem = num % 100;
            var s = d[h] + "百";
            if (rem == 0) return s;
            if (rem < 10) return s + "零" + d[rem];
            return s + FormatChineseCounting(rem);
        }
        var th = num / 1000; var r = num % 1000;
        var str = d[th] + "千";
        if (r == 0) return str;
        if (r < 100) return str + "零" + FormatChineseCounting(r);
        return str + FormatChineseCounting(r);
    }

    private static string ToRoman(int num)
    {
        if (num <= 0 || num > 3999) return num.ToString();
        string[] thousands = ["", "M", "MM", "MMM"];
        string[] hundreds = ["", "C", "CC", "CCC", "CD", "D", "DC", "DCC", "DCCC", "CM"];
        string[] tens = ["", "X", "XX", "XXX", "XL", "L", "LX", "LXX", "LXXX", "XC"];
        string[] ones = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX"];
        return thousands[num / 1000] + hundreds[num % 1000 / 100] + tens[num % 100 / 10] + ones[num % 10];
    }
}

internal sealed record DocxNumberingLevelDef(int Ilvl, string NumFmt, string LvlText, int Start, float IndentLeft = 0, float Hanging = 0, string? FontName = null, bool Bold = false, string Suff = "tab", float? TabStop = null);

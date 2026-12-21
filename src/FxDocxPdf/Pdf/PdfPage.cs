// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

/// <summary>
/// Represents an image to be rendered on a PDF page.
/// </summary>
internal sealed record PdfImageBlock(
    ImageContent Image,
    float X, float Y, // bottom-left corner in PDF points
    float RenderWidth, float RenderHeight
);

/// <summary>
/// Represents a filled rectangle on a PDF page.
/// </summary>
internal sealed record PdfRectBlock(
    float X,             // left edge in points
    float Y,             // bottom edge in points
    float Width,         // width in points
    float Height,        // height in points
    PdfColor FillColor,  // fill color
    float Alpha = 1f     // opacity (0..1)
);

/// <summary>
/// Represents a filled ellipse on a PDF page.
/// </summary>
internal sealed record PdfEllipseBlock(
    float X,
    float Y,
    float Width,
    float Height,
    PdfColor FillColor
);

/// <summary>
/// Represents a point in a polygon path.
/// </summary>
internal sealed record PdfPoint(
    float X,
    float Y
);

/// <summary>
/// Represents a filled polygon on a PDF page.
/// </summary>
internal sealed record PdfPolygonBlock(
    List<PdfPoint> Points,
    PdfColor FillColor,
    List<List<PdfPoint>>? Subpaths = null,
    bool EvenOddFill = false,
    float Alpha = 1f
);

/// <summary>
/// Represents a line segment on a PDF page.
/// </summary>
internal sealed record PdfLineBlock(
    float X1,            // start X in points
    float Y1,            // start Y in points
    float X2,            // end X in points
    float Y2,            // end Y in points
    PdfColor Color,      // stroke color
    float LineWidth = 1f, // stroke width in points
    float[]? DashPattern = null // PDF dash array (e.g. [1,1] for dotted, [3,3] for dashed)
);

/// <summary>
/// Represents a single page in a PDF document.
/// </summary>
internal sealed class PdfPage
{
    private readonly List<PdfTextBlock> _textBlocks = [];
    private readonly List<PdfImageBlock> _imageBlocks = [];
    private readonly List<PdfRectBlock> _rectBlocks = [];
    private readonly List<PdfEllipseBlock> _ellipseBlocks = [];
    private readonly List<PdfPolygonBlock> _polygonBlocks = [];

    private readonly List<PdfLineBlock> _lineBlocks = [];
    private readonly List<PdfRectBlock> _overlayRects = [];
    private readonly List<PdfLineBlock> _overlayLines = [];

    /// <summary>
    /// Page width in points.
    /// </summary>
    public float Width { get; }

    /// <summary>
    /// Page height in points.
    /// </summary>
    public float Height { get; }

    /// <summary>
    /// Gets the text blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfTextBlock> TextBlocks => _textBlocks;

    /// <summary>
    /// Gets the image blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfImageBlock> ImageBlocks => _imageBlocks;

    /// <summary>
    /// Gets the rectangle blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfRectBlock> RectBlocks => _rectBlocks;

    /// <summary>
    /// Gets the ellipse blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfEllipseBlock> EllipseBlocks => _ellipseBlocks;

    /// <summary>
    /// Gets the polygon blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfPolygonBlock> PolygonBlocks => _polygonBlocks;

    /// <summary>
    /// Gets the line blocks on this page.
    /// </summary>
    public IReadOnlyList<PdfLineBlock> LineBlocks => _lineBlocks;

    internal IReadOnlyList<PdfRectBlock> OverlayRects => _overlayRects;
    internal IReadOnlyList<PdfLineBlock> OverlayLines => _overlayLines;

    internal PdfPage(float width, float height)
    {
        Width = width;
        Height = height;
    }

    /// <summary>
    /// Adds a text block at the specified position.
    /// </summary>
    /// <param name="text">The text to render.</param>
    /// <param name="x">X position in points from the left edge.</param>
    /// <param name="y">Y position in points from the bottom edge.</param>
    /// <param name="fontSize">Font size in points (default: 12).</param>
    /// <param name="color">Text color (default: black).</param>
    /// <param name="clipRect">Optional clipping rectangle for visual overflow control.</param>
    /// <param name="maxWidth">Optional max render width; applies horizontal scaling when needed.</param>
    /// <param name="bold">Whether to use the bold variant for WinAnsi text.</param>
    /// <param name="italic">Whether to render text using the italic font variant.</param>
    /// <param name="underline">Whether to draw an underline under the text.</param>
    /// <param name="charSpacing">Character spacing in points (PDF Tc).</param>
    /// <param name="wordSpacing">Word spacing in points (PDF Tw).</param>
    /// <param name="preferredFontName">Optional preferred Unicode font family hint.</param>
    /// <param name="underlineWidth">Optional explicit underline width override in points.</param>
    /// <param name="strikethrough">Whether to draw a line through the text.</param>

    /// <returns>The current page for chaining.</returns>
    public PdfPage AddText(string text, float x, float y, float fontSize = 12, PdfColor? color = null, (float, float, float, float)? clipRect = null, float? maxWidth = null, bool bold = false, bool italic = false, bool underline = false, float charSpacing = 0, float wordSpacing = 0, string? preferredFontName = null, float? underlineWidth = null, bool strikethrough = false)
    {
        _textBlocks.Add(new PdfTextBlock(text, x, y, fontSize, color, clipRect, maxWidth, bold, italic, underline, charSpacing, wordSpacing, preferredFontName, underlineWidth, strikethrough));
        return this;
    }

    /// <summary>
    /// Adds an image at the specified position.
    /// </summary>
    public PdfPage AddImage(ImageContent image, float x, float y, float width, float height)
    {
        _imageBlocks.Add(new PdfImageBlock(image, x, y, width, height));
        return this;
    }

    /// <summary>
    /// Adds a filled rectangle at the specified position.
    /// </summary>
    public PdfPage AddRectangle(float x, float y, float width, float height, PdfColor? fillColor = null, float alpha = 1f)
    {
        _rectBlocks.Add(new PdfRectBlock(x, y, width, height, fillColor ?? new PdfColor(0.92f, 0.92f, 0.92f), Math.Clamp(alpha, 0f, 1f)));
        return this;
    }

    /// <summary>
    /// Adds a filled ellipse at the specified position.
    /// </summary>
    public PdfPage AddEllipse(float x, float y, float width, float height, PdfColor? fillColor = null)
    {
        _ellipseBlocks.Add(new PdfEllipseBlock(x, y, width, height, fillColor ?? new PdfColor(0.92f, 0.92f, 0.92f)));
        return this;
    }

    /// <summary>
    /// Adds a filled polygon from the provided points.
    /// </summary>
    public PdfPage AddPolygon(List<PdfPoint> points, PdfColor? fillColor = null, float alpha = 1f)
    {
        if (points.Count >= 3)
            _polygonBlocks.Add(new PdfPolygonBlock(points, fillColor ?? new PdfColor(0.92f, 0.92f, 0.92f), Alpha: Math.Clamp(alpha, 0f, 1f)));
        return this;
    }

    /// <summary>
    /// Adds a filled compound polygon composed of multiple closed subpaths.
    /// </summary>
    public PdfPage AddCompoundPolygon(List<List<PdfPoint>> subpaths, PdfColor? fillColor = null, bool evenOddFill = true)
    {
        if (subpaths.Count == 0)
            return this;

        var valid = subpaths.Where(p => p.Count >= 3).ToList();
        if (valid.Count == 0)
            return this;

        _polygonBlocks.Add(new PdfPolygonBlock(valid[0],
            fillColor ?? new PdfColor(0.92f, 0.92f, 0.92f), valid, evenOddFill));
        return this;
    }

    /// <summary>
    /// Adds a line segment at the specified coordinates.
    /// </summary>
    public PdfPage AddLine(float x1, float y1, float x2, float y2, PdfColor? color = null, float lineWidth = 1f, float[]? dashPattern = null)
    {
        _lineBlocks.Add(new PdfLineBlock(x1, y1, x2, y2, color ?? new PdfColor(0, 0, 0), lineWidth, dashPattern));
        return this;
    }

    internal PdfPage AddOverlayRectangle(float x, float y, float width, float height, PdfColor fillColor)
    {
        _overlayRects.Add(new PdfRectBlock(x, y, width, height, fillColor));
        return this;
    }

    internal PdfPage AddOverlayLine(float x1, float y1, float x2, float y2,
        PdfColor? color = null, float lineWidth = 1f)
    {
        _overlayLines.Add(new PdfLineBlock(x1, y1, x2, y2,
            color ?? PdfColor.Black, lineWidth));
        return this;
    }

}

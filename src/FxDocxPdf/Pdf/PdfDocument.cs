// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

/// <summary>
/// Represents a PDF document that can contain pages with text content.
/// </summary>
internal sealed class PdfDocument
{
    private readonly List<PdfPage> _pages = [];

    /// <summary>
    /// Gets the pages in this document.
    /// </summary>
    public IReadOnlyList<PdfPage> Pages => _pages;

    /// <summary>
    /// Preferred CJK (Chinese/Japanese/Korean) font name from the source document.
    /// Used to prioritize the matching system font when rendering Unicode text.
    /// </summary>
    internal string? PreferredCjkFontName { get; set; }

    /// <summary>
    /// Adds a new page to the document.
    /// </summary>
    /// <param name="width">Page width in points (default: 612 = US Letter).</param>
    /// <param name="height">Page height in points (default: 792 = US Letter).</param>
    /// <returns>The newly created page.</returns>
    public PdfPage AddPage(float width = 612, float height = 792)
    {
        var page = new PdfPage(width, height);
        _pages.Add(page);
        return page;
    }
}

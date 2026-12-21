// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
namespace FxDocxPdf;

/// <summary>
/// Collects non-fatal diagnostics produced while converting a DOCX document.
/// </summary>
public sealed class ConversionDiagnostics
{
    private readonly Dictionary<string, int> _missingFonts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Requested font families that could not be resolved without fallback.</summary>
    public IReadOnlyList<MissingFont> MissingFonts
    {
        get
        {
            lock (_missingFonts)
                return _missingFonts
                    .OrderByDescending(item => item.Value)
                    .ThenBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                    .Select(item => new MissingFont(item.Key, item.Value))
                    .ToArray();
        }
    }

    internal void Reset()
    {
        lock (_missingFonts)
            _missingFonts.Clear();
    }

    internal void RecordMissingFont(string fontFamily, int occurrenceCount)
    {
        if (string.IsNullOrWhiteSpace(fontFamily) || occurrenceCount <= 0) return;
        lock (_missingFonts)
        {
            _missingFonts.TryGetValue(fontFamily, out var existingCount);
            _missingFonts[fontFamily] = existingCount + occurrenceCount;
        }
    }
}

/// <summary>Describes one unresolved requested font family.</summary>
public sealed class MissingFont
{
    internal MissingFont(string fontFamily, int occurrenceCount)
    {
        FontFamily = fontFamily;
        OccurrenceCount = occurrenceCount;
    }

    /// <summary>The font family requested by the source Office document.</summary>
    public string FontFamily { get; }

    /// <summary>Number of text blocks that requested this font family.</summary>
    public int OccurrenceCount { get; }
}

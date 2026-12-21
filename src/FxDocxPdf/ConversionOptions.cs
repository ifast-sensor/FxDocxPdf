namespace FxDocxPdf;

/// <summary>Settings for one conversion. Dimensions are in PDF points (1/72 inch).</summary>
public sealed class ConversionOptions
{
    public bool CompressContentStreams { get; init; }
    public PageSize? PageSize { get; init; }
    public PageMargins? Margins { get; init; }
    public ConversionDiagnostics? Diagnostics { get; init; }

    /// <summary>Optional TrueType fonts keyed by family name. No global registration.</summary>
    public IReadOnlyDictionary<string, byte[]> Fonts { get; init; } =
        new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

    internal DocxToPdfConverter.LayoutSettings CreateLayout()
    {
        if (Fonts is null || Fonts.Any(f => string.IsNullOrWhiteSpace(f.Key) || f.Value is not { Length: > 0 }))
            throw new DocxConversionException(ConversionError.InvalidOptions);

        if (PageSize is { } size && (!float.IsFinite(size.Width) || !float.IsFinite(size.Height)
            || size.Width <= 0 || size.Height <= 0))
            throw new DocxConversionException(ConversionError.InvalidOptions);

        if (Margins is { } m && (!float.IsFinite(m.Left + m.Right) || !float.IsFinite(m.Top + m.Bottom)
            || Math.Min(m.Left, m.Right) < 0 || Math.Min(m.Top, m.Bottom) < 0))
            throw new DocxConversionException(ConversionError.InvalidOptions);

        return new()
        {
            PageWidthOverride = PageSize?.Width, PageHeightOverride = PageSize?.Height,
            MarginLeftOverride = Margins?.Left, MarginRightOverride = Margins?.Right,
            MarginTopOverride = Margins?.Top, MarginBottomOverride = Margins?.Bottom
        };
    }
}

public sealed record PageSize(float Width, float Height);

public sealed record PageMargins(float Left, float Top, float Right, float Bottom)
{
    public PageMargins(float all) : this(all, all, all, all) { }
}

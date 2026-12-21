namespace FxDocxPdf;

internal enum ImageFormat { Jpeg, Png, Rgb, Metafile }

// Width and height are required only for decoded RGB pixels.
internal sealed record ImageContent(byte[] Data, ImageFormat Format, int Width = 0, int Height = 0)
{
    public MetafileDrawing? Drawing { get; init; }
    public ImageCrop Crop { get; init; }
    public float Alpha { get; init; } = 1f;
}

internal readonly record struct ImageCrop(double Left, double Top, double Right, double Bottom)
{
    public double Width => 1 - (Left + Right);
    public double Height => 1 - (Top + Bottom);
}

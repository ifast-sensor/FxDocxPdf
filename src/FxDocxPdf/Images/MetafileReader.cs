using static System.Buffers.Binary.BinaryPrimitives;

namespace FxDocxPdf;

// Parse records before PDF output so a malformed or unsupported drawing cannot
// leave the destination partially written. Both formats share the same GDI state.
internal static partial class MetafileReader
{
    private const int SrcCopy = 0x00CC0020;

    // BITMAPINFOHEADER with uncompressed BGR or BGRX pixels. Rows are DWORD aligned.
    private static ImageContent DecodeBitmap(ReadOnlySpan<byte> info, ReadOnlySpan<byte> bits, int width, int height)
    {
        Require(info.Length == 40 && Int(info, 0) == 40 && Short(info, 12) == 1);
        Require(Int(info, 16) == 0 && Int(info, 32) == 0 && Short(info, 14) is 24 or 32);
        int signedHeight = Int(info, 8);
        Require(width > 0 && height > 0 && width == Int(info, 4) && Math.Abs((long)signedHeight) == height);
        int step = Short(info, 14) / 8;
        long stride = (width * (long)step + 3) & ~3L;
        Require(stride <= bits.Length / height);

        var rgb = new byte[width * height * 3];
        int dest = 0;
        for (int y = 0; y < height; y++)
        {
            int row = signedHeight > 0 ? height - 1 - y : y;
            int src = row * (int)stride;
            for (int x = 0; x < width; x++, src += step)
            {
                rgb[dest++] = bits[src + 2];
                rgb[dest++] = bits[src + 1];
                rgb[dest++] = bits[src];
            }
        }
        return new ImageContent(rgb, ImageFormat.Rgb, width, height);
    }

    private readonly record struct Frame(int Left, int Top, int Right, int Bottom)
    {
        // EMF bounds can describe the last pixel rather than the outer edge.
        public bool Covers(int x, int y, int w, int h) =>
            x == Left && y == Top && w > 0 && h > 0 &&
            (long)x + w - Right is 0 or 1 && (long)y + h - Bottom is 0 or 1;
    }

    private static int Int(ReadOnlySpan<byte> data, int offset)
    {
        Require(offset >= 0 && offset <= data.Length - 4);
        return ReadInt32LittleEndian(data[offset..]);
    }

    private static int Short(ReadOnlySpan<byte> data, int offset)
    {
        Require(offset >= 0 && offset <= data.Length - 2);
        return ReadInt16LittleEndian(data[offset..]);
    }

    private static int Word(ReadOnlySpan<byte> data, int offset) => (ushort)Short(data, offset);

    private static DocxConversionException Unsupported() => new(ConversionError.UnsupportedImageFormat);
    private static void Require(bool valid)
    {
        if (!valid) throw Unsupported();
    }
}

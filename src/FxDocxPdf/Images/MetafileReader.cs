using static System.Buffers.Binary.BinaryPrimitives;

namespace FxDocxPdf;

/// <summary>
/// Accept only a single, full-frame bitmap copy. Unknown records can affect placement
/// or add marks over the image, so a partial rendering would be misleading.
/// </summary>
internal static class MetafileReader
{
    private const int SrcCopy = 0x00CC0020;

    public static ImageContent ReadEmf(ReadOnlySpan<byte> data)
    {
        Require(data.Length >= 88 && Int(data, 0) == 1 && Int(data, 40) == 0x464D4520);
        int header = Int(data, 4);
        Require(header >= 88 && header <= data.Length && header % 4 == 0 && Int(data, 48) == data.Length);
        var frame = new Frame(Int(data, 8), Int(data, 12), Int(data, 16), Int(data, 20));
        var records = data[header..];
        ImageContent? image = null;
        while (records.Length >= 8)
        {
            int size = Int(records, 4);
            Require(size >= 8 && size <= records.Length && size % 4 == 0);
            var record = records[..size];
            records = records[size..];
            switch (Int(record, 0))
            {
                case 14 when size >= 20 && records.IsEmpty && image != null: // EMR_EOF
                    return image;
                case 17 when size == 12 && Int(record, 8) == 1: // MM_TEXT
                case 21 when size == 12: // EMR_SETSTRETCHBLTMODE
                    break;
                case 81 when image == null: // EMR_STRETCHDIBITS
                    Require(size >= 80 && Int(record, 64) == 0 && Int(record, 68) == SrcCopy);
                    Require(Int(record, 32) == 0 && Int(record, 36) == 0);
                    Require(frame.Covers(Int(record, 24), Int(record, 28), Int(record, 72), Int(record, 76)));
                    var info = Block(record, 48);
                    var bits = Block(record, 56);
                    Require(!info.Overlaps(bits));
                    image = DecodeBitmap(info, bits, Int(record, 40), Int(record, 44));
                    break;
                default:
                    throw Unsupported();
            }
        }
        throw Unsupported();
    }

    private static ReadOnlySpan<byte> Block(ReadOnlySpan<byte> record, int field)
    {
        int start = Int(record, field), length = Int(record, field + 4);
        Require(start >= 80 && length > 0 && length <= record.Length - start);
        return record.Slice(start, length);
    }

    public static ImageContent ReadWmf(ReadOnlySpan<byte> data)
    {
        Frame? frame = null;
        if (data.Length >= 22 && ReadUInt32LittleEndian(data) == 0x9AC6CDD7) // placeable header
        {
            frame = new Frame(Short(data, 6), Short(data, 8), Short(data, 10), Short(data, 12));
            data = data[22..];
        }

        Require(data.Length >= 18 && Short(data, 0) is 1 or 2 && Short(data, 2) == 9);
        Require(Int(data, 6) * 2L == data.Length);
        var records = data[18..];
        ImageContent? image = null;
        while (records.Length >= 6)
        {
            int words = Int(records, 0);
            Require(words >= 3 && words <= records.Length / 2);
            var record = records[..(words * 2)];
            records = records[(words * 2)..];
            switch (Short(record, 4))
            {
                case 0 when words == 3 && records.IsEmpty && image != null:
                    return image;
                case 0x0103 when words == 4 && Short(record, 6) is 1 or 8: // MM_TEXT or MM_ANISOTROPIC
                case 0x0107 when words == 4: // META_SETSTRETCHBLTMODE
                case 0x020B when words == 5 && Int(record, 6) == 0: // zero window origin
                    break;
                case 0x020C when words == 5 && image == null: // META_SETWINDOWEXT
                    frame = new Frame(0, 0, Short(record, 8), Short(record, 6));
                    break;
                case 0x0F43 or 0x0B41 when image == null: // META_STRETCHDIB / META_DIBSTRETCHBLT
                    Require(record.Length >= 68 && Int(record, 6) == SrcCopy);
                    bool hasUsage = Short(record, 4) == 0x0F43;
                    Require(!hasUsage || Short(record, 10) == 0);
                    var args = record[(hasUsage ? 12 : 10)..];
                    Require(Int(args, 4) == 0);
                    int x = Short(args, 14), y = Short(args, 12);
                    int w = Short(args, 10), h = Short(args, 8);
                    Require(frame?.Covers(x, y, w, h) ?? (x == 0 && y == 0 && w > 0 && h > 0));
                    image = DecodeBitmap(args.Slice(16, 40), args[56..], Short(args, 2), Short(args, 0));
                    break;
                default:
                    throw Unsupported();
            }
        }
        throw Unsupported();
    }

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

    private static int Int(ReadOnlySpan<byte> data, int offset) => ReadInt32LittleEndian(data[offset..]);
    private static int Short(ReadOnlySpan<byte> data, int offset) => ReadInt16LittleEndian(data[offset..]);
    private static DocxConversionException Unsupported() => new(ConversionError.UnsupportedImageFormat);
    private static void Require(bool valid)
    {
        if (!valid) throw Unsupported();
    }
}

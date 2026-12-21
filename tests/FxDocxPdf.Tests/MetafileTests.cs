using System.Text;
using Xunit;
using static System.Buffers.Binary.BinaryPrimitives;

namespace FxDocxPdf.Tests;

public class MetafileTests
{
    [Theory]
    [InlineData("EMF", 24, false)]
    [InlineData("emf", 32, true)]
    [InlineData("WmF", 24, true)]
    [InlineData("wmf", 32, false)]
    public void ConvertsSingleBitmapAndAppliesPdfCrop(string extension, int depth, bool topDown)
    {
        var bytes = extension.Equals("emf", StringComparison.OrdinalIgnoreCase)
            ? Emf(depth, topDown) : Wmf(depth, topDown);
        using var input = SampleDocx.Create(SampleDocx.Image(true), image: true, extension: extension, data: bytes);
        var image = Assert.Single(Assert.Single(DocxToPdfConverter.Convert(input).Pages).ImageBlocks).Image;
        Assert.Equal(ImageFormat.Rgb, image.Format);
        Assert.Equal(new byte[] { 255, 0, 0, 0, 0, 255 }, image.Data);
        input.Position = 0;
        var pdf = Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input));
        Assert.Contains("/Width 1 /Height 2", pdf);
        Assert.Contains(" re W n", pdf);
        Assert.Contains("/Filter /FlateDecode", pdf);
    }

    [Theory]
    [InlineData("emf", 88, 54)] // wrong record size for a line
    [InlineData("emf", 136, int.MaxValue)] // invalid bitmap offset
    [InlineData("emf", 156, 0)] // raster operation other than SRCCOPY
    [InlineData("emf", 168 + 4, int.MaxValue)] // inconsistent width
    [InlineData("emf", 216, 81)] // more drawing instead of EOF
    [InlineData("wmf", 18, int.MaxValue)] // invalid record length
    [InlineData("wmf", 22, 0x0521)] // inconsistent text length
    [InlineData("wmf", 46 + 16, 1)] // compressed DIB
    public void RejectsUnsupportedOrMalformedRecordsBeforeWriting(string format, int offset, int value)
    {
        var bytes = format == "emf" ? Emf() : Wmf();
        WriteInt32LittleEndian(bytes.AsSpan(offset), value);
        using var input = SampleDocx.Create(SampleDocx.Image(false), image: true, extension: format, data: bytes);
        using var output = new MemoryStream();
        var error = Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, output));
        Assert.Equal(ConversionError.UnsupportedImageFormat, error.Code);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void PreservesBitmapBelowVectorOverlayAndResolvesBothObjects()
    {
        var bytes = Wmf();
        byte[] line = { 5, 0, 0, 0, 0x13, 2, 2, 0, 1, 0 };
        var mixed = bytes[..^6].Concat(line).Concat(bytes[^6..]).ToArray();
        WriteInt32LittleEndian(mixed.AsSpan(6), mixed.Length / 2);
        using var input = SampleDocx.Create(SampleDocx.Image(false), image: true, extension: "wmf", data: mixed);
        var pdf = Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input));
        Assert.Contains("/Subtype /Form", pdf);
        Assert.Contains("/Subtype /Image", pdf);
        Assert.Contains("/XObject << /Bm ", pdf);
        Assert.Contains("/Bm Do", pdf);
        Assert.Contains("1 2 l", pdf);
        Assert.True(pdf.IndexOf("/Bm Do", StringComparison.Ordinal) < pdf.IndexOf("1 2 l", StringComparison.Ordinal));
        string[] xref = pdf.Split("xref\n")[1].Split('\n');
        int total = int.Parse(xref[0].Split(' ')[1]);
        for (int i = 1; i < total; i++)
            Assert.StartsWith($"{i} 0 obj", pdf[int.Parse(xref[i + 1][..10])..]);
    }

    [Fact]
    public void RejectsASecondImageEvenWhenBothAreValid()
    {
        var bytes = Wmf();
        var repeated = bytes[..^6].Concat(bytes[18..]).ToArray();
        WriteInt32LittleEndian(repeated.AsSpan(6), repeated.Length / 2);
        Assert.Equal(ConversionError.UnsupportedImageFormat,
            Assert.Throws<DocxConversionException>(() => MetafileReader.ReadWmf(repeated)).Code);
    }

    [Fact]
    public void ReadsPlaceableDibStretchBltWithoutAColorUsageField()
    {
        var source = Wmf();
        var wmf = source[..28].Concat(source[30..]).ToArray();
        WriteInt32LittleEndian(wmf.AsSpan(6), wmf.Length / 2);
        WriteInt32LittleEndian(wmf.AsSpan(12), 37);
        WriteInt32LittleEndian(wmf.AsSpan(18), 37);
        WriteInt16LittleEndian(wmf.AsSpan(22), 0x0B41);
        var header = new byte[22];
        WriteUInt32LittleEndian(header, 0x9AC6CDD7);
        WriteInt16LittleEndian(header.AsSpan(10), 1);
        WriteInt16LittleEndian(header.AsSpan(12), 2);
        WriteInt16LittleEndian(header.AsSpan(14), 1440);
        for (int i = 0; i < 20; i++) header[20 + i % 2] ^= header[i];
        var image = MetafileReader.ReadWmf(header.Concat(wmf).ToArray());
        Assert.Equal(new byte[] { 255, 0, 0, 0, 0, 255 }, image.Data);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EveryTruncatedInputReturnsAStableCode(bool emf)
    {
        var bytes = emf ? Emf() : Wmf();
        for (int end = 0; end < bytes.Length; end++)
        {
            var truncated = bytes[..end];
            var error = Assert.Throws<DocxConversionException>(() =>
                emf ? MetafileReader.ReadEmf(truncated) : MetafileReader.ReadWmf(truncated));
            Assert.Equal(ConversionError.UnsupportedImageFormat, error.Code);
        }
    }

    // The one-pixel rows exercise both BGR padding and the unused BGRX byte.
    private static void Bitmap(BinaryWriter writer, int depth, bool topDown)
    {
        writer.Write(40);
        writer.Write(1);
        writer.Write(topDown ? -2 : 2);
        writer.Write((short)1);
        writer.Write((short)depth);
        writer.Write(0);
        writer.Write(8);
        writer.Write(new byte[16]);
        var red = new byte[] { 0, 0, 255, 77 };
        var blue = new byte[] { 255, 0, 0, 88 };
        writer.Write(topDown ? red : blue);
        writer.Write(topDown ? blue : red);
    }

    private static byte[] Emf(int depth = 24, bool topDown = false)
    {
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        foreach (int n in new[] { 1, 88, 0, 0, 0, 1, 0, 0, 100, 200, 0x464D4520, 65536, 236, 3, 1, 0, 0, 0, 100, 200, 1, 2 })
            writer.Write(n);
        foreach (int n in new[] { 81, 128, 0, 0, 0, 1, 0, 0, 0, 0, 1, 2, 80, 40, 120, 8, 0, 0x00CC0020, 1, 2 })
            writer.Write(n);
        Bitmap(writer, depth, topDown);
        foreach (int n in new[] { 14, 20, 0, 0, 20 }) writer.Write(n);
        return output.ToArray();
    }

    private static byte[] Wmf(int depth = 24, bool topDown = false)
    {
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        foreach (short n in new short[] { 1, 9, 0x300, 50, 0, 0, 38, 0, 0, 38, 0, 0x0F43, 0x20, 0xCC, 0, 2, 1, 0, 0, 2, 1, 0, 0 })
            writer.Write(n);
        Bitmap(writer, depth, topDown);
        writer.Write(3);
        writer.Write((short)0);
        return output.ToArray();
    }
}

using System.Numerics;
using System.Text;
using Xunit;
using static System.Buffers.Binary.BinaryPrimitives;

namespace FxDocxPdf.Tests;

public class MetafileVectorTests
{
    private static byte[] Record(int type, params int[] fields)
    {
        var r = new byte[8 + 4 * fields.Length];
        WriteInt32LittleEndian(r, type);
        WriteInt32LittleEndian(r.AsSpan(4), r.Length);
        for (int i = 0; i < fields.Length; i++) WriteInt32LittleEndian(r.AsSpan(8 + i * 4), fields[i]);
        return r;
    }

    private static byte[] Emf(params byte[][] records)
    {
        var header = Record(1, 0, 0, 399, 199, 0, 0, 10000, 5000, 0x464d4520, 65536, 0,
            records.Length + 2, 8, 0, 0, 0, 400, 200, 100, 50);
        var bytes = header.Concat(records.SelectMany(r => r)).Concat(Record(14, 0, 0, 20)).ToArray();
        WriteInt32LittleEndian(bytes.AsSpan(48), bytes.Length);
        return bytes;
    }

    private static byte[] Meta(int type, params short[] fields)
    {
        var r = new byte[6 + 2 * fields.Length];
        WriteInt32LittleEndian(r, r.Length / 2);
        WriteUInt16LittleEndian(r.AsSpan(4), (ushort)type);
        for (int i = 0; i < fields.Length; i++) WriteInt16LittleEndian(r.AsSpan(6 + i * 2), fields[i]);
        return r;
    }

    private static byte[] Wmf(params byte[][] records)
    {
        byte[] header = { 1, 0, 9, 0, 0, 3, 0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0 };
        var bytes = header.Concat(records.SelectMany(r => r)).Concat(Meta(0)).ToArray();
        WriteInt32LittleEndian(bytes.AsSpan(6), bytes.Length / 2);
        WriteInt32LittleEndian(bytes.AsSpan(12), records.Max(r => r.Length) / 2);
        return bytes;
    }

    private static byte[] EmfLabel(string value, bool spacing = false, int flags = 0)
    {
        var text = Encoding.Unicode.GetBytes(value);
        int dx = (76 + text.Length + 3) & ~3;
        int size = dx + (spacing ? 4 * value.Length : 0);
        var r = Record(84, new int[(size - 8) / 4]);
        int[] fields = { 1, 0x3f800000, 0x3f800000, 36, 38, value.Length, 76, flags, 0, 0, 400, 200, spacing ? dx : 0 };
        for (int i = 0; i < fields.Length; i++) WriteInt32LittleEndian(r.AsSpan(24 + i * 4), fields[i]);
        text.CopyTo(r, 76);
        if (spacing)
            for (int i = 0; i < value.Length; i++) WriteInt32LittleEndian(r.AsSpan(dx + i * 4), 16);
        return r;
    }

    private static byte[] Font(bool wide, string name, byte charset = 0)
    {
        var r = wide ? Record(82, new int[81]) : Meta(0x02fb, new short[25]);
        if (wide)
        {
            WriteInt32LittleEndian(r.AsSpan(8), 3);
            WriteInt32LittleEndian(r.AsSpan(12), -20);
            WriteInt32LittleEndian(r.AsSpan(28), 400);
            r[35] = charset;
            Encoding.Unicode.GetBytes(name).CopyTo(r, 40);
        }
        else
        {
            WriteInt16LittleEndian(r.AsSpan(6), -20);
            WriteInt16LittleEndian(r.AsSpan(14), 400);
            r[19] = charset;
            Encoding.ASCII.GetBytes(name).CopyTo(r, 24);
        }
        return r;
    }

    internal static byte[] Chart(bool emf, bool chinese)
    {
        if (emf)
            return Emf(Record(18, 1), Record(22, 24), Record(24, 0x402211),
                Record(38, 1, 0, 3, 0, 0x93710b), Record(37, 1),
                Record(39, 2, 0, 0xebf8f0, 0), Record(37, 2), Record(44, 4, 4, 396, 196, 22, 22),
                Record(33), Record(30, 24, 49, 380, 178),
                Record(59), Record(27, 28, 54), Record(54, 28, 170), Record(54, 373, 170),
                Record(60), Record(64, 28, 54, 373, 170),
                Record(2, 28, 50, 380, 170, 4, 28, 168, 75, 160, 220, 62, 366, 58),
                Record(42, 360, 52, 372, 64), Record(34, -1),
                Font(true, "Arial"), Record(37, 3), EmfLabel(chinese ? "扭矩曲线 Torque (N·m)" : "Torque (Nm)"));
        // A four-byte title, either ASCII or the CP936 bytes for 扭矩.
        return Wmf(Meta(0x0103, 8), Meta(0x020c, 200, 400), Meta(0x0102, 1), Meta(0x012e, 24),
            Meta(0x02fa, 0, 3, 0, 0x3bcb, 0x17), Meta(0x012d, 0),
            Meta(0x02fc, 0, -2054, 235, 0), Meta(0x012d, 1), Meta(0x041b, 196, 396, 4, 4),
            Meta(0x0214, 54, 28), Meta(0x0213, 170, 28), Meta(0x0213, 170, 373),
            Meta(0x0325, 5, 28, 168, 85, 156, 162, 120, 260, 84, 366, 58),
            Meta(0x0324, 3, 358, 51, 374, 58, 358, 65),
            Font(false, "Arial", chinese ? (byte)134 : (byte)0), Meta(0x012d, 2),
            chinese ? Meta(0x0521, 4, unchecked((short)0xa4c5), unchecked((short)0xd8be), 38, 36)
                : Meta(0x0521, 4, 0x6f4c, 0x6461, 38, 36));
    }

    private static string ConvertChart(byte[] bytes, string extension, bool crop = false)
    {
        using var input = SampleDocx.Create(SampleDocx.Image(crop), image: true, extension: extension, data: bytes);
        return Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WritesVectorChartAsCroppedFormWithTextInPaintOrder(bool emf)
    {
        string pdf = ConvertChart(Chart(emf, false), emf ? "emf" : "wmf", true);
        Assert.Contains("/Subtype /Form /BBox [0 0 1 1]", pdf);
        Assert.DoesNotContain("/Subtype /Image", pdf);
        Assert.Contains(" re W n\n144.000 0 0 36.000", pdf);
        Assert.Contains("0.0025 0 0 -0.005 0 1 cm", pdf);
        Assert.Contains("28 54 m\n28 170 l", pdf);
        string label = emf ? @"(Torque \(Nm\)) Tj" : "(Load) Tj";
        Assert.Contains(label, pdf);
        Assert.True(pdf.IndexOf("28 54 m", StringComparison.Ordinal) < pdf.IndexOf(label, StringComparison.Ordinal));
        if (emf)
        {
            Assert.Contains("75 160 220 62 366 58 c", pdf);
            Assert.Contains("W* n", pdf);
        }
        else Assert.Contains("358 65 l\nh\nB*", pdf);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ResolvesUnicodeAndDbcsLabelsWithoutRequiringSystemFonts(bool emf)
    {
        var bytes = Chart(emf, true);
        var content = emf ? MetafileReader.ReadEmf(bytes) : MetafileReader.ReadWmf(bytes);
        var label = Assert.Single(content.Drawing!.Commands.OfType<MetaText>());
        Assert.Equal(emf ? "扭矩曲线 Torque (N·m)" : "扭矩", label.Block.Text);
        Assert.Equal(new Vector2(36, 38), label.Matrix.Translation);
        Assert.Equal("Arial", label.Block.PreferredFontName);
        Assert.Equal(20, label.Block.FontSize);
    }

    [Fact]
    public void MapsWorldWindowAndViewportAndRestoresTheOriginalState()
    {
        int one = BitConverter.SingleToInt32Bits(1);
        var drawing = MetafileReader.ReadEmf(Emf(Record(33), Record(17, 8), Record(9, 100, 50),
            Record(11, 400, 200), Record(10, 5, 10), Record(12, 20, 40),
            Record(35, one, 0, 0, one, one, one), Record(27, 0, 0), Record(54, 10, 5),
            Record(34, -1), Record(54, 10, 5))).Drawing!;
        var paths = drawing.Commands.OfType<MetaPath>().ToArray();
        Assert.Equal(new Vector2(4, 4), paths[0].Points[0].End);
        Assert.Equal(new Vector2(44, 24), paths[0].Points[1].End);
        Assert.Equal(new Vector2(10, 5), paths[1].Points[1].End);
    }

    [Fact]
    public void ReusesWmfHandlesAndAppliesNullPens()
    {
        var drawing = MetafileReader.ReadWmf(Wmf(Meta(0x020c, 100, 200),
            Meta(0x02fc, 0, 255, 0, 0), Meta(0x01f0, 0), Meta(0x02fc, 0, 0, 255, 0),
            Meta(0x012d, 0), Meta(0x012d, -32760), Meta(0x0418, 90, 180, 10, 20))).Drawing!;
        var ellipse = Assert.Single(drawing.Commands.OfType<MetaPath>());
        Assert.Null(ellipse.Pen);
        Assert.Equal(PdfColor.Blue, ellipse.Fill);
        Assert.Equal(4, ellipse.Points.Count(p => p.Verb == MetaVerb.Curve));
    }

    [Fact]
    public void AppliesSpacingRotationAndTextClip()
    {
        var font = Font(true, "Arial");
        WriteInt32LittleEndian(font.AsSpan(20), 900);
        var pdf = ConvertChart(Emf(font, Record(37, 3), Record(22, 30), EmfLabel("XY", true, 6)), "emf");
        Assert.Contains("W* n", pdf);
        Assert.Contains("0 -1 -1 0 36 38 cm", pdf);
        Assert.Contains("1 0 0 1 -16 0 cm", pdf);
        Assert.Contains("(X) Tj", pdf);
        Assert.Contains("1 0 0 1 16 0 cm", pdf);
        Assert.Contains("(Y) Tj", pdf);
    }

    [Fact]
    public void ReadsWmfExtendedLabelWithOddLengthAndSpacing()
    {
        var wmf = Wmf(Meta(0x020c, 100, 200), Meta(0x0a32, 34, 12, 3, 4, 0, 0, 200, 100,
            0x4241, 0x43, 7, 8, 9));
        var label = Assert.Single(MetafileReader.ReadWmf(wmf).Drawing!.Commands.OfType<MetaText>());
        Assert.Equal("ABC", label.Block.Text);
        Assert.Equal(new float[] { 7, 8, 9 }, label.Advances);
    }

    [Fact]
    public void KeepsCompoundPolygonsAndShortBezierCoordinates()
    {
        static int Pair(int x, int y) => (y << 16) | (ushort)x;
        var data = Emf(Record(58, 10), Record(19, 2),
            Record(91, 0, 0, 400, 200, 2, 6, 3, 3, Pair(0, 0), Pair(10, 0), Pair(0, 10),
                Pair(50, 50), Pair(100, 50), Pair(50, 100)),
            Record(85, 0, 0, 400, 200, 4, Pair(-2, 0), Pair(10, 10), Pair(20, -5), Pair(40, 50)));
        var pdf = ConvertChart(data, "emf");
        Assert.Contains("0 10 l\nh\n50 50 m", pdf);
        Assert.Contains("50 100 l\nh\nB\n", pdf);
        Assert.Contains("-2 0 m\n10 10 20 -5 40 50 c", pdf);
    }

    [Fact]
    public void TracksMissingLabelFontsWithoutAddingLabelsToBodyText()
    {
        var data = Emf(Font(true, "MissingLabelFont483"), Record(37, 3), EmfLabel("axis"));
        using var input = SampleDocx.Create(SampleDocx.Image(false), image: true, extension: "emf", data: data);
        var diagnostics = new ConversionDiagnostics();
        var pdf = DocxConverter.ConvertToPdf(input, new ConversionOptions
            { Diagnostics = diagnostics, CompressContentStreams = true });
        Assert.Contains(diagnostics.MissingFonts, font => font.FontFamily == "MissingLabelFont483");
        Assert.Contains("/Subtype /Form", Encoding.Latin1.GetString(pdf));
        input.Position = 0;
        Assert.DoesNotContain(DocxToPdfConverter.Convert(input).Pages[0].TextBlocks, t => t.Text == "axis");
    }

    [Fact]
    public void RejectsInconsistentWmfRecords()
    {
        foreach (var record in new[] { Meta(0x0127, -1), Meta(0x020c, 0, 20), Meta(0x012d, 6),
            Meta(0x0325, 3, 0, 0), Meta(0x0538, 2, 3, 1), Meta(0x0a32, 0, 0, 1, 4),
            Meta(0x0521, 100, 1, 2), Meta(0x02fc, 2, 1, 1, 0), Meta(0x1234) })
        {
            var data = Wmf(Meta(0x020c, 120, 240), Meta(0x0213, 12, 34), record);
            var ex = Assert.Throws<DocxConversionException>(() => MetafileReader.ReadWmf(data));
            Assert.Equal(ConversionError.UnsupportedImageFormat, ex.Code);
        }
    }

    [Fact]
    public void RejectsInvalidVectorDataBeforeWritingToDestination()
    {
        var wrongOffset = EmfLabel("AB");
        WriteInt32LittleEndian(wrongOffset.AsSpan(48), int.MaxValue);
        var badDx = EmfLabel("XY", true);
        WriteInt32LittleEndian(badDx.AsSpan(72), 76);
        foreach (var record in new[] { wrongOffset, badDx, EmfLabel("AB", false, 16), Record(37, 100),
            Record(34, -1), Record(59), Record(54), Record(86, 0, 0, 0, 0, int.MaxValue),
            Record(35, 0x7fc00000, 0, 0, 0, 0, 0), Record(118, 0), Record(67, 1) })
        {
            using var input = SampleDocx.Create(SampleDocx.Image(false), image: true,
                extension: "emf", data: Emf(Record(54, 1, 2), record));
            using var output = new MemoryStream(new byte[] { 1, 2, 3 });
            Assert.Equal(ConversionError.UnsupportedImageFormat,
                Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, output)).Code);
            Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
        }
    }
}

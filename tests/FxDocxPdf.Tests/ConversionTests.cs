using System.IO.Compression;
using System.Text;
using Xunit;

namespace FxDocxPdf.Tests;

public class ConversionTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WritesValidCrossReferenceOffset(bool compress)
    {
        using var docx = SampleDocx.Create();
        var bytes = DocxConverter.ConvertToPdf(docx, new ConversionOptions { CompressContentStreams = compress });
        var text = Encoding.Latin1.GetString(bytes);
        Assert.StartsWith("%PDF-", text);
        Assert.EndsWith("%%EOF", text.TrimEnd());
        Assert.Contains("/Count 1", text);
        var start = int.Parse(text.Split("startxref")[1].Trim().Split('\n')[0]);
        Assert.StartsWith("xref", text[start..]);
        Assert.Equal(compress, text.Contains("/FlateDecode"));
    }

    [Fact]
    public void ConvertingReusesDestinationAndLeavesStreamsOpen()
    {
        using var input = SampleDocx.Create();
        using var output = new MemoryStream();
        output.SetLength(3000000);
        DocxConverter.ConvertToPdf(input, output);
        Assert.True(input.CanRead && output.CanWrite);
        Assert.Equal(output.Length, output.Position);
        Assert.EndsWith("%%EOF", Encoding.Latin1.GetString(output.ToArray()).TrimEnd());
    }

    [Fact]
    public void AcceptsNonSeekableInput()
    {
        using var input = SampleDocx.Create();
        using var source = new ForwardStream(input.ToArray());
        Assert.NotEmpty(DocxConverter.ConvertToPdf(source));
        Assert.True(source.CanRead);
    }

    [Fact]
    public void OutputWithoutSeekUsesTheSameOffsets()
    {
        using var source = SampleDocx.Create();
        var expected = DocxConverter.ConvertToPdf(source);
        source.Position = 0;
        using var sink = new ForwardWriter();
        DocxConverter.ConvertToPdf(source, sink);
        Assert.Equal(expected, sink.ToArray());
    }

    private sealed class ForwardWriter : MemoryStream
    {
        public override bool CanSeek => false;
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    private sealed class ForwardStream(byte[] data) : MemoryStream(data)
    {
        public override bool CanSeek => false;
        public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
    }

    [Fact]
    public void DoesNotOverwriteInputOrDestroyOutputOnBadPackage()
    {
        using var input = new MemoryStream();
        using (new ZipArchive(input, ZipArchiveMode.Create, leaveOpen: true)) { }
        input.Position = 0;
        using var output = new MemoryStream(new byte[] { 1, 3, 5 });
        Assert.Equal(ConversionError.InvalidDocument,
            Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, output)).Code);
        Assert.Equal(new byte[] { 1, 3, 5 }, output.ToArray());
        Assert.Equal(ConversionError.InvalidDestination,
            Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, input)).Code);
    }

    [Theory]
    [InlineData("input.doc", "output.pdf", ConversionError.UnsupportedInputFormat)]
    [InlineData("input.xlsx", "output.pdf", ConversionError.UnsupportedInputFormat)]
    [InlineData("input.pptx", "output.pdf", ConversionError.UnsupportedInputFormat)]
    [InlineData("input.docx", "input.docx", ConversionError.InvalidDestination)]
    public void RejectsOtherFormats(string source, string destination, ConversionError error)
        => Assert.Equal(error,
            Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(source, destination)).Code);

    [Fact]
    public void FileAndStreamConversionsProduceTheSameDocument()
    {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        var docx = path + ".DOCX";
        var pdf = path + ".pdf";
        try
        {
            using var input = SampleDocx.Create();
            File.WriteAllBytes(docx, input.ToArray());
            DocxConverter.ConvertToPdf(docx, pdf);
            Assert.Equal(DocxConverter.ConvertToPdf(input), File.ReadAllBytes(pdf));
        }
        finally
        {
            File.Delete(docx);
            File.Delete(pdf);
        }
    }

    [Fact]
    public void UsesDocumentPageSizeAndOptionalOverride()
    {
        using var docx = SampleDocx.Create();
        var pdf = DocxConverter.ConvertToPdf(docx);
        Assert.Contains("/MediaBox [0 0 612 792]", Encoding.Latin1.GetString(pdf));
        docx.Position = 0;
        var options = new ConversionOptions { PageSize = new PageSize(300, 500), Margins = new PageMargins(20) };
        Assert.Contains("/MediaBox [0 0 300 500]", Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(docx, options)));
    }

    [Theory]
    [InlineData(0, 10)]
    [InlineData(float.NaN, 5)]
    [InlineData(200, -1)]
    [InlineData(200, 100)]
    public void RejectsInvalidLayout(float width, float margin)
    {
        using var input = SampleDocx.Create();
        var options = new ConversionOptions { PageSize = new PageSize(width, 500), Margins = new PageMargins(margin) };
        Assert.Equal(ConversionError.InvalidOptions,
            Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, options)).Code);
    }

    [Fact]
    public void MissingSourcePreservesTheOriginalException()
    {
        var error = Assert.Throws<DocxConversionException>(() =>
            DocxConverter.ConvertToPdf(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx")));
        Assert.Equal(ConversionError.InputReadFailed, error.Code);
        Assert.IsType<FileNotFoundException>(error.InnerException);
    }

    [Theory]
    [InlineData("<unclosed>")]
    [InlineData("<word/>")]
    [InlineData("<other xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body/></other>")]
    public void RejectsInvalidMainXml(string xml)
    {
        using var docx = new MemoryStream();
        using (var zip = new ZipArchive(docx, ZipArchiveMode.Create, leaveOpen: true))
        {
            using var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        docx.Position = 0;
        var error = Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(docx));
        Assert.Equal(ConversionError.InvalidDocument, error.Code);
    }

    [Fact]
    public void InvalidZipIsADocumentError()
    {
        using var bad = new MemoryStream("not a zip"u8.ToArray());
        var error = Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(bad));
        Assert.Equal(ConversionError.InvalidDocument, error.Code);
        Assert.Equal(1002, (int)error.Code);
    }

    [Fact]
    public void OutputFailureIsDistinctFromInputFailure()
    {
        using var input = SampleDocx.Create();
        using var output = new MemoryStream(Array.Empty<byte>());
        var error = Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input, output));
        Assert.Equal(ConversionError.OutputWriteFailed, error.Code);
        Assert.NotNull(error.InnerException);
    }

    [Fact]
    public void HasNoExternalRuntimePackages()
    {
        var references = typeof(DocxConverter).Assembly.GetReferencedAssemblies();
        Assert.All(references, r => Assert.StartsWith("System.", r.Name));
        Assert.DoesNotContain(references, r => r.Name == "System.Drawing.Common");
        Assert.DoesNotContain(typeof(DocxConverter).Assembly.GetExportedTypes(), t => t.Namespace != "FxDocxPdf");
    }
}

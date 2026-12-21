using System.Text;
using Xunit;

namespace FxDocxPdf.Tests;

public class LayoutTests
{
    private static string Text(PdfPage page) => string.Concat(page.TextBlocks.Select(b => b.Text)).Trim();

    [Theory]
    [InlineData(SampleDocx.PageNumbers)]
    [InlineData("""
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>99</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>/</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> NUMPAGES </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        """)]
    public void PageNumbersReflectTheActualPagination(string footer)
    {
        using var docx = SampleDocx.Create(SampleDocx.Paragraph + SampleDocx.Break + SampleDocx.Paragraph, footer);
        var pages = DocxToPdfConverter.Convert(docx).Pages;
        Assert.Equal(2, pages.Count);
        Assert.EndsWith("1/2", Text(pages[0]));
        Assert.EndsWith("2/2", Text(pages[1]));
    }

    [Fact]
    public void TableBordersAndValuesRemainWithInlineImage()
    {
        var body = $"""
            <w:tbl>
                <w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8"/>
                <w:bottom w:val="single" w:sz="8"/></w:tblBorders></w:tblPr>
                <w:tblGrid><w:gridCol w:w="6400"/></w:tblGrid>
                <w:tr><w:tc>{SampleDocx.Image(true)}</w:tc></w:tr>
                <w:tr><w:tc>{SampleDocx.Paragraph}</w:tc></w:tr>
            </w:tbl>
            """;
        using var docx = SampleDocx.Create(body, image: true);
        var page = Assert.Single(DocxToPdfConverter.Convert(docx).Pages);
        Assert.Equal(0.25, Assert.Single(page.ImageBlocks).Image.Crop.Left);
        Assert.NotEmpty(page.OverlayLines);
        Assert.Equal("Sample", Text(page));
    }

    [Fact]
    public void RepeatsHeaderWithoutLosingDataRows()
    {
        var rows = Enumerable.Range(1, 70).Select(i => $"""
            <w:tr><w:tc><w:p><w:r><w:t>Cell{i:D3}</w:t></w:r></w:p></w:tc></w:tr>
            """);
        using var docx = SampleDocx.Create($"""
            <w:tbl><w:tblGrid><w:gridCol w:w="6400"/></w:tblGrid>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>{SampleDocx.Paragraph}</w:tc></w:tr>
              {string.Concat(rows)}
            </w:tbl>
            """);
        var pages = DocxToPdfConverter.Convert(docx).Pages;
        Assert.True(pages.Count > 1);
        Assert.All(pages, page => Assert.StartsWith("SampleCell", Text(page)));
        Assert.Equal(string.Concat(Enumerable.Range(1, 70).Select(i => $"Cell{i:D3}")),
            string.Concat(pages.Select(Text)).Replace("Sample", ""));
    }

    [Fact]
    public void MixedTextAndExplicitStyleSwitchesSurviveParsing()
    {
        using var docx = SampleDocx.Create("""
            <w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>标题</w:t></w:r>
            <w:r><w:rPr><w:b w:val="0"/><w:i w:val="false"/></w:rPr><w:t>速度 12.5 m/s</w:t></w:r></w:p>
            """);
        var runs = Assert.Single(DocxReader.Read(docx).Elements.OfType<DocxParagraph>()).Runs;
        Assert.True(runs[0].Bold && runs[0].Italic);
        Assert.False(runs[1].Bold || runs[1].Italic);
        Assert.Equal("标题速度 12.5 m/s", string.Concat(runs.Select(r => r.Text)));
    }

    [Fact]
    public void FontDiagnosticsOnlyDescribeCurrentDocument()
    {
        var diagnostics = new ConversionDiagnostics();
        var options = new ConversionOptions { Diagnostics = diagnostics };
        using var first = SampleDocx.Create("""
            <w:p><w:r><w:rPr><w:rFonts w:ascii="MissingFace12345" w:hAnsi="MissingFace12345"/></w:rPr>
            <w:t>Sample</w:t></w:r></w:p>
            """);
        DocxConverter.ConvertToPdf(first, options);
        Assert.Contains(diagnostics.MissingFonts, f => f.FontFamily == "MissingFace12345");
        using var second = SampleDocx.Create();
        DocxConverter.ConvertToPdf(second, options);
        Assert.DoesNotContain(diagnostics.MissingFonts, f => f.FontFamily == "MissingFace12345");
    }

    [Fact]
    public void ConcurrentConversionsKeepPaginationIndependent()
    {
        Parallel.For(1, 9, count =>
        {
            var body = string.Join(SampleDocx.Break, Enumerable.Repeat(SampleDocx.Paragraph, count));
            using var input = SampleDocx.Create(body, SampleDocx.PageNumbers);
            var pages = DocxToPdfConverter.Convert(input).Pages;
            Assert.Equal(count, pages.Count);
            Assert.EndsWith($"{count}/{count}", Text(pages[^1]));
        });
    }
}

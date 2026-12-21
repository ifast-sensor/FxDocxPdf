using System.Text;
using Xunit;

namespace FxDocxPdf.Tests;

public class ImageTests
{
    private static string Picture(string crop) =>
        SampleDocx.Image(true).Replace("l=\"25000\" r=\"25000\"", crop);

    [Fact]
    public void ClipsOnlyTheSelectedImageAndRetainsOriginalPixels()
    {
        using var input = SampleDocx.Create(SampleDocx.Image(true) + SampleDocx.Image(false), image: true);
        var page = Assert.Single(DocxToPdfConverter.Convert(input).Pages);
        var first = page.ImageBlocks[0];
        var second = page.ImageBlocks[1];
        Assert.Equal(first.Image.Data, second.Image.Data);
        Assert.Equal(new ImageCrop(.25, 0, .25, 0), first.Image.Crop);
        Assert.Equal(default, second.Image.Crop);
        input.Position = 0;
        var pdf = Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input));
        Assert.Contains("/Width 4 /Height 2", pdf);
        Assert.Equal(1, pdf.Split(" re W n").Length - 1);
        Assert.Contains("72.000 36.000 re W n\n144.000 0 0 36.000", pdf);
        Assert.Contains("/Im0 Do\nQ\nq\n72.000 0 0 36.000", pdf);
    }

    [Theory]
    [InlineData("l='25%' t='50000' b='25000'", 96, 144, -24, -36)]
    [InlineData("l='-50000' r='-50000'", 36, 36, 18, 0)]
    public void MapsCropToBottomLeftCoordinates(string attributes, int width, int height, int dx, int dy)
    {
        using var input = SampleDocx.Create(Picture(attributes), image: true);
        var image = Assert.Single(Assert.Single(DocxToPdfConverter.Convert(input).Pages).ImageBlocks);
        input.Position = 0;
        var pdf = Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input));
        Assert.Contains(FormattableString.Invariant(
            $"{width:F3} 0 0 {height:F3} {image.X + dx:F3} {image.Y + dy:F3} cm"), pdf);
    }

    [Fact]
    public void ZeroCropDoesNotChangeTheGraphicsState()
    {
        using var input = SampleDocx.Create(Picture("l='0' b='0%'"), image: true);
        Assert.DoesNotContain(" re W n", Encoding.Latin1.GetString(DocxConverter.ConvertToPdf(input)));
    }

    [Theory]
    [InlineData("r='100000'")]
    [InlineData("t='75%' b='30%'")]
    [InlineData("l='NaN'")]
    public void RejectsInvalidFrames(string attributes)
    {
        using var input = SampleDocx.Create(Picture(attributes), image: true);
        Assert.Equal(ConversionError.InvalidDocument,
            Assert.Throws<DocxConversionException>(() => DocxConverter.ConvertToPdf(input)).Code);
    }

    [Theory]
    [InlineData("0")]
    [InlineData("1")]
    public void FooterAnchorPreservesCropAndOpacityExactlyOnce(string behind)
    {
        var footer = SampleDocx.Image(true).Replace("<w:p>", "").Replace("</w:p>", "")
            .Replace("wp:inline", "wp:anchor")
            .Replace("<wp:anchor>", $"<wp:anchor behindDoc='{behind}'><wp:positionV relativeFrom='page'><wp:posOffset>127000</wp:posOffset></wp:positionV>")
            .Replace("r:embed=\"img\"/>",
                "r:embed=\"img\"><a:alphaModFix amt=\"50000\"/></a:blip>");
        using var input = SampleDocx.Create(footer: footer, image: true);
        var page = Assert.Single(DocxToPdfConverter.Convert(input).Pages);
        var block = Assert.Single(page.ImageBlocks);
        Assert.Equal(.25, block.Image.Crop.Left);
        Assert.Equal(.5f, block.Image.Alpha);
        Assert.Equal(page.Height - 10 - block.RenderHeight, block.Y);
    }
}

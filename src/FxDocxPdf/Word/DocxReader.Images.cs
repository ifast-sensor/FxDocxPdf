// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace FxDocxPdf;

internal static partial class DocxReader
{
    private static DocxImage? ReadImage(XElement? container, Dictionary<string, string> relationships, ZipArchive archive)
    {
        if (container == null) return null;
        var isAnchor = container.Name == WP + "anchor";
        var isBehindDoc = isAnchor && container.Attribute("behindDoc")?.Value == "1";

        var documentProperties = container.Element(WP + "docPr") ?? container.Descendants(WP + "docPr").FirstOrDefault();
        var imageName = documentProperties?.Attribute("name")?.Value;
        var alternativeText = documentProperties?.Attribute("descr")?.Value
            ?? documentProperties?.Attribute("title")?.Value;

        // Get extent (size in EMUs)
        var extent = container.Element(WP + "extent");
        long widthEmu = 0, heightEmu = 0;
        if (extent != null)
        {
            long.TryParse(extent.Attribute("cx")?.Value, out widthEmu);
            long.TryParse(extent.Attribute("cy")?.Value, out heightEmu);
        }

        // Find the blip (image reference)
        var blip = container.Descendants(A + "blip").FirstOrDefault();
        if (blip == null) return null;

        var rEmbed = blip.Attribute(R + "embed")?.Value;
        if (string.IsNullOrEmpty(rEmbed) || !relationships.TryGetValue(rEmbed, out var target))
            return null;

        // Read image data from archive
        var imagePath = ResolveWordRelationshipTarget(target);
        var imageEntry = archive.GetEntry(imagePath);
        if (imageEntry == null) return null;

        var crop = ReadCrop(blip.Parent?.Element(A + "srcRect"));
        var content = ReadImageContent(imageEntry);
        if (content == null) return null;

        // Read anchor position offsets
        long offsetXEmu = 0, offsetYEmu = 0;
        string? relFromH = null, relFromV = null;
        if (isAnchor)
        {
            var posH = container.Element(WP + "positionH");
            var posV = container.Element(WP + "positionV");
            if (posH != null)
            {
                relFromH = posH.Attribute("relativeFrom")?.Value;
                var off = posH.Element(WP + "posOffset");
                if (off != null) long.TryParse(off.Value, out offsetXEmu);
            }
            if (posV != null)
            {
                relFromV = posV.Attribute("relativeFrom")?.Value;
                var off = posV.Element(WP + "posOffset");
                if (off != null) long.TryParse(off.Value, out offsetYEmu);
            }
        }

        var wrap = isAnchor && container.Element(WP + "wrapTopAndBottom") != null;
        var opacity = blip.Element(A + "alphaModFix")?.Attribute("amt")?.Value;
        var alpha = int.TryParse(opacity, out var amt) ? Math.Clamp(amt / 100000f, 0, 1) : 1f;
        return new DocxImage(content with { Crop = crop, Alpha = alpha }, widthEmu, heightEmu, isAnchor,
            offsetXEmu, offsetYEmu, isBehindDoc, relFromH, relFromV, wrap, imageName, alternativeText, imagePath);
    }

    private static ImageContent? ReadImageContent(ZipArchiveEntry entry)
    {
        var extension = Path.GetExtension(entry.Name).ToLowerInvariant();
        if (extension is not (".jpeg" or ".jpg" or ".png" or ".emf" or ".wmf")) return null;
        using var input = entry.Open();
        using var buffer = new MemoryStream();
        input.CopyTo(buffer);
        var bytes = buffer.GetBuffer().AsSpan(0, (int)buffer.Length);
        return extension switch
        {
            ".emf" => MetafileReader.ReadEmf(bytes),
            ".wmf" => MetafileReader.ReadWmf(bytes),
            ".png" => new ImageContent(buffer.ToArray(), ImageFormat.Png),
            _ => new ImageContent(buffer.ToArray(), ImageFormat.Jpeg)
        };
    }

    private static ImageCrop ReadCrop(XElement? rect)
    {
        if (rect == null) return default;

        // DrawingML uses thousandths of a percent or a literal percentage.
        double Fraction(string name)
        {
            var text = rect.Attribute(name)?.Value.Trim();
            if (text == null) return 0;
            var percent = text.EndsWith('%');
            if (percent) text = text[..^1];
            if (!decimal.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                    CultureInfo.InvariantCulture, out var value))
                throw new InvalidDataException("Invalid image crop.");
            return (double)(value / (percent ? 100 : 100000));
        }

        var crop = new ImageCrop(Fraction("l"), Fraction("t"), Fraction("r"), Fraction("b"));
        if (crop.Width <= 0 || crop.Height <= 0)
            throw new InvalidDataException("Empty image crop.");
        return crop;
    }

    private static string ResolveWordRelationshipTarget(string target)
    {
        return target.StartsWith("/", StringComparison.Ordinal)
            ? target.TrimStart('/')
            : "word/" + target;
    }

    private static string GetRelationshipsPath(string partPath)
    {
        var slashIndex = partPath.LastIndexOf('/');
        if (slashIndex < 0)
            return "_rels/" + partPath + ".rels";

        return partPath.Substring(0, slashIndex) + "/_rels/" + partPath.Substring(slashIndex + 1) + ".rels";
    }
}

using System.IO.Compression;

namespace FxDocxPdf.Tests;

internal static class SampleDocx
{
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";

    public const string Paragraph = "<w:p><w:r><w:t>Sample</w:t></w:r></w:p>";
    public const string Break = """<w:p><w:r><w:br w:type="page"/></w:r></w:p>""";
    public const string PageNumbers = """
        <w:fldSimple w:instr="PAGE"/><w:r><w:t>/</w:t></w:r><w:fldSimple w:instr="NUMPAGES"/>
        """;

    public static MemoryStream Create(string body = Paragraph, string? footer = null, bool image = false,
        string extension = "png", byte[]? data = null)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string path, string value)
            {
                using var writer = new StreamWriter(zip.CreateEntry(path).Open());
                writer.Write(value);
            }

            var footerRef = footer == null ? "" : """<w:footerReference w:type="default" r:id="f"/>""";
            var rels = "";
            var extraTypes = "";
            if (footer != null)
            {
                Add("word/footer1.xml", $"""
                    <w:ftr xmlns:w="{Word}" xmlns:r="{Rel}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <w:p>{footer}</w:p>
                    </w:ftr>
                    """);
                if (image)
                    Add("word/_rels/footer1.xml.rels", $"""<Relationships xmlns="{PackageRel}"><Relationship Id="img" Type="{Rel}/image" Target="media/pixel.{extension}"/></Relationships>""");
                rels += $"""<Relationship Id="f" Type="{Rel}/footer" Target="footer1.xml"/>""";
                extraTypes += """<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>""";
            }
            if (image)
            {
                rels += $"""<Relationship Id="img" Type="{Rel}/image" Target="media/pixel.{extension}"/>""";
                extraTypes += $"""<Default Extension="{extension}" ContentType="image/{extension}"/>""";
                using var output = zip.CreateEntry($"word/media/pixel.{extension}").Open();
                // 4 x 2 RGB pixels.
                output.Write(data ?? Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAGElEQVR4nGNglNIwd9IxZ2DiNVNkQOYAACfBAwtLsEpjAAAAAElFTkSuQmCC"));
            }
            Add("[Content_Types].xml", $"""
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  {extraTypes}
                </Types>
                """);
            Add("_rels/.rels", $"""<Relationships xmlns="{PackageRel}"><Relationship Id="doc" Type="{Rel}/officeDocument" Target="word/document.xml"/></Relationships>""");
            Add("word/_rels/document.xml.rels", $"""<Relationships xmlns="{PackageRel}">{rels}</Relationships>""");
            Add("word/document.xml", $"""
                <w:document xmlns:w="{Word}" xmlns:r="{Rel}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <w:body>{body}<w:sectPr>{footerRef}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>
                </w:document>
                """);
        }
        stream.Position = 0;
        return stream;
    }

    public static string Image(bool crop)
    {
        var rect = crop ? """<a:srcRect l="25000" r="25000"/>""" : "";
        return $"""
            <w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Image"/>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic><pic:blipFill><a:blip r:embed="img"/>{rect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic>
              </a:graphicData></a:graphic>
            </wp:inline></w:drawing></w:r></w:p>
            """;
    }
}

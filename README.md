# FxDocxPdf

FxDocxPdf converts DOCX files to PDF in your .NET application. It works offline.

```csharp
using FxDocxPdf;

DocxConverter.ConvertToPdf("report.docx", "report.pdf");
```

## Requirements

- **Runtime** — .NET 6 or .NET 8. FxDocxPdf uses the .NET base class library and has no external NuGet dependencies.
- **Fonts** — Install the fonts your documents use, or pass TrueType font files through `ConversionOptions.Fonts`. For Chinese text, choose a font that covers the characters in your document.

To use FxDocxPdf from source, reference [FxDocxPdf.csproj](src/FxDocxPdf/FxDocxPdf.csproj) in your project. If your application generates the DOCX, finish writing and close the document before converting it.

## Examples

Compare the DOCX preview in LibreOffice Writer (left) with the PDF from FxDocxPdf (right). Click either file name to download it.

### Bolt tightening report

The chart compares torque and axial load across six tightening runs. The table shows the median and middle 50% of readings at five points. The report uses rounded percentages to keep the original measurements private.

| [Word document](samples/test-report/test-report.docx) | [Converted PDF](samples/test-report/test-report.pdf) |
| --- | --- |
| [![DOCX showing torque and axial load at five rotation positions](samples/test-report/docx.png)](samples/test-report/docx.png) | [![PDF showing the same two curves and five positions](samples/test-report/pdf.png)](samples/test-report/pdf.png) |

### Project brief

This sample pairs a project timeline with a table of milestones and a short decision memo.

| [Word document](samples/project-brief/project-brief.docx) | [Converted PDF](samples/project-brief/project-brief.pdf) |
| --- | --- |
| [![DOCX showing a library renovation schedule](samples/project-brief/docx.png)](samples/project-brief/docx.png) | [![PDF showing the schedule and milestones](samples/project-brief/pdf.png)](samples/project-brief/pdf.png) |

### Vector graphics in EMF and WMF

This simulated motor cycle combines an EMF speed curve with a WMF timing diagram. Open the PDF, zoom in on the curve and try selecting the axis labels **转速** (speed) and **时间** (time). Both drawings retain their vector paths and text. The PNG files below are previews.

| [Word document](samples/vector-graphics/vector-graphics.docx) | [Converted PDF](samples/vector-graphics/vector-graphics.pdf) |
| --- | --- |
| [![Word preview of the EMF motor speed curve and WMF timing diagram](samples/vector-graphics/docx.png)](samples/vector-graphics/docx.png) | [![FxDocxPdf output with the bilingual curve and four operating phases](samples/vector-graphics/pdf.png)](samples/vector-graphics/pdf.png) |

## Fonts and streams

To use a local font file for one conversion, set the key to the family name in the DOCX. Replace the name and path below with your own.

```csharp
using System.Collections.Generic;
using System.IO;
using FxDocxPdf;

var options = new ConversionOptions
{
    Diagnostics = new ConversionDiagnostics(),
    Fonts = new Dictionary<string, byte[]>
    {
        ["Noto Sans SC"] = File.ReadAllBytes("fonts/NotoSansSC-Regular.ttf")
    }
};

using var input = File.OpenRead("report.docx");
byte[] pdf = DocxConverter.ConvertToPdf(input, options);
```

To write directly to a stream, call `DocxConverter.ConvertToPdf(input, output, options)`. Use separate streams. Both stay open after conversion. If the output is seekable, the converter replaces its contents after layout succeeds.

After conversion, check `options.Diagnostics.MissingFonts` for missing font families. A font can still lack individual characters.

For smaller PDFs, set `CompressContentStreams = true`. To override page size or margins, set `PageSize` or `Margins` in points (72 points per inch).

## Error handling

Check `DocxConversionException.Code` to decide how to handle a failure. For debugging, check `InnerException` for the underlying error.

```csharp
try
{
    DocxConverter.ConvertToPdf("report.docx", "report.pdf");
}
catch (DocxConversionException ex) when (ex.Code == ConversionError.InvalidDocument)
{
    Console.Error.WriteLine(ex.Code);
}
```

| Code | Enum member | Meaning |
| ---: | --- | --- |
| 1001 | `UnsupportedInputFormat` | The input path does not end in .docx. |
| 1002 | `InvalidDocument` | The package or main document is invalid. |
| 1003 | `InputReadFailed` | The source file or stream cannot be read. |
| 1004 | `InvalidOptions` | Page, margin or font settings are invalid. |
| 1005 | `InvalidDestination` | The destination is not a PDF path or a distinct writable stream. |
| 1006 | `UnsupportedImageFormat` | An embedded EMF or WMF is malformed or outside the supported subset. |
| 2001 | `RenderingFailed` | A rendering operation failed. |
| 3001 | `OutputWriteFailed` | The destination could not be written. |

Null arguments throw `ArgumentNullException`. The path overload checks file extensions. Stream input is validated as a DOCX package.

## Images

The writer preserves rectangular crops on JPEG, PNG and supported EMF and WMF images. **The full image is still embedded.** If you need to hide sensitive information, edit the image before inserting it into the DOCX.

For EMF and WMF drawings, the writer keeps supported paths as PDF vectors and labels as selectable text. It also accepts one full-frame, uncompressed 24-bit or 32-bit RGB bitmap, including a bitmap underneath vector marks. Labels use the same font settings as body text.

Support covers a subset of drawing records. For example, gradients, patterned brushes, glyph-index text and multiple bitmaps produce `UnsupportedImageFormat` (1006). If a drawing uses unsupported records, export it to PNG before inserting it in Word.

See the [metafile pipeline](docs/metafile-pipeline.svg), [class diagram](docs/metafile-classes.svg) and [supported records and limitations](docs/architecture.md#metafile-support).

## Rendering limits

- Fonts and page breaks can differ from Microsoft Word. Test a few representative documents on the machine that will run the converter.
- The reader supports a subset of WordprocessingML. Unsupported fields, floating objects or vector images may be skipped or rendered approximately. Binary .doc files and password-protected documents are unsupported.
- Use trusted documents. Apply separate input-size, memory and time limits when handling uploads.

## Build and test

Use the .NET 8 SDK or newer. To run both targets, install the .NET 6 and .NET 8 runtimes. Only the test project uses `Microsoft.NET.Test.Sdk`, `xunit` and `xunit.runner.visualstudio`.

```sh
dotnet build FxDocxPdf.sln -c Release
dotnet test FxDocxPdf.sln -c Release
dotnet pack src/FxDocxPdf/FxDocxPdf.csproj -c Release
```

See the [architecture and class diagrams](docs/architecture.md) for a guide to the code.

## Releases

The [GitHub Actions workflow](.github/workflows/publish.yml) builds and tests both targets on branch pushes and pull requests. Use **Run workflow** for a test build without publishing.

To release, update `Version` in the project file, wait for the checks to pass and publish a stable GitHub Release for that commit. Use the exact version prefixed with `v` (for example, `v0.5.0`). The workflow verifies the tag, attaches the package to the release and publishes it to NuGet.org when configured. Drafts, prereleases and tag pushes do not publish packages.

For the initial setup, add a [NuGet Trusted Publishing policy](https://learn.microsoft.com/nuget/nuget-org/trusted-publishing) for owner `ifast-sensor`, repository `FxDocxPdf`, workflow `publish.yml` and environment `release`. Limit the package pattern to `FxDocxPdf` and allow new packages and versions. Set the GitHub Actions repository variable `NUGET_USER` to the NuGet profile name. If a release was published before setup, re-run its original release workflow after configuration.

## License and attribution

FxDocxPdf is licensed under [Apache 2.0](LICENSE). Its DOCX reader, layout engine and PDF writer are adapted from [MiniPdf 0.43.2](https://github.com/mini-software/MiniPdf/tree/7c0c0acbdf12f1be8317456bd182c8cc2e056e51), copyright © 2026 Wei Lin. See [NOTICE](NOTICE) for attribution.

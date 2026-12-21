# FxDocxPdf architecture

`DocxConverter.ConvertToPdf` reads a DOCX package, lays out each page and writes the PDF. All three steps run in `FxDocxPdf.dll` and use the .NET base class library. The [README](../README.md#requirements) covers runtime and font requirements.

![Overview of the converter and image pipeline](architecture.svg)

## Modules and data flow

```mermaid
flowchart TD
    Input["DOCX file or stream"] --> API["DocxConverter.ConvertToPdf"]
    API --> Read["Word · parse package and relationships"]
    Read --> Model["DocxDocument"]
    Read -->|EMF or WMF| Meta["Images · MetafileReader"]
    Meta -->|RGB or ordered drawing| Image["ImageContent + ImageCrop"]
    Read -->|JPEG or PNG| Image
    Image --> Model
    Model --> Layout["Layout · measure text, place tables and paginate"]
    Layout -->|page and block positions| Document["PdfDocument"]
    Document --> Write["Pdf · clip images, embed resources and write xref"]
    Write --> Output["PDF file, byte array or stream"]
```

The arrows show how the data moves. The layout engine calls `DocxReader.Read` and uses the PDF writer’s font metrics to decide where lines and pages break.

## Main types

```mermaid
classDiagram
    direction TB
    class DocxConverter {
        +ConvertToPdf()
    }
    class ConversionOptions {
        +Fonts
        +Margins
        +PageSize
        +Diagnostics
    }
    class DocxReader {
        Read()
        ReadParagraph()
        ReadTable()
        ReadImage()
        ReadImageContent()
        ReadCrop()
    }
    class MetafileReader {
        ReadEmf()
        ReadWmf()
        DecodeBitmap()
    }
    class DocxToPdfConverter {
        Convert()
        RenderParagraph()
        RenderTable()
        ResolvePagePlaceholders()
    }
    class PdfWriter {
        Write()
        WriteImageXObject()
        WriteMetafile()
        BuildContentStream()
        AppendImageBlock()
    }
    DocxConverter ..> ConversionOptions
    ConversionOptions --> ConversionDiagnostics
    ConversionDiagnostics --> MissingFont
    DocxConverter ..> DocxConversionException
    DocxConversionException --> ConversionError
    DocxConverter ..> DocxToPdfConverter : render
    DocxToPdfConverter ..> DocxReader : read
    DocxReader ..> DocxDocument : creates
    DocxDocument *-- DocxElement
    DocxElement <|-- DocxParagraph
    DocxElement <|-- DocxTable
    DocxParagraph *-- DocxRun
    DocxParagraph *-- DocxImage
    DocxReader ..> MetafileReader
    MetafileReader ..> ImageContent : creates
    DocxImage --> ImageContent
    ImageContent *-- ImageCrop
    ImageContent *-- "0..1" MetafileDrawing
    MetafileDrawing *-- MetaCommand
    PdfImageBlock --> ImageContent
    DocxToPdfConverter ..> RenderState
    DocxToPdfConverter ..> PdfDocument : creates
    PdfDocument *-- PdfPage
    PdfPage *-- PdfTextBlock
    PdfPage *-- PdfImageBlock
    DocxConverter ..> PdfWriter : serialize
    PdfWriter ..> PdfDocument : reads
```

## Image handling

1. `DocxReader.ReadImage` resolves each DrawingML relationship and reads `a:srcRect` into four signed fractions. An empty visible rectangle gives `InvalidDocument` (1002).
2. `ReadImageContent` keeps JPEG and PNG bytes. For EMF and WMF, it calls the built-in metafile reader. Unsupported records raise `UnsupportedImageFormat` (1006) during input processing, before the converter writes to the destination.
3. The layout engine sizes the visible frame. Body text, tables, floating images, headers and footers pass the same [ImageContent](../src/FxDocxPdf/Images/ImageContent.cs) to `PdfPage.AddImage`.
4. `PdfWriter` uses an image XObject for pixels or a form XObject for a drawing. Both occupy a unit square before placement. `AppendImageBlock` clips to the visible frame, scales and translates the object and restores the graphics state. Cropping retains the original pixels, paths and text outside the visible area.

## Metafile support

### Data flow

![EMF and WMF from DrawingML input through playback and layout to PDF image and form objects](metafile-pipeline.svg)

The reader walks the records once per image. A plain bitmap takes the existing RGB path. For drawings, the reader keeps the original paint order so a line can cross a background image and a label can cover the line. The form maps the frame to PDF coordinates and flips the vertical axis. Each label has its own local transform to keep its glyphs upright.

### Classes

![MetafileReader, its private playback state, the ordered drawing commands and the PDF writer](metafile-classes.svg)

| Responsibility | Code | What changes here |
| --- | --- | --- |
| Decode records | [EMF](../src/FxDocxPdf/Images/MetafileReader.Emf.cs) and [WMF](../src/FxDocxPdf/Images/MetafileReader.Wmf.cs) | Each format owns its record identifiers, lengths, coordinate order and dispatch. |
| Validate binary fields | [MetafileReader](../src/FxDocxPdf/Images/MetafileReader.cs) | Bounds checks, error code and shared DIB decoding. |
| Track drawing state | [Playback](../src/FxDocxPdf/Images/MetafileReader.Playback.cs) | One state stack and handle table per image. Save and restore the selected objects and transform. |
| Build paths and labels | [Paths](../src/FxDocxPdf/Images/MetafileReader.Paths.cs) and [Text](../src/FxDocxPdf/Images/MetafileReader.Text.cs) | Map logical points, assemble curves, decode characters and interpret alignment. |
| Carry the drawing | [MetafileDrawing](../src/FxDocxPdf/Images/MetafileDrawing.cs) | Retain the frame, ordered commands and optional bitmap. Layout only needs the outer image dimensions. |
| Write PDF | [Form writer](../src/FxDocxPdf/Pdf/PdfWriter.Metafiles.cs), [page content](../src/FxDocxPdf/Pdf/PdfWriter.PageContent.cs) and [resources](../src/FxDocxPdf/Pdf/PdfWriter.cs) | Share font selection, text output, crop and placement with regular page content. |

For example, `Emr.LineTo` reads an X/Y pair of 32-bit integers. `Meta.LineTo` reads Y/X as 16-bit integers. Both call `Playback.Line` and produce the same path representation. Adding another record that maps to an existing command only requires a reader change and tests.

### Supported records and limits

| Area | Supported subset | Limits |
| --- | --- | --- |
| Geometry | Lines, polylines, compound polygons, rectangles, round rectangles, ellipses, arcs, chords and pies. EMF also supports cubic Béziers, 16-bit point records and path brackets. | Arc segments use cubic approximations. |
| Drawing state | Solid and null brushes, predefined pen styles, stock objects, fill rules, save and restore, window and viewport mapping, EMF world transforms and intersecting clips. | Mapping modes 1, 7 and 8. Dash lengths and pen widths under uneven scaling are approximate. A non-placeable WMF drawing requires a window extent or full-frame bitmap. |
| Text | EMF ExtTextOutW/A and WMF TextOut/ExtTextOut. Includes alignment, escapement, explicit advances, text color, opaque backgrounds and clipping. Windows character sets include CP936 and CP950. | Font availability affects metrics and glyph coverage. Positive font heights use an estimated character height. Glyph indices, vertical advances, RTL layout and current-position updates are unsupported. |
| Bitmap | One full-frame SRCCOPY operation with a 40-byte BITMAPINFOHEADER and uncompressed 24-bit BGR or 32-bit BGRX. The reader ignores the fourth byte and handles row order and padding. | Supported operations are [EMR_STRETCHDIBITS](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/89c0d808-0dea-413f-be40-2e9e51fa36ac), [META_STRETCHDIB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/7ebae08d-61ee-4d82-9aa5-9217ba2aa8c1) and META_DIBSTRETCHBLT. |

The reader does not implement EMF+ drawing commands. Dual files can use their standard EMF records if those records are supported. Pattern brushes, gradient fills and other unsupported drawing operations fail with code 1006.

The [vector tests](../tests/FxDocxPdf.Tests/MetafileVectorTests.cs) generate small EMF and WMF charts with labels. The [bitmap tests](../tests/FxDocxPdf.Tests/MetafileTests.cs) also cover combined image and vector output. These generated cases exercise the supported subset. Check representative exports from the applications that produce your documents.

## Where to make a change

| Concern | Starting point | Invariant |
| --- | --- | --- |
| Public entry points | [DocxConverter](../src/FxDocxPdf/DocxConverter.cs) | All overloads share the same stream-based conversion. Callers own the streams. |
| Caller settings | [ConversionOptions](../src/FxDocxPdf/ConversionOptions.cs) | Each conversion gets its own mutable layout settings. |
| DOCX input | [DocxReader](../src/FxDocxPdf/Word/DocxReader.cs) and [document model](../src/FxDocxPdf/Word/DocumentModel.cs) | Keep package and XML details here. Parse page fields before resolving page numbers. |
| Images | [Image reader](../src/FxDocxPdf/Word/DocxReader.Images.cs) and [page content](../src/FxDocxPdf/Pdf/PdfWriter.PageContent.cs) | Keep the visible frame independent of source resolution. |
| Pagination | [Layout](../src/FxDocxPdf/Layout/DocxToPdfConverter.cs) and [tables](../src/FxDocxPdf/Layout/DocxToPdfConverter.Tables.cs) | Repeated headers must not consume or duplicate data rows. Resolve total pages after laying out the body. |
| PDF output | [PdfWriter](../src/FxDocxPdf/Pdf/PdfWriter.cs) and [font discovery](../src/FxDocxPdf/Pdf/PdfWriter.FontDiscovery.cs) | Prefer the exact font face. Byte offsets must remain valid for non-seekable destinations. |
| Regression checks | [ConversionTests](../tests/FxDocxPdf.Tests/ConversionTests.cs), [ImageTests](../tests/FxDocxPdf.Tests/ImageTests.cs), [MetafileTests](../tests/FxDocxPdf.Tests/MetafileTests.cs), [MetafileVectorTests](../tests/FxDocxPdf.Tests/MetafileVectorTests.cs) and [LayoutTests](../tests/FxDocxPdf.Tests/LayoutTests.cs) | Fixtures are generated locally by [SampleDocx](../tests/FxDocxPdf.Tests/SampleDocx.cs). |

The names `DocxReader.*`, `DocxToPdfConverter.*` and `PdfWriter.*` denote partial class files. `RenderState` and `LayoutSettings` are internal implementation details.

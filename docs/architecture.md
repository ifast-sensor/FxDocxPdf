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
    Meta -->|RGB| Image["ImageContent + ImageCrop"]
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
2. `ReadImageContent` keeps JPEG and PNG bytes. [MetafileReader](../src/FxDocxPdf/Images/MetafileReader.cs) accepts a single full-frame bitmap in [EMR_STRETCHDIBITS](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/89c0d808-0dea-413f-be40-2e9e51fa36ac), [META_STRETCHDIB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/7ebae08d-61ee-4d82-9aa5-9217ba2aa8c1) or META_DIBSTRETCHBLT. It requires SRCCOPY, a 40-byte BITMAPINFOHEADER and 24-bit BGR or 32-bit BGRX data. It checks lengths, removes row padding and accounts for row direction. Unsupported records fail with `UnsupportedImageFormat` (1006) before writing the destination.
3. The layout engine sizes the visible frame. Body text, tables, floating images, headers and footers pass the same [ImageContent](../src/FxDocxPdf/Images/ImageContent.cs) to `PdfPage.AddImage`.
4. `PdfWriter.WriteImageXObject` embeds JPEG or compresses RGB data. `AppendImageBlock` saves graphics state, clips to the frame with `re W n`, scales and moves the image with `cm`, draws it and restores state. The bottom fraction determines the vertical offset in PDF coordinates. Clipping preserves the underlying pixels.

## Where to make a change

| Concern | Starting point | Invariant |
| --- | --- | --- |
| Public entry points | [DocxConverter](../src/FxDocxPdf/DocxConverter.cs) | All overloads share the same stream-based conversion. Callers own the streams. |
| Caller settings | [ConversionOptions](../src/FxDocxPdf/ConversionOptions.cs) | Each conversion gets its own mutable layout settings. |
| DOCX input | [DocxReader](../src/FxDocxPdf/Word/DocxReader.cs) and [document model](../src/FxDocxPdf/Word/DocumentModel.cs) | Keep package and XML details here. Parse page fields before resolving page numbers. |
| Images | [Image reader](../src/FxDocxPdf/Word/DocxReader.Images.cs) and [page content](../src/FxDocxPdf/Pdf/PdfWriter.PageContent.cs) | Keep the visible frame independent of source resolution. |
| Pagination | [Layout](../src/FxDocxPdf/Layout/DocxToPdfConverter.cs) and [tables](../src/FxDocxPdf/Layout/DocxToPdfConverter.Tables.cs) | Repeated headers must not consume or duplicate data rows. Resolve total pages after laying out the body. |
| PDF output | [PdfWriter](../src/FxDocxPdf/Pdf/PdfWriter.cs) and [font discovery](../src/FxDocxPdf/Pdf/PdfWriter.FontDiscovery.cs) | Prefer the exact font face. Byte offsets must remain valid for non-seekable destinations. |
| Regression checks | [ConversionTests](../tests/FxDocxPdf.Tests/ConversionTests.cs), [ImageTests](../tests/FxDocxPdf.Tests/ImageTests.cs), [MetafileTests](../tests/FxDocxPdf.Tests/MetafileTests.cs) and [LayoutTests](../tests/FxDocxPdf.Tests/LayoutTests.cs) | Fixtures are generated locally by [SampleDocx](../tests/FxDocxPdf.Tests/SampleDocx.cs). |

The names `DocxReader.*`, `DocxToPdfConverter.*` and `PdfWriter.*` denote partial class files. `RenderState` and `LayoutSettings` are internal implementation details.

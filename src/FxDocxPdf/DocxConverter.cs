using System.Xml;

namespace FxDocxPdf;

/// <summary>Converts DOCX packages to PDF without launching an office application.</summary>
public static class DocxConverter
{
    /// <summary>Renders the complete document before opening the destination file.</summary>
    public static void ConvertToPdf(string inputPath, string outputPath, ConversionOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(outputPath);
        if (!string.Equals(Path.GetExtension(outputPath), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new DocxConversionException(ConversionError.InvalidDestination);

        var data = ConvertToPdf(inputPath, options);
        try
        {
            File.WriteAllBytes(outputPath, data);
        }
        catch (Exception e) when (IsIoFailure(e))
        {
            throw new DocxConversionException(ConversionError.OutputWriteFailed, e);
        }
    }

    public static byte[] ConvertToPdf(string inputPath, ConversionOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(inputPath);
        if (!string.Equals(Path.GetExtension(inputPath), ".docx", StringComparison.OrdinalIgnoreCase))
            throw new DocxConversionException(ConversionError.UnsupportedInputFormat);

        try
        {
            using var input = File.OpenRead(inputPath);
            return ConvertToPdf(input, options);
        }
        catch (Exception e) when (IsIoFailure(e))
        {
            throw new DocxConversionException(ConversionError.InputReadFailed, e);
        }
    }

    public static byte[] ConvertToPdf(Stream input, ConversionOptions? options = null)
    {
        using var output = new MemoryStream();
        ConvertToPdf(input, output, options);
        return output.ToArray();
    }

    /// <summary>Reads a DOCX package and replaces the PDF output. Both streams stay open.</summary>
    public static void ConvertToPdf(Stream input, Stream output, ConversionOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(output);
        if (!input.CanRead) throw new DocxConversionException(ConversionError.InputReadFailed);
        if (!output.CanWrite || ReferenceEquals(input, output))
            throw new DocxConversionException(ConversionError.InvalidDestination);

        options ??= new ConversionOptions();
        options.Diagnostics?.Reset();
        var layout = options.CreateLayout();
        // Finish reading and laying out the DOCX before touching an existing destination.
        var document = Render(input, layout);
        try
        {
            if (output.CanSeek)
            {
                output.Position = 0;
                if (output.Length != 0) output.SetLength(0);
            }
            new PdfWriter(output, options).Write(document);
        }
        catch (Exception e) when (IsIoFailure(e))
        {
            throw new DocxConversionException(ConversionError.OutputWriteFailed, e);
        }
        catch (Exception e) when (IsRenderingFailure(e))
        {
            throw new DocxConversionException(ConversionError.RenderingFailed, e);
        }
    }

    private static PdfDocument Render(Stream input, DocxToPdfConverter.LayoutSettings layout)
    {
        try
        {
            return DocxToPdfConverter.Convert(input, layout);
        }
        catch (Exception e) when (e is InvalidDataException or XmlException or EndOfStreamException)
        {
            throw new DocxConversionException(ConversionError.InvalidDocument, e);
        }
        catch (Exception e) when (IsIoFailure(e))
        {
            throw new DocxConversionException(ConversionError.InputReadFailed, e);
        }
        catch (Exception e) when (IsRenderingFailure(e))
        {
            throw new DocxConversionException(ConversionError.RenderingFailed, e);
        }
    }

    private static bool IsIoFailure(Exception e) =>
        e is IOException or UnauthorizedAccessException or NotSupportedException or ObjectDisposedException;

    private static bool IsRenderingFailure(Exception e) =>
        e is ArgumentException or InvalidOperationException or FormatException or ArithmeticException or IndexOutOfRangeException;
}

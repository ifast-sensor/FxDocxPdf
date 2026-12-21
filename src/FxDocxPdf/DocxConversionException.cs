namespace FxDocxPdf;

/// <summary>Stable codes for callers. Do not infer an error from exception text.</summary>
public enum ConversionError
{
    UnsupportedInputFormat = 1001,
    InvalidDocument = 1002,
    InputReadFailed = 1003,
    InvalidOptions = 1004,
    InvalidDestination = 1005,
    UnsupportedImageFormat = 1006,
    RenderingFailed = 2001,
    OutputWriteFailed = 3001
}

/// <summary>A DOCX conversion failure. Use Code for localization and InnerException for diagnostics.</summary>
public sealed class DocxConversionException : Exception
{
    public ConversionError Code { get; }

    internal DocxConversionException(ConversionError code, Exception? cause = null)
        : base($"FxDocxPdf {(int)code} ({code})", cause) => Code = code;
}

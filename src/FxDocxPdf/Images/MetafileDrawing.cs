using System.Numerics;

namespace FxDocxPdf;

// Ordered marks in device coordinates (Y increases downwards). A text block's
// local coordinates are Y-up, as in the regular document text renderer.
internal sealed record MetafileDrawing(Vector2 Origin, Vector2 Size, IReadOnlyList<MetaCommand> Commands,
    ImageContent? Bitmap);
internal abstract record MetaCommand;
internal sealed record MetaSave(bool Restore) : MetaCommand;
internal sealed record MetaBitmap : MetaCommand;

internal enum MetaHorizontal { Left, Center, Right }
internal enum MetaVertical { Top, Baseline, Bottom }
internal sealed record MetaText(PdfTextBlock Block, Matrix3x2 Matrix, MetaHorizontal Horizontal, MetaVertical Vertical,
    PdfColor? Background, float[]? Advances) : MetaCommand;

internal enum MetaCap { Flat, Round, Square }
internal enum MetaJoin { Miter, Round, Bevel }
internal enum MetaStroke { Solid, Dash, Dot, DashDot, DashDotDot, None }
internal sealed record MetaPen(PdfColor Color, float Width, MetaStroke Stroke = MetaStroke.Solid,
    MetaCap Cap = MetaCap.Round, MetaJoin Join = MetaJoin.Round, float Miter = 10);

internal enum MetaVerb { Move, Line, Curve, Close }
internal readonly record struct MetaPoint(MetaVerb Verb, Vector2 End = default,
    Vector2 Control1 = default, Vector2 Control2 = default);
internal sealed record MetaPath(IReadOnlyList<MetaPoint> Points, MetaPen? Pen, PdfColor? Fill,
    bool EvenOdd = false, bool Clip = false) : MetaCommand;

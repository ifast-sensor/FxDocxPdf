using System.Globalization;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    // PDF numbers use a decimal point, no exponent and a single spelling for zero.
    private static string Coordinate(double value) =>
        value == 0 ? "0" : value.ToString("0.##############", CultureInfo.InvariantCulture);

    // A form occupies the same unit square as a PDF image. Word placement,
    // opacity and cropping therefore work identically for both kinds of XObject.
    private void WriteMetafile(int number, MetafileDrawing drawing, int bitmapNumber, FontResources resources)
    {
        var sb = new StringBuilder();
        var origin = drawing.Origin;
        var size = drawing.Size;
        sb.Append($"{Coordinate(1d / size.X)} 0 0 {Coordinate(-1d / size.Y)} " +
            $"{Coordinate(-origin.X / (double)size.X)} {Coordinate(1 + origin.Y / (double)size.Y)} cm\n");

        foreach (var command in drawing.Commands)
        {
            switch (command)
            {
                case MetaSave save: sb.Append(save.Restore ? "Q\n" : "q\n"); break;
                case MetaPath path: AppendPath(sb, path); break;
                case MetaText label: AppendLabel(sb, label, resources); break;
                case MetaBitmap:
                    sb.Append(CultureInfo.InvariantCulture,
                        $"q\n{size.X:0.###} 0 0 {-size.Y:0.###} {origin.X:0.###} {origin.Y + size.Y:0.###} cm\n/Bm Do\nQ\n");
                    break;
            }
        }
        if (drawing.Bitmap != null) WriteImageXObject(bitmapNumber, drawing.Bitmap, 0);
        byte[] content = Encoding.Latin1.GetBytes(sb.ToString());
        if (_options.CompressContentStreams) content = CompressToZlib(content);
        _objectOffsets[number] = Position;
        WriteRaw($"{number} 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 1 1]\n");
        WriteRaw("/Group << /S /Transparency /I true /CS /DeviceRGB >>\n/Resources <<\n");
        WriteFontResources(resources.Fonts);
        if (drawing.Bitmap != null) WriteRaw($"/XObject << /Bm {bitmapNumber} 0 R >>\n");
        WriteRaw($">>\n/Length {content.Length}");
        if (_options.CompressContentStreams) WriteRaw(" /Filter /FlateDecode");
        WriteRaw(" >>\nstream\n");
        WriteBytes(content);
        WriteRaw("\nendstream\nendobj\n");
    }

    private static void AppendColor(StringBuilder sb, PdfColor color, bool stroke = false) =>
        sb.Append(CultureInfo.InvariantCulture,
            $"{color.R:F4} {color.G:F4} {color.B:F4} {(stroke ? "RG" : "rg")}\n");

    private static void AppendPath(StringBuilder sb, MetaPath path)
    {
        if (!path.Clip && path.Pen == null && path.Fill == null) return;
        if (path.Pen is { } pen)
        {
            AppendColor(sb, pen.Color, true);
            sb.Append(CultureInfo.InvariantCulture, $"{pen.Width:0.######} w\n{(int)pen.Cap} J\n{(int)pen.Join} j\n{pen.Miter:0.###} M\n");
            ReadOnlySpan<int> pattern = pen.Stroke switch
            {
                MetaStroke.Dash => [4, 2],
                MetaStroke.Dot => [1, 2],
                MetaStroke.DashDot => [4, 2, 1, 2],
                MetaStroke.DashDotDot => [4, 2, 1, 2, 1, 2],
                _ => []
            };
            sb.Append('[');
            foreach (int d in pattern)
                sb.Append(CultureInfo.InvariantCulture, $"{d * Math.Max(0.001f, pen.Width):0.######} ");
            sb.Append("] 0 d\n");
        }
        if (path.Fill is { } color) AppendColor(sb, color);
        foreach (var p in path.Points)
        {
            if (p.Verb == MetaVerb.Close) { sb.Append("h\n"); continue; }
            if (p.Verb == MetaVerb.Curve)
                sb.Append(CultureInfo.InvariantCulture,
                    $"{p.Control1.X:0.####} {p.Control1.Y:0.####} {p.Control2.X:0.####} {p.Control2.Y:0.####} ");
            sb.Append(CultureInfo.InvariantCulture, $"{p.End.X:0.####} {p.End.Y:0.####} ");
            sb.Append(p.Verb switch { MetaVerb.Move => "m\n", MetaVerb.Curve => "c\n", _ => "l\n" });
        }
        if (path.Clip) sb.Append(path.EvenOdd ? "W* n\n" : "W n\n");
        else if (path.Fill == null) sb.Append("S\n");
        else
        {
            sb.Append(path.Pen == null ? 'f' : 'B');
            sb.Append(path.EvenOdd ? "*\n" : "\n");
        }
    }

    private static void AppendLabel(StringBuilder sb, MetaText label, FontResources resources)
    {
        var (fonts, slots, names) = resources;
        var block = label.Block;
        EmbeddedFontInfo? face = null;
        if (block.PreferredFontName != null && names.TryGetValue(block.PreferredFontName, out int slot))
            face = fonts[slot];
        else if (block.Text.Any(c => !IsWinAnsiHandled(c)) && slots.TryGetValue(block.Text[0], out slot))
            face = fonts[slot];
        double width = label.Advances?.Sum(v => (double)v)
            ?? (face != null ? MeasureEmbeddedFontWidth(block.Text, block.FontSize, face)
                : MeasureTextWidth(block.Text, block.FontSize, bold: block.Bold));
        float ascent = block.FontSize * (face?.Ascent ?? 800) / 1000f;
        float descent = block.FontSize * (face?.Descent ?? -200) / 1000f;
        double x = label.Horizontal switch { MetaHorizontal.Right => -width, MetaHorizontal.Center => -width / 2, _ => 0 };
        float y = label.Vertical switch { MetaVertical.Bottom => -descent, MetaVertical.Baseline => 0, _ => -ascent };
        var m = label.Matrix;
        sb.Append(CultureInfo.InvariantCulture,
            $"q\n{Coordinate(m.M11)} {Coordinate(m.M12)} {Coordinate(m.M21)} {Coordinate(m.M22)} {m.M31:0.####} {m.M32:0.####} cm\n");
        sb.Append(CultureInfo.InvariantCulture, $"1 0 0 1 {x:0.####} {y:0.####} cm\n[] 0 d\n");
        if (label.Background is { } background)
        {
            AppendColor(sb, background);
            sb.Append(CultureInfo.InvariantCulture, $"0 {descent:0.###} {width:0.###} {ascent - descent:0.###} re f\n");
        }

        if (label.Advances == null)
            AppendTextBlocks(sb, [block], resources);
        else
        {
            // Position complete Unicode scalars. Distances are in the text's local
            // frame, so the same advances work for rotated and scaled labels.
            int index = 0;
            foreach (var rune in block.Text.EnumerateRunes())
            {
                var glyph = new PdfTextBlock(rune.ToString(), 0, 0, block.FontSize, block.Color,
                    bold: block.Bold, italic: block.Italic, underline: block.Underline,
                    preferredFontName: block.PreferredFontName, strikethrough: block.Strikethrough);
                AppendTextBlocks(sb, [glyph], resources);
                sb.Append(CultureInfo.InvariantCulture, $"1 0 0 1 {label.Advances[index++]:0.####} 0 cm\n");
            }
        }
        sb.Append("Q\n");
    }
}

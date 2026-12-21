using System.Numerics;
using System.Text;

namespace FxDocxPdf;

internal static partial class MetafileReader
{
    private sealed partial class Playback
    {
        private static readonly Encoding Utf16 = new UnicodeEncoding(false, false, true);

        // Use the selected LOGFONT character set, independent of the host locale.
        // No process-wide Encoding.RegisterProvider call is needed.
        private static Encoding Ansi(int charset)
        {
            int codepage = charset switch
            {
                0 or 1 => 1252, 128 => 932, 129 => 949, 134 => 936, 136 => 950,
                161 => 1253, 162 => 1254, 163 => 1258, 177 => 1255, 178 => 1256,
                186 => 1257, 204 => 1251, 222 => 874, 238 => 1250, 255 => 437,
                _ => throw Unsupported()
            };
            return CodePagesEncodingProvider.Instance.GetEncoding(codepage,
                EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback) ?? throw Unsupported();
        }

        private static string Decode(ReadOnlySpan<byte> data, Encoding encoding)
        {
            try { return encoding.GetString(data); }
            catch (DecoderFallbackException) { throw Unsupported(); }
        }

        private static Font ReadFont(ReadOnlySpan<byte> r, bool wide)
        {
            int height = wide ? Int(r, 0) : Short(r, 0);
            int angle = wide ? Int(r, 8) : Short(r, 4);
            int weight = wide ? Int(r, 16) : Short(r, 8);
            int flags = wide ? 20 : 10;
            int charset = r[flags + 3];
            var nameBytes = r[(flags + 8)..];
            string name;
            if (wide)
            {
                int end = 0;
                while (end < 64 && Word(nameBytes, end) != 0) end += 2;
                name = Decode(nameBytes[..end], Utf16);
            }
            else
            {
                int end = nameBytes.IndexOf((byte)0);
                if (end >= 0) nameBytes = nameBytes[..end];
                Require(nameBytes.Length <= 32);
                name = Decode(nameBytes, Ansi(charset));
            }
            Require(height is >= -1000000 and <= 1000000);
            float em = height == 0 ? 12 : height < 0 ? -height : height * 0.83f;
            return new(name.Length == 0 ? null : name, em, angle % 3600, charset, weight >= 600,
                r[flags] != 0, r[flags + 1] != 0, r[flags + 2] != 0);
        }

        private void EmfText(ReadOnlySpan<byte> r, bool wide)
        {
            int count = Int(r, 44), offset = Int(r, 48), flags = Int(r, 52), dx = Int(r, 72);
            int step = wide ? 2 : 1;
            Require(count >= 0 && count <= (r.Length - 76) / step);
            if (count == 0)
            {
                Text(Point(r, 36), "", flags, Point(r, 56), Point(r, 64), null);
                return;
            }
            Require(offset >= 76 && offset <= r.Length - count * step);
            var encoding = wide ? Utf16 : Ansi(_dc.Font.Charset);
            string text = Decode(r.Slice(offset, count * step), encoding);
            float[]? advances = null;
            if (dx != 0)
            {
                Require(dx >= 76 && dx <= r.Length && count <= (r.Length - dx) / 4 &&
                    (dx >= offset + count * step || dx + count * 4 <= offset));
                advances = Advances(r[dx..], count, text, encoding, wide);
            }
            Text(Point(r, 36), text, flags, Point(r, 56), Point(r, 64), advances);
        }

        private void WmfText(ReadOnlySpan<byte> r, bool extended)
        {
            int count = Word(r, extended ? 10 : 6);
            int flags = extended ? Word(r, 12) : 0;
            bool rect = (flags & 6) != 0;
            int start = extended ? (rect ? 22 : 14) : 8;
            int end = start + ((count + 1) & ~1);
            Require(extended ? end == r.Length || end + count * 2 == r.Length : end + 4 == r.Length);
            var encoding = Ansi(_dc.Font.Charset);
            string text = Decode(r.Slice(start, count), encoding);
            var advances = extended && end < r.Length ? Advances(r[end..], count, text, encoding, false) : null;
            Text(Yx(r, extended ? 6 : end), text, flags,
                rect ? Point(r, 14, true) : default, rect ? Point(r, 18, true) : default, advances);
        }

        private float[] Advances(ReadOnlySpan<byte> data, int count, string text, Encoding encoding, bool wide)
        {
            // GDI distances are per input byte (ANSI) or UTF-16 code unit.
            // Keep surrogate pairs and multi-byte characters together.
            var result = new List<float>();
            int index = 0;
            foreach (var rune in text.EnumerateRunes())
            {
                int units = wide ? rune.Utf16SequenceLength : encoding.GetByteCount(rune.ToString());
                Require(index + units <= count);
                float delta = 0;
                for (int j = 0; j < units; j++, index++)
                    delta += _emf ? Int(data, index * 4) : Short(data, index * 2);
                result.Add(delta);
            }
            Require(index == count);
            return result.ToArray();
        }

        private void TextAlign(int flags)
        {
            Require((flags & ~30) == 0);
            _dc.Horizontal = (flags & 6) switch
            {
                0 => MetaHorizontal.Left, 2 => MetaHorizontal.Right, 6 => MetaHorizontal.Center,
                _ => throw Unsupported()
            };
            _dc.Vertical = (flags & 24) switch
            {
                0 => MetaVertical.Top, 8 => MetaVertical.Bottom, 24 => MetaVertical.Baseline,
                _ => throw Unsupported()
            };
        }

        private void Text(Vector2 at, string text, int flags, Vector2 a, Vector2 b, float[]? advances)
        {
            // Opaque/clip rectangles and the language hint are safe for character
            // strings. Glyph indices, vertical advances and RTL need separate layout.
            Require(!_recording && (flags & ~0x1006) == 0);
            bool clip = (flags & 4) != 0;
            if ((flags & 2) != 0)
                _commands.Add(new MetaPath(Box(a, b), null, _dc.Background));
            if (clip)
            {
                Save();
                ClipBox(a, b);
            }
            if (text.Length != 0)
            {
                var font = _dc.Font;
                var block = new PdfTextBlock(text, 0, 0, font.Height, _dc.Text, bold: font.Bold, italic: font.Italic,
                    underline: font.Underline, preferredFontName: font.Name, strikethrough: font.Strike);
                var matrix = Matrix3x2.CreateScale(1, -1) * Matrix3x2.CreateRotation(-font.Angle * MathF.PI / 1800)
                    * Matrix3x2.CreateTranslation(at) * Transform;
                Valid(matrix.Translation);
                Valid(new(matrix.M11, matrix.M12));
                Valid(new(matrix.M21, matrix.M22));
                _commands.Add(new MetaText(block, matrix, _dc.Horizontal, _dc.Vertical,
                    _dc.Opaque ? _dc.Background : null, advances));
            }
            if (clip) Restore(-1);
        }
    }
}

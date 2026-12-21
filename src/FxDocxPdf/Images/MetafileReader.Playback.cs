using System.Numerics;

namespace FxDocxPdf;

internal static partial class MetafileReader
{
    private sealed record Brush(PdfColor? Color);
    private sealed record Font(string? Name = null, float Height = 12, int Angle = 0, int Charset = 0,
        bool Bold = false, bool Italic = false, bool Underline = false, bool Strike = false);

    // Selected objects and mapping are saved by SaveDC. The handle table and
    // the path being constructed belong to the metafile, outside that stack.
    private sealed record State
    {
        public MetaPen? Pen = new(PdfColor.Black, 0);
        public PdfColor? Fill = PdfColor.White;
        public Font Font = new();
        public PdfColor Text = PdfColor.Black, Background = PdfColor.White;
        public bool Opaque = true, EvenOdd = true, Clockwise;
        public MetaHorizontal Horizontal;
        public MetaVertical Vertical;
        public bool Clipped;
        public float Miter = 10;
        public Vector2 Current, WindowOrigin, ViewOrigin;
        public Vector2? WindowSize, ViewSize;
        public Matrix3x2 World = Matrix3x2.Identity;
        public int MapMode = 1;
    }

    private sealed partial class Playback
    {
        private readonly bool _emf;
        private readonly List<MetaCommand> _commands = new();
        private readonly Stack<State> _saved = new();
        private readonly Dictionary<int, object> _objects = new();
        private int _nextHandle;
        private State _dc = new();
        private Vector2 _origin, _size;
        private ImageContent? _bitmap;

        public Playback(Frame? frame, bool emf)
        {
            _emf = emf;
            if (frame is not { } f) return;
            _origin = new(f.Left, f.Top);
            // EMF bounds include the last device pixel. A placeable WMF uses edges.
            int extra = emf ? 1 : 0;
            _size = new((long)f.Right - f.Left + extra, (long)f.Bottom - f.Top + extra);
        }

        public ImageContent Finish()
        {
            Require(_path == null && !_recording);
            if (_bitmap != null && _commands.Count == 1) return _bitmap;
            Require(_size.X > 0 && _size.Y > 0 &&
                    _commands.Any(c => c is MetaPath { Clip: false } or MetaText or MetaBitmap));
            if (_saved.Count > 0) Restore(1);
            return new ImageContent(Array.Empty<byte>(), ImageFormat.Metafile)
            {
                Drawing = new(_origin, _size, _commands, _bitmap)
            };
        }

        public void CheckWmfBitmapFrame(int x, int y, int w, int h)
        {
            Require(w > 0 && h > 0);
            if (_size == default)
            {
                Require(x == 0 && y == 0);
                _size = new(w, h);
            }
            Require(Vector2.DistanceSquared(Map(new(x, y)), _origin) < 0.0001f &&
                Vector2.DistanceSquared(Map(new(x + w, y + h)), _origin + _size) < 0.0001f);
        }

        public void Bitmap(ImageContent bitmap)
        {
            Require(_bitmap == null && !_recording && (!_emf || Transform == Matrix3x2.Identity));
            _bitmap = bitmap;
            _commands.Add(new MetaBitmap());
        }

        private void Save()
        {
            Require(_saved.Count < 256);
            _saved.Push(_dc with { });
            _commands.Add(new MetaSave(false));
        }

        private void Restore(int level)
        {
            Require(level != 0 && level >= -_saved.Count && level <= _saved.Count);
            int keep = level < 0 ? _saved.Count + level : level - 1;
            while (_saved.Count > keep)
            {
                _dc = _saved.Pop();
                _commands.Add(new MetaSave(true));
            }
        }

        private void MapMode(int mode)
        {
            Require(mode is 1 or 7 or 8);
            _dc.MapMode = mode;
        }

        private static int Mode(int mode) => mode is 1 or 2 ? mode : throw Unsupported();

        private void ClipBox(Vector2 a, Vector2 b) => Paint(Box(a, b), false, false, true);

        private static Vector2 Extent(Vector2 v)
        {
            Require(v.X != 0 && v.Y != 0);
            return v;
        }

        private void WindowSize(Vector2 size)
        {
            _dc.WindowSize = Extent(size);
            if (!_emf && _size == default)
                _size = Vector2.Abs(size);
        }

        private Matrix3x2 Transform
        {
            get
            {
                var scale = Vector2.One;
                var offset = _dc.ViewOrigin;
                if (_dc.WindowSize is { } window && (!_emf || _dc.MapMode >= 7))
                {
                    var viewport = _dc.ViewSize ?? (_emf ? window : _size);
                    scale = viewport / window;
                    if (_dc.MapMode == 7)
                    {
                        float uniform = Math.Min(Math.Abs(scale.X), Math.Abs(scale.Y));
                        scale = new(MathF.CopySign(uniform, scale.X), MathF.CopySign(uniform, scale.Y));
                    }
                    if (!_emf && _dc.ViewSize == null)
                    {
                        offset += _origin;
                        if (scale.X < 0) offset.X += _size.X;
                        if (scale.Y < 0) offset.Y += _size.Y;
                    }
                }
                return _dc.World * Matrix3x2.CreateScale(scale)
                    * Matrix3x2.CreateTranslation(offset - _dc.WindowOrigin * scale);
            }
        }

        private static Vector2 Valid(Vector2 p)
        {
            Require(float.IsFinite(p.X) && float.IsFinite(p.Y) &&
                Math.Abs(p.X) <= 1e10f && Math.Abs(p.Y) <= 1e10f);
            return p;
        }

        private Vector2 Map(Vector2 p) => Valid(Vector2.Transform(p, Transform));

        private static PdfColor Color(int value)
        {
            Require((value & 0xff000000) == 0);
            return PdfColor.FromRgb((byte)value, (byte)(value >> 8), (byte)(value >> 16));
        }

        private static MetaPen Pen(int style, int width, int color)
        {
            Require(width >= 0);
            var stroke = (style & 0xf) switch
            {
                0 or 6 => MetaStroke.Solid, // approximate PS_INSIDEFRAME
                1 => MetaStroke.Dash, 2 => MetaStroke.Dot, 3 => MetaStroke.DashDot,
                4 => MetaStroke.DashDotDot, 5 => MetaStroke.None,
                _ => throw Unsupported()
            };
            var cap = (style & 0xf00) switch
            {
                0 => MetaCap.Round, 0x100 => MetaCap.Square, 0x200 => MetaCap.Flat,
                _ => throw Unsupported()
            };
            var join = (style & 0xf000) switch
            {
                0 => MetaJoin.Round, 0x1000 => MetaJoin.Bevel, 0x2000 => MetaJoin.Miter,
                _ => throw Unsupported()
            };
            return new(Color(color), width, stroke, cap, join);
        }

        private static Brush MakeBrush(int style, int color) => style switch
        {
            0 => new(Color(color)),
            1 => new(null),
            _ => throw Unsupported()
        };

        private void Create(int id, object value)
        {
            if (!_emf)
            {
                // WMF allocates the first free slot, including holes from DeleteObject.
                while (_objects.ContainsKey(_nextHandle)) _nextHandle++;
                id = _nextHandle++;
            }
            Require(id >= (_emf ? 1 : 0) && id < (_emf ? 65536 : 32768) && _objects.TryAdd(id, value));
        }

        private void Delete(int id)
        {
            Require(_objects.Remove(id));
            if (!_emf) _nextHandle = Math.Min(id, _nextHandle);
        }

        private void Select(int id)
        {
            object? value;
            if (id < 0)
            {
                int stock = id & (_emf ? int.MaxValue : 0x7fff);
                value = stock switch
                {
                    >= 0 and <= 4 => new Brush(new PdfColor(1 - stock / 4f, 1 - stock / 4f, 1 - stock / 4f)),
                    5 => new Brush(null),
                    6 => new MetaPen(PdfColor.White, 0),
                    7 => new MetaPen(PdfColor.Black, 0),
                    8 => new MetaPen(PdfColor.Black, 0, MetaStroke.None),
                    10 or 11 or 12 or 13 or 14 or 16 or 17 => new Font(),
                    _ => throw Unsupported()
                };
            }
            else Require(_objects.TryGetValue(id, out value));
            switch (value)
            {
                case MetaPen pen: _dc.Pen = pen.Stroke == MetaStroke.None ? null : pen; break;
                case Brush brush: _dc.Fill = brush.Color; break;
                case Font font: _dc.Font = font; break;
                default: throw Unsupported();
            }
        }
    }
}

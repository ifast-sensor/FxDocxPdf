using System.Numerics;

namespace FxDocxPdf;

internal static partial class MetafileReader
{
    private sealed partial class Playback
    {
        private List<MetaPoint>? _path;
        private bool _recording;
        private bool _continueFigure;

        private void BeginPath()
        {
            Require(!_recording);
            _recording = true;
            _continueFigure = false;
            _path = new();
        }

        private void EndPath()
        {
            Require(_recording);
            _recording = false;
        }

        private void DrawPath(bool stroke, bool fill, bool clip = false)
        {
            Require(!_recording && _path != null);
            Paint(_path!, stroke, fill, clip);
            _path = null;
        }

        private void Paint(List<MetaPoint> points, bool stroke, bool fill, bool clip = false)
        {
            if (_recording && !clip)
            {
                _path!.AddRange(points);
                _continueFigure = false;
                return;
            }
            var pen = stroke ? _dc.Pen : null;
            if (pen != null)
            {
                var axis = Vector2.TransformNormal(Vector2.UnitX, Transform);
                float width = pen.Width == 0 ? 1 : Valid(axis).Length() * pen.Width;
                Require(float.IsFinite(width) && width <= 1e10f);
                pen = pen with { Width = width, Miter = _dc.Miter };
            }
            if (clip) _dc.Clipped = true;
            _commands.Add(new MetaPath(points, pen, fill ? _dc.Fill : null, _dc.EvenOdd, clip));
        }

        private void Move(Vector2 p)
        {
            _dc.Current = p;
            _continueFigure = false;
        }

        private void Line(Vector2 end)
        {
            if (_recording)
            {
                if (!_continueFigure) _path!.Add(new(MetaVerb.Move, Map(_dc.Current)));
                _path!.Add(new(MetaVerb.Line, Map(end)));
                _continueFigure = true;
            }
            else Paint([new(MetaVerb.Move, Map(_dc.Current)), new(MetaVerb.Line, Map(end))], true, false);
            _dc.Current = end;
        }

        private static Vector2 Point(ReadOnlySpan<byte> r, int offset, bool small = false) =>
            small ? new(Short(r, offset), Short(r, offset + 2)) : new(Int(r, offset), Int(r, offset + 4));

        private void Poly(ReadOnlySpan<byte> data, int count, bool small, bool polygon,
            bool bezier = false, bool extend = false, List<MetaPoint>? compound = null)
        {
            int step = small ? 4 : 8;
            Require(count >= (extend ? 1 : 2) && count <= data.Length / step);
            int start = extend ? 0 : 1;
            if (bezier) Require((count - start) % 3 == 0);
            var points = compound ?? new List<MetaPoint>();
            var first = extend ? _dc.Current : Point(data, 0, small);
            if (!extend || !_recording || !_continueFigure)
                points.Add(new(MetaVerb.Move, Map(first)));
            for (int i = start; i < count; i += bezier ? 3 : 1)
            {
                var p = Map(Point(data, i * step, small));
                if (bezier)
                    points.Add(new(MetaVerb.Curve, Map(Point(data, (i + 2) * step, small)),
                        p, Map(Point(data, (i + 1) * step, small))));
                else points.Add(new(MetaVerb.Line, p));
            }
            if (polygon) points.Add(new(MetaVerb.Close));
            if (compound == null) Paint(points, true, polygon);
            if (extend)
            {
                _dc.Current = Point(data, (count - 1) * step, small);
                _continueFigure = _recording;
            }
        }

        private void MultiPoly(ReadOnlySpan<byte> data, int groups, int total, bool small, bool polygon)
        {
            int word = _emf ? 4 : 2;
            int step = small ? 4 : 8;
            Require(groups > 0 && groups <= data.Length / word);
            int offset = groups * word;
            Require((data.Length - offset) % step == 0 && (!_emf || total == (data.Length - offset) / step));
            var points = new List<MetaPoint>();
            for (int i = 0; i < groups; i++)
            {
                int count = _emf ? Int(data, i * word) : Word(data, i * word);
                Poly(data[offset..], count, small, polygon, compound: points);
                offset += count * step;
            }
            Require(offset == data.Length);
            Paint(points, true, polygon);
        }

        private List<MetaPoint> Box(Vector2 a, Vector2 b) =>
        [
            new(MetaVerb.Move, Map(a)), new(MetaVerb.Line, Map(new(b.X, a.Y))),
            new(MetaVerb.Line, Map(b)), new(MetaVerb.Line, Map(new(a.X, b.Y))), new(MetaVerb.Close)
        ];

        private void Rectangle(Vector2 a, Vector2 b, Vector2 corner)
        {
            var radius = Vector2.Min(Vector2.Abs(b - a), Vector2.Abs(corner)) / 2;
            if (radius.X == 0 || radius.Y == 0)
            {
                Paint(Box(a, b), true, true);
                return;
            }
            var min = Vector2.Min(a, b);
            var max = Vector2.Max(a, b);
            var points = new List<MetaPoint>();
            for (int i = 0; i < 4; i++)
            {
                var center = new Vector2(i is 0 or 3 ? max.X - radius.X : min.X + radius.X,
                    i < 2 ? max.Y - radius.Y : min.Y + radius.Y);
                ArcSegment(points, center, radius, i * MathF.PI / 2, MathF.PI / 2);
            }
            points.Add(new(MetaVerb.Close));
            Paint(points, true, true);
        }

        // Each cubic spans at most a quarter-turn, in logical coordinates.
        private void ArcSegment(List<MetaPoint> points, Vector2 center, Vector2 radius, float from, float sweep)
        {
            static Vector2 Unit(float t) => new(MathF.Cos(t), MathF.Sin(t));
            static Vector2 Tangent(Vector2 v) => new(-v.Y, v.X);
            var first = Unit(from);
            var last = Unit(from + sweep);
            float k = 4f / 3 * MathF.Tan(sweep / 4);
            var start = Map(center + radius * first);
            if (points.Count == 0) points.Add(new(MetaVerb.Move, start));
            else if (Vector2.DistanceSquared(points[^1].End, start) > 0.000001f)
                points.Add(new(MetaVerb.Line, start));
            points.Add(new(MetaVerb.Curve, Map(center + radius * last),
                Map(center + radius * (first + k * Tangent(first))),
                Map(center + radius * (last - k * Tangent(last)))));
        }

        private void Arc(Vector2 a, Vector2 b, Vector2 start, Vector2 end, bool pie, bool chord)
        {
            var center = (a + b) / 2;
            var radius = Vector2.Abs(b - a) / 2;
            if (radius.X == 0 || radius.Y == 0) return;
            start = (start - center) / radius;
            end = (end - center) / radius;
            float from = MathF.Atan2(start.Y, start.X);
            float sweep = MathF.Atan2(end.Y, end.X) - from;
            if (_dc.Clockwise && sweep <= 0) sweep += 2 * MathF.PI;
            if (!_dc.Clockwise && sweep >= 0) sweep -= 2 * MathF.PI;
            int n = Math.Max(1, (int)MathF.Ceiling(Math.Abs(sweep) / (MathF.PI / 2)));
            var points = new List<MetaPoint>();
            for (int i = 0; i < n; i++) ArcSegment(points, center, radius, from + i * sweep / n, sweep / n);
            if (pie) points.Add(new(MetaVerb.Line, Map(center)));
            if (pie || chord) points.Add(new(MetaVerb.Close));
            Paint(points, true, pie || chord);
        }
    }
}

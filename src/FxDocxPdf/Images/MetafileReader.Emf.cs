using System.Numerics;

namespace FxDocxPdf;

internal static partial class MetafileReader
{
    // MS-EMF 2.1.1. Keep wire values at the format boundary.
    private enum Emr
    {
        Header = 1, PolyBezier = 2, Polygon = 3, Polyline = 4, PolyBezierTo = 5, PolylineTo = 6,
        PolyPolyline = 7, PolyPolygon = 8, SetWindowExt = 9, SetWindowOrg = 10, SetViewportExt = 11,
        SetViewportOrg = 12, SetBrushOrg = 13, Eof = 14, SetMapMode = 17, SetBkMode = 18,
        SetPolyFillMode = 19, SetRop2 = 20, SetStretchBltMode = 21, SetTextAlign = 22,
        SetTextColor = 24, SetBkColor = 25, MoveTo = 27, SetMetaRgn = 28, IntersectClipRect = 30,
        ScaleViewportExt = 31, ScaleWindowExt = 32, SaveDC = 33, RestoreDC = 34,
        SetWorldTransform = 35, ModifyWorldTransform = 36, SelectObject = 37, CreatePen = 38,
        CreateBrushIndirect = 39, DeleteObject = 40, Ellipse = 42, Rectangle = 43, RoundRect = 44,
        Arc = 45, Chord = 46, Pie = 47, LineTo = 54, SetArcDirection = 57, SetMiterLimit = 58,
        BeginPath = 59, EndPath = 60, CloseFigure = 61, FillPath = 62, StrokeAndFillPath = 63,
        StrokePath = 64, SelectClipPath = 67, AbortPath = 68, Comment = 70, ExtSelectClipRgn = 75,
        StretchDibits = 81, ExtCreateFontIndirectW = 82, ExtTextOutA = 83, ExtTextOutW = 84,
        PolyBezier16 = 85, Polygon16 = 86, Polyline16 = 87, PolyBezierTo16 = 88, PolylineTo16 = 89,
        PolyPolyline16 = 90, PolyPolygon16 = 91, ExtCreatePen = 95, SetIcmMode = 98, SetLayout = 115
    }

    public static ImageContent ReadEmf(ReadOnlySpan<byte> data)
    {
        Require(data.Length >= 88 && (Emr)Int(data, 0) == Emr.Header && Int(data, 40) == 0x464D4520);
        int header = Int(data, 4);
        Require(header >= 88 && header <= data.Length && header % 4 == 0 && Int(data, 48) == data.Length);
        var frame = new Frame(Int(data, 8), Int(data, 12), Int(data, 16), Int(data, 20));
        var records = data[header..];
        var playback = new Playback(frame, emf: true);
        int count = 1;
        while (records.Length >= 8)
        {
            int size = Int(records, 4);
            Require(size >= 8 && size <= records.Length && size % 4 == 0);
            var record = records[..size];
            records = records[size..];
            count++;
            var type = (Emr)Int(record, 0);
            switch (type)
            {
                case Emr.Eof when size >= 20 && records.IsEmpty: // EMR_EOF
                    Require(count == Int(data, 52));
                    return playback.Finish();
                case Emr.SetStretchBltMode when size == 12: // EMR_SETSTRETCHBLTMODE
                    break;
                case Emr.StretchDibits: // EMR_STRETCHDIBITS
                    Require(size >= 80 && Int(record, 64) == 0 && Int(record, 68) == SrcCopy);
                    Require(Int(record, 32) == 0 && Int(record, 36) == 0);
                    Require(frame.Covers(Int(record, 24), Int(record, 28), Int(record, 72), Int(record, 76)));
                    var info = Block(record, 48);
                    var bits = Block(record, 56);
                    Require(!info.Overlaps(bits));
                    playback.Bitmap(DecodeBitmap(info, bits, Int(record, 40), Int(record, 44)));
                    break;
                default:
                    playback.Emf(type, record);
                    break;
            }
        }
        throw Unsupported();
    }

    private static ReadOnlySpan<byte> Block(ReadOnlySpan<byte> record, int field)
    {
        int start = Int(record, field), length = Int(record, field + 4);
        Require(start >= 80 && length > 0 && length <= record.Length - start);
        return record.Slice(start, length);
    }

    private sealed partial class Playback
    {
        // MS-EMF 2.1.1. Record size includes the eight-byte type/size header.
        public void Emf(Emr type, ReadOnlySpan<byte> r)
        {
            int size = r.Length;
            switch (type)
            {
                case >= Emr.PolyBezier and <= Emr.PolyPolygon:
                case >= Emr.PolyBezier16 and <= Emr.PolyPolygon16:
                    EmfPoly(type, r);
                    break;
                case Emr.SetWindowExt when size == 16: WindowSize(Point(r, 8)); break;
                case Emr.SetWindowOrg when size == 16: _dc.WindowOrigin = Point(r, 8); break;
                case Emr.SetViewportExt when size == 16: _dc.ViewSize = Extent(Point(r, 8)); break;
                case Emr.SetViewportOrg when size == 16: _dc.ViewOrigin = Point(r, 8); break;
                case Emr.SetBrushOrg when size == 16: break; // brush origin has no effect on solid brushes
                case Emr.SetMapMode when size == 12: MapMode(Int(r, 8)); break;
                case Emr.SetBkMode when size == 12: _dc.Opaque = Mode(Int(r, 8)) == 2; break;
                case Emr.SetPolyFillMode when size == 12: _dc.EvenOdd = Mode(Int(r, 8)) == 1; break;
                case Emr.SetRop2 when size == 12 && Int(r, 8) == 13: break; // R2_COPYPEN
                case Emr.SetTextAlign when size == 12: TextAlign(Int(r, 8)); break;
                case Emr.SetTextColor when size == 12: _dc.Text = Color(Int(r, 8)); break;
                case Emr.SetBkColor when size == 12: _dc.Background = Color(Int(r, 8)); break;
                case Emr.MoveTo when size == 16: Move(Point(r, 8)); break;
                case Emr.SetMetaRgn when size == 8: break; // retain current clip as the meta region
                case Emr.IntersectClipRect when size == 24: ClipBox(Point(r, 8), Point(r, 16)); break;
                case Emr.ScaleViewportExt or Emr.ScaleWindowExt when size == 24:
                    var scale = new Vector2(Int(r, 8), Int(r, 16)) / Extent(new(Int(r, 12), Int(r, 20)));
                    if (type == Emr.ScaleViewportExt) _dc.ViewSize = Extent(Valid((_dc.ViewSize ?? Vector2.One) * scale));
                    else WindowSize(Valid((_dc.WindowSize ?? Vector2.One) * scale));
                    break;
                case Emr.SaveDC when size == 8: Save(); break;
                case Emr.RestoreDC when size == 12: Restore(Int(r, 8)); break;
                case Emr.SetWorldTransform when size == 32:
                case Emr.ModifyWorldTransform when size == 36:
                    WorldTransform(r, type == Emr.SetWorldTransform ? 4 : Int(r, 32));
                    break;
                case Emr.SelectObject when size == 12: Select(Int(r, 8)); break;
                case Emr.CreatePen when size == 28: Create(Int(r, 8), Pen(Int(r, 12), Int(r, 16), Int(r, 24))); break;
                case Emr.CreateBrushIndirect when size == 24: Create(Int(r, 8), MakeBrush(Int(r, 12), Int(r, 16))); break;
                case Emr.DeleteObject when size == 12: Delete(Int(r, 8)); break;
                case Emr.Ellipse or Emr.Rectangle when size == 24:
                case Emr.RoundRect when size == 32:
                    Vector2 a = Point(r, 8), b = Point(r, 16);
                    Rectangle(a, b, type == Emr.Ellipse ? b - a : type == Emr.RoundRect ? Point(r, 24) : default);
                    break;
                case Emr.Arc or Emr.Chord or Emr.Pie when size == 40:
                    Arc(Point(r, 8), Point(r, 16), Point(r, 24), Point(r, 32), pie: type == Emr.Pie, chord: type == Emr.Chord);
                    break;
                case Emr.LineTo when size == 16: Line(Point(r, 8)); break;
                case Emr.SetArcDirection when size == 12: _dc.Clockwise = Mode(Int(r, 8)) == 2; break;
                case Emr.SetMiterLimit when size == 12:
                    // The protocol specifies an integer. Some GDI writers emit
                    // the floating-point representation used by SetMiterLimit.
                    _dc.Miter = Int(r, 8) is >= 1 and <= 1000000 ? Int(r, 8) : Real(r, 8);
                    Require(_dc.Miter is >= 1 and <= 1000000);
                    break;
                case Emr.BeginPath when size == 8: BeginPath(); break;
                case Emr.EndPath when size == 8: EndPath(); break;
                case Emr.CloseFigure when size == 8:
                    Require(_recording && _continueFigure);
                    _path!.Add(new(MetaVerb.Close));
                    _continueFigure = false;
                    break;
                case Emr.FillPath when size == 24: DrawPath(stroke: false, fill: true); break;
                case Emr.StrokeAndFillPath when size == 24: DrawPath(stroke: true, fill: true); break;
                case Emr.StrokePath when size == 24: DrawPath(stroke: true, fill: false); break;
                case Emr.SelectClipPath when size == 12 && Int(r, 8) == 1: DrawPath(stroke: false, fill: false, clip: true); break;
                case Emr.AbortPath when size == 8: _path = null; _recording = false; break;
                case Emr.Comment when size >= 12: // comments, including dual EMF+ with standard GDI fallback
                    int bytes = Int(r, 8);
                    Require(bytes >= 0 && bytes <= size - 12);
                    if (bytes >= 8 && Int(r, 12) == 0x2b464d45 && Word(r, 16) == 0x4001)
                        Require((Word(r, 18) & 1) != 0);
                    break;
                case Emr.ExtSelectClipRgn when size >= 16: Region(r); break;
                case Emr.ExtCreateFontIndirectW when size >= 104: Create(Int(r, 8), ReadFont(r[12..], true)); break;
                case Emr.ExtTextOutA or Emr.ExtTextOutW when size >= 76: EmfText(r, type == Emr.ExtTextOutW); break;
                case Emr.ExtCreatePen when size >= 52: // EXTLOGPEN, solid-color brush, predefined dash style
                    Require(Int(r, 36) == 0 && Int(r, 48) == 0 && Int(r, 16) == 0 && Int(r, 24) == 0);
                    Create(Int(r, 8), Pen(Int(r, 28), Int(r, 32), Int(r, 40)));
                    break;
                case Emr.SetIcmMode when size == 12 && Int(r, 8) == 1: break; // ICM_OFF
                case Emr.SetLayout when size == 12 && Int(r, 8) == 0: break; // left to right
                default: throw Unsupported();
            }
        }

        private static float Real(ReadOnlySpan<byte> r, int offset)
        {
            float value = BitConverter.Int32BitsToSingle(Int(r, offset));
            Require(float.IsFinite(value));
            return value;
        }

        private void WorldTransform(ReadOnlySpan<byte> r, int mode)
        {
            var m = new Matrix3x2(Real(r, 8), Real(r, 12), Real(r, 16), Real(r, 20), Real(r, 24), Real(r, 28));
            _dc.World = mode switch
            {
                1 => Matrix3x2.Identity,
                2 => m * _dc.World,
                3 => _dc.World * m,
                4 => m,
                _ => throw Unsupported()
            };
            Require(float.IsFinite(_dc.World.GetDeterminant()) && _dc.World.GetDeterminant() != 0);
            Valid(_dc.World.Translation);
        }

        private void Region(ReadOnlySpan<byte> r)
        {
            int length = Int(r, 8), mode = Int(r, 12);
            Require(length == r.Length - 16 && (mode == 1 || (mode == 5 && !_dc.Clipped)));
            if (length == 0) { Require(mode == 5); return; }
            Require(length >= 32 && Int(r, 16) == 32 && Int(r, 20) == 1 &&
                (length - 32) % 16 == 0 && Int(r, 24) == (length - 32) / 16);
            // Region data is already in device coordinates.
            var points = new List<MetaPoint>();
            for (int i = 48; i < r.Length; i += 16)
            {
                Vector2 a = Point(r, i), b = Point(r, i + 8);
                points.Add(new(MetaVerb.Move, a));
                points.Add(new(MetaVerb.Line, new(b.X, a.Y)));
                points.Add(new(MetaVerb.Line, b));
                points.Add(new(MetaVerb.Line, new(a.X, b.Y)));
                points.Add(new(MetaVerb.Close));
            }
            Paint(points, false, false, true);
        }

        private void EmfPoly(Emr type, ReadOnlySpan<byte> record)
        {
            bool small = type >= Emr.PolyBezier16;
            int count = Int(record, 24);
            if (type is Emr.PolyPolygon or Emr.PolyPolygon16 or Emr.PolyPolyline or Emr.PolyPolyline16)
            {
                int total = Int(record, 28);
                MultiPoly(record[32..], count, total, small, type is Emr.PolyPolygon or Emr.PolyPolygon16);
                return;
            }
            int step = small ? 4 : 8;
            Require(record.Length == 28L + (long)count * step);
            Poly(record[28..], count, small,
                polygon: type is Emr.Polygon or Emr.Polygon16,
                bezier: type is Emr.PolyBezier or Emr.PolyBezier16 or Emr.PolyBezierTo or Emr.PolyBezierTo16,
                extend: type is Emr.PolyBezierTo or Emr.PolyBezierTo16 or Emr.PolylineTo or Emr.PolylineTo16);
        }
    }
}

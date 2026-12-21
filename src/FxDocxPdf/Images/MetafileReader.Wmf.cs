using System.Numerics;

namespace FxDocxPdf;

internal static partial class MetafileReader
{
    // MS-WMF 2.1.1.1. A record's length is measured in 16-bit words.
    private enum Meta
    {
        Eof = 0, SaveDC = 0x001e, RestoreDC = 0x0127, SetBkMode = 0x0102, SetMapMode = 0x0103,
        SetRop2 = 0x0104, SetPolyFillMode = 0x0106, SetStretchBltMode = 0x0107, SetTextAlign = 0x012e,
        SetBkColor = 0x0201, SetTextColor = 0x0209, SetWindowOrg = 0x020b, SetWindowExt = 0x020c,
        SetViewportOrg = 0x020d, SetViewportExt = 0x020e, OffsetWindowOrg = 0x020f,
        OffsetViewportOrg = 0x0211, LineTo = 0x0213, MoveTo = 0x0214, IntersectClipRect = 0x0416,
        Ellipse = 0x0418, Rectangle = 0x041b, RoundRect = 0x061c, Arc = 0x0817, Pie = 0x081a,
        Chord = 0x0830, Polygon = 0x0324, Polyline = 0x0325, PolyPolygon = 0x0538, SelectObject = 0x012d,
        DeleteObject = 0x01f0, CreatePenIndirect = 0x02fa, CreateBrushIndirect = 0x02fc,
        CreateFontIndirect = 0x02fb, TextOut = 0x0521, ExtTextOut = 0x0a32,
        StretchDib = 0x0f43, DibStretchBlt = 0x0b41
    }

    public static ImageContent ReadWmf(ReadOnlySpan<byte> data)
    {
        Frame? frame = null;
        if (data.Length >= 22 && System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(data) == 0x9AC6CDD7) // placeable header
        {
            frame = new Frame(Short(data, 6), Short(data, 8), Short(data, 10), Short(data, 12));
            data = data[22..];
        }

        Require(data.Length >= 18 && Short(data, 0) is 1 or 2 && Short(data, 2) == 9);
        Require(Int(data, 6) * 2L == data.Length);
        var records = data[18..];
        var playback = new Playback(frame, emf: false);
        while (records.Length >= 6)
        {
            int words = Int(records, 0);
            Require(words >= 3 && words <= records.Length / 2);
            var record = records[..(words * 2)];
            records = records[(words * 2)..];
            var type = (Meta)Word(record, 4);
            switch (type)
            {
                case Meta.Eof when words == 3 && records.IsEmpty:
                    return playback.Finish();
                case Meta.SetStretchBltMode when words == 4: // META_SETSTRETCHBLTMODE
                    break;
                case Meta.StretchDib or Meta.DibStretchBlt: // META_STRETCHDIB / META_DIBSTRETCHBLT
                    Require(record.Length >= 68 && Int(record, 6) == SrcCopy);
                    bool hasUsage = type == Meta.StretchDib;
                    Require(!hasUsage || Short(record, 10) == 0);
                    var args = record[(hasUsage ? 12 : 10)..];
                    Require(Int(args, 4) == 0);
                    int x = Short(args, 14), y = Short(args, 12);
                    int w = Short(args, 10), h = Short(args, 8);
                    playback.CheckWmfBitmapFrame(x, y, w, h);
                    playback.Bitmap(DecodeBitmap(args.Slice(16, 40), args[56..], Short(args, 2), Short(args, 0)));
                    break;
                default:
                    playback.Wmf(type, record);
                    break;
            }
        }
        throw Unsupported();
    }

    private sealed partial class Playback
    {
        // MS-WMF uses WORD sizes and reverses scalar point arguments (Y, X).
        private static Vector2 Yx(ReadOnlySpan<byte> r, int offset) => new(Short(r, offset + 2), Short(r, offset));

        public void Wmf(Meta type, ReadOnlySpan<byte> r)
        {
            int size = r.Length;
            switch (type)
            {
                case Meta.SaveDC when size == 6: Save(); break;
                case Meta.RestoreDC when size == 8: Restore(Short(r, 6)); break;
                case Meta.SetBkMode when size is 8 or 10: _dc.Opaque = Mode(Word(r, 6)) == 2; break;
                case Meta.SetMapMode when size == 8: MapMode(Word(r, 6)); break;
                case Meta.SetRop2 when size is 8 or 10 && Word(r, 6) == 13: break;
                case Meta.SetPolyFillMode when size is 8 or 10: _dc.EvenOdd = Mode(Word(r, 6)) == 1; break;
                case Meta.SetTextAlign when size is 8 or 10: TextAlign(Word(r, 6)); break;
                case Meta.SetBkColor when size == 10: _dc.Background = Color(Int(r, 6)); break;
                case Meta.SetTextColor when size == 10: _dc.Text = Color(Int(r, 6)); break;
                case Meta.SetWindowOrg when size == 10: _dc.WindowOrigin = Yx(r, 6); break;
                case Meta.SetWindowExt when size == 10: WindowSize(Yx(r, 6)); break;
                case Meta.SetViewportOrg when size == 10: _dc.ViewOrigin = Yx(r, 6); break;
                case Meta.SetViewportExt when size == 10: _dc.ViewSize = Extent(Yx(r, 6)); break;
                case Meta.OffsetWindowOrg when size == 10: _dc.WindowOrigin += Yx(r, 6); break;
                case Meta.OffsetViewportOrg when size == 10: _dc.ViewOrigin += Yx(r, 6); break;
                case Meta.LineTo when size == 10: Line(Yx(r, 6)); break;
                case Meta.MoveTo when size == 10: Move(Yx(r, 6)); break;
                case Meta.IntersectClipRect when size == 14: ClipBox(Yx(r, 10), Yx(r, 6)); break;
                case Meta.Ellipse or Meta.Rectangle when size == 14:
                case Meta.RoundRect when size == 18:
                    Vector2 a = Yx(r, size - 4), b = Yx(r, size - 8);
                    Rectangle(a, b, type == Meta.Ellipse ? b - a : type == Meta.RoundRect ? Yx(r, 6) : default);
                    break;
                case Meta.Arc or Meta.Pie or Meta.Chord when size == 22:
                    Arc(Yx(r, 18), Yx(r, 14), Yx(r, 10), Yx(r, 6), pie: type == Meta.Pie, chord: type == Meta.Chord);
                    break;
                case Meta.Polygon or Meta.Polyline when size >= 8:
                    Require(size == 8 + Word(r, 6) * 4);
                    Poly(r[8..], Word(r, 6), true, type == Meta.Polygon);
                    break;
                case Meta.PolyPolygon when size >= 8: MultiPoly(r[8..], Word(r, 6), 0, true, true); break;
                case Meta.SelectObject when size == 8: Select(Short(r, 6)); break;
                case Meta.DeleteObject when size == 8: Delete(Word(r, 6)); break;
                case Meta.CreatePenIndirect when size == 16: Create(0, Pen(Word(r, 6), Short(r, 8), Int(r, 12))); break;
                case Meta.CreateBrushIndirect when size == 14: Create(0, MakeBrush(Word(r, 6), Int(r, 8))); break;
                case Meta.CreateFontIndirect when size >= 24: Create(0, ReadFont(r[6..], false)); break;
                case Meta.TextOut when size >= 12: WmfText(r, false); break;
                case Meta.ExtTextOut when size >= 14: WmfText(r, true); break;
                default: throw Unsupported();
            }
        }
    }
}

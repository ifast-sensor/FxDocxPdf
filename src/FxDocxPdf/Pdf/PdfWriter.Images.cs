// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    /// <summary>
    /// Writes a PDF Image XObject stream for an image.
    /// JPEG uses native /DCTDecode; raw RGB bytes use /FlateDecode.
    /// </summary>
    private void WriteImageXObject(int objNum, ImageContent img, int maskObjNum)
    {
        byte[] pixelData;
        int width, height;
        string dictExtras;

        var isJpeg = img.Format == ImageFormat.Jpeg;

        if (isJpeg)
        {
            (width, height) = GetJpegDimensions(img.Data);
            pixelData = img.Data;
            dictExtras = "/Filter /DCTDecode\n";
        }
        else if (img.Format == ImageFormat.Rgb)
        {
            width = img.Width;
            height = img.Height;
            pixelData = CompressToZlib(img.Data);
            dictExtras = "/Filter /FlateDecode\n";
        }
        else
        {
            // PNG: decode to raw RGB scanlines and compress with Deflate
            if (!TryDecodePngToRgb(img.Data, out width, out height, out var rgb, out var alpha))
            {
                // Fallback: treat bytes as raw 1×1 white pixel
                width = 1; height = 1; rgb = new byte[] { 255, 255, 255 }; alpha = null;
            }

            // Write SMask (alpha channel) object if this is an RGBA PNG
            if (alpha != null && maskObjNum > 0)
            {
                var maskData = CompressToZlib(alpha);

                _objectOffsets[maskObjNum] = Position;
                WriteRaw($"{maskObjNum} 0 obj\n");
                WriteRaw("<< /Type /XObject /Subtype /Image\n");
                WriteRaw($"/Width {width} /Height {height}\n");
                WriteRaw("/ColorSpace /DeviceGray\n/BitsPerComponent 8\n");
                WriteRaw("/Filter /FlateDecode\n");
                WriteRaw($"/Length {maskData.Length}\n");
                WriteRaw(">>\nstream\n");
                WriteBytes(maskData);
                WriteRaw("\nendstream\nendobj\n");
            }

            pixelData = CompressToZlib(rgb);
            dictExtras = "/Filter /FlateDecode\n";
        }

        _objectOffsets[objNum] = Position;
        WriteRaw($"{objNum} 0 obj\n");
        WriteRaw("<< /Type /XObject /Subtype /Image\n");
        WriteRaw($"/Width {width} /Height {height}\n");
        WriteRaw("/ColorSpace /DeviceRGB\n/BitsPerComponent 8\n");
        if (maskObjNum > 0 && !isJpeg)
            WriteRaw($"/SMask {maskObjNum} 0 R\n");
        WriteRaw(dictExtras);
        WriteRaw($"/Length {pixelData.Length}\n");
        WriteRaw(">>\nstream\n");
        WriteBytes(pixelData);
        WriteRaw("\nendstream\nendobj\n");
    }
}

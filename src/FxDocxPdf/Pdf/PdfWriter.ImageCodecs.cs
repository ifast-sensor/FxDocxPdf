// Adapted for FxDocxPdf from MiniPdf 0.43.2. See NOTICE and LICENSE.
using System.Globalization;
using System.Linq;
using System.Text;

namespace FxDocxPdf;

internal sealed partial class PdfWriter
{
    // ── Image dimension helpers ────────────────────────────────────────────

    private static (int width, int height) GetJpegDimensions(byte[] data)
    {
        var i = 2; // skip SOI marker (FF D8)
        while (i < data.Length - 8)
        {
            if (data[i] != 0xFF) break;
            var marker = data[i + 1];
            var segLen = (data[i + 2] << 8) | data[i + 3];
            // SOF0, SOF1, SOF2 markers hold image dimensions
            if (marker is 0xC0 or 0xC1 or 0xC2)
            {
                var h = (data[i + 5] << 8) | data[i + 6];
                var w = (data[i + 7] << 8) | data[i + 8];
                return (w, h);
            }
            if (segLen < 2) break;
            i += 2 + segLen;
        }
        return (1, 1);
    }

    /// <summary>
    /// Minimal PNG decoder: extracts width, height, and raw filtered scanline data,
    /// then applies the row filters to produce 8-bit-per-channel RGB pixel data.
    /// Supports color type 2 (RGB) and color type 6 (RGBA, alpha stripped).
    /// </summary>
    private static readonly byte[] PngSignature = new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };

    /// <summary>Checks if a PNG image has an alpha channel (color type 6 = RGBA).</summary>
    private static bool IsRgbaPng(byte[] data)
    {
        if (data.Length < 26) return false;
        if (!data.AsSpan(0, 8).SequenceEqual(PngSignature.AsSpan())) return false;
        if (data[24] == 8 && data[25] == 6) return true; // 8-bit RGBA
        // Palette PNG with tRNS chunk also has alpha
        if (data[25] == 3)
        {
            var pos = 8;
            while (pos + 12 <= data.Length)
            {
                var chunkLen = (data[pos] << 24) | (data[pos + 1] << 16) | (data[pos + 2] << 8) | data[pos + 3];
                var chunkType = Encoding.ASCII.GetString(data, pos + 4, 4);
                if (chunkType == "tRNS") return true;
                if (chunkType == "IEND") break;
                pos += 12 + chunkLen;
            }
        }
        return false;
    }

    private static bool TryDecodePngToRgb(byte[] data, out int width, out int height, out byte[] rgb, out byte[]? alpha)
    {
        width = 1; height = 1; rgb = new byte[] { 255, 255, 255 }; alpha = null;
        if (data.Length < 33) return false;

        // Validate PNG signature
        if (!data.AsSpan(0, 8).SequenceEqual(PngSignature.AsSpan())) return false;

        // Parse IHDR (always first chunk, at offset 8)
        width  = (data[16] << 24) | (data[17] << 16) | (data[18] << 8) | data[19];
        height = (data[20] << 24) | (data[21] << 16) | (data[22] << 8) | data[23];
        var bitDepth  = data[24];
        var colorType = data[25];
        var interlace = data[28]; // 0=none, 1=Adam7
        // Supported: RGB (2) 8-bit, RGBA (6) 8-bit, Indexed (3) 1/2/4/8-bit
        if (colorType == 3)
        {
            if (bitDepth is not (1 or 2 or 4 or 8)) return false;
        }
        else
        {
            if (bitDepth != 8 || colorType is not (2 or 6)) return false;
        }

        int channels = colorType == 6 ? 4 : colorType == 2 ? 3 : 1; // palette uses 1 byte per pixel (at 8-bit)

        // Collect IDAT data and palette/transparency chunks
        using var idatStream = new System.IO.MemoryStream();
        byte[]? palette = null;
        byte[]? trns = null;
        var pos = 8;
        while (pos + 12 <= data.Length)
        {
            var chunkLen = (data[pos] << 24) | (data[pos + 1] << 16) | (data[pos + 2] << 8) | data[pos + 3];
            var chunkType = Encoding.ASCII.GetString(data, pos + 4, 4);
            if (chunkType == "IDAT")
                idatStream.Write(data, pos + 8, chunkLen);
            else if (chunkType == "PLTE")
            {
                palette = new byte[chunkLen];
                Array.Copy(data, pos + 8, palette, 0, chunkLen);
            }
            else if (chunkType == "tRNS")
            {
                trns = new byte[chunkLen];
                Array.Copy(data, pos + 8, trns, 0, chunkLen);
            }
            else if (chunkType == "IEND")
                break;
            pos += 12 + chunkLen;
        }

        if (colorType == 3 && palette == null) return false; // palette PNG requires PLTE

        // zlib-compressed data: skip 2-byte zlib header, decompress raw deflate
        var compressed = idatStream.ToArray();
        if (compressed.Length < 3) return false;

        byte[] decompressed;
        try
        {
            using var inputMs = new System.IO.MemoryStream(compressed, 2, compressed.Length - 2); // skip zlib header
            using var outputMs = new System.IO.MemoryStream();
            using (var deflate = new System.IO.Compression.DeflateStream(inputMs, System.IO.Compression.CompressionMode.Decompress))
                deflate.CopyTo(outputMs);
            decompressed = outputMs.ToArray();
        }
        catch
        {
            return false;
        }

        // Apply PNG row filters to get raw pixel data
        // For palette images, stride is bytes per row of indexed data (may pack multiple pixels per byte)
        int stride;
        if (colorType == 3)
            stride = (width * bitDepth + 7) / 8; // bits per pixel, packed
        else
            stride = width * channels;
        var outputRgb = new byte[width * height * 3];
        byte[]? outputAlpha = (channels == 4 || (colorType == 3 && trns != null)) ? new byte[width * height] : null;

        // Adam7 interlaced PNG: decode 7 passes and place pixels in correct positions
        if (interlace == 1)
        {
            int[] xStart = { 0, 4, 0, 2, 0, 1, 0 };
            int[] xStep  = { 8, 8, 4, 4, 2, 2, 1 };
            int[] yStart = { 0, 0, 4, 0, 2, 0, 1 };
            int[] yStep  = { 8, 8, 8, 4, 4, 2, 2 };

            // Build full-image pixel buffer: channels bytes per pixel for RGB/RGBA, 1 byte for indexed
            var pixelBytes = colorType == 3 ? 1 : channels;
            var fullPixels = new byte[width * height * pixelBytes];
            var dataPos = 0;

            for (var pass = 0; pass < 7; pass++)
            {
                var subW = width <= xStart[pass] ? 0 : (width - xStart[pass] + xStep[pass] - 1) / xStep[pass];
                var subH = height <= yStart[pass] ? 0 : (height - yStart[pass] + yStep[pass] - 1) / yStep[pass];
                if (subW <= 0 || subH <= 0) continue;

                int subStride;
                if (colorType == 3)
                    subStride = (subW * bitDepth + 7) / 8;
                else
                    subStride = subW * channels;

                var subFilterUnit = colorType == 3 ? 1 : channels;
                var subPrevRow = new byte[subStride];

                for (var subRow = 0; subRow < subH; subRow++)
                {
                    if (dataPos >= decompressed.Length) break;
                    var filterByte = decompressed[dataPos++];
                    if (dataPos + subStride > decompressed.Length) break;
                    var raw = decompressed.AsSpan(dataPos, subStride);
                    var cur = new byte[subStride];

                    switch (filterByte)
                    {
                        case 0: raw.CopyTo(cur); break;
                        case 1:
                            for (var x = 0; x < subStride; x++)
                                cur[x] = (byte)(raw[x] + (x >= subFilterUnit ? cur[x - subFilterUnit] : 0));
                            break;
                        case 2:
                            for (var x = 0; x < subStride; x++)
                                cur[x] = (byte)(raw[x] + subPrevRow[x]);
                            break;
                        case 3:
                            for (var x = 0; x < subStride; x++)
                            {
                                var a = x >= subFilterUnit ? cur[x - subFilterUnit] : 0;
                                cur[x] = (byte)(raw[x] + (a + subPrevRow[x]) / 2);
                            }
                            break;
                        case 4:
                            for (var x = 0; x < subStride; x++)
                            {
                                var a = x >= subFilterUnit ? cur[x - subFilterUnit] : 0;
                                var b = subPrevRow[x];
                                var c = x >= subFilterUnit ? subPrevRow[x - subFilterUnit] : 0;
                                cur[x] = (byte)(raw[x] + PaethPredictor(a, b, c));
                            }
                            break;
                        default: raw.CopyTo(cur); break;
                    }

                    // Place sub-image pixels into full image
                    var imgY = yStart[pass] + subRow * yStep[pass];
                    for (var subPx = 0; subPx < subW; subPx++)
                    {
                        var imgX = xStart[pass] + subPx * xStep[pass];
                        if (colorType == 3)
                        {
                            int idx;
                            if (bitDepth == 8) idx = cur[subPx];
                            else
                            {
                                var ppb = 8 / bitDepth;
                                var bi = subPx / ppb;
                                var shift = (ppb - 1 - subPx % ppb) * bitDepth;
                                idx = (cur[bi] >> shift) & ((1 << bitDepth) - 1);
                            }
                            fullPixels[imgY * width + imgX] = (byte)idx;
                        }
                        else
                        {
                            var srcOff = subPx * channels;
                            var dstOff = (imgY * width + imgX) * channels;
                            for (var ch = 0; ch < channels; ch++)
                                fullPixels[dstOff + ch] = cur[srcOff + ch];
                        }
                    }

                    cur.CopyTo(subPrevRow, 0);
                    dataPos += subStride;
                }
            }

            // Convert fullPixels to outputRgb / outputAlpha
            for (var row = 0; row < height; row++)
            {
                var outBase = row * width * 3;
                if (colorType == 3)
                {
                    for (var px = 0; px < width; px++)
                    {
                        var idx = fullPixels[row * width + px];
                        var palBase = idx * 3;
                        if (palBase + 2 < palette!.Length)
                        {
                            outputRgb[outBase + px * 3]     = palette[palBase];
                            outputRgb[outBase + px * 3 + 1] = palette[palBase + 1];
                            outputRgb[outBase + px * 3 + 2] = palette[palBase + 2];
                        }
                        if (outputAlpha != null)
                            outputAlpha[row * width + px] = (trns != null && idx < trns.Length) ? trns[idx] : (byte)255;
                    }
                }
                else
                {
                    for (var px = 0; px < width; px++)
                    {
                        var pixBase = (row * width + px) * channels;
                        outputRgb[outBase + px * 3]     = fullPixels[pixBase];
                        outputRgb[outBase + px * 3 + 1] = fullPixels[pixBase + 1];
                        outputRgb[outBase + px * 3 + 2] = fullPixels[pixBase + 2];
                        if (channels == 4)
                            outputAlpha![row * width + px] = fullPixels[pixBase + 3];
                    }
                }
            }

            rgb = outputRgb;
            alpha = outputAlpha;
            return true;
        }

        // Non-interlaced: apply row filters sequentially
        var prevRow = new byte[stride];
        // For palette filtering, the filter unit is 1 byte (regardless of sub-byte packing)
        var filterUnit = colorType == 3 ? 1 : channels;

        for (var row = 0; row < height; row++)
        {
            var filterByte = decompressed[row * (stride + 1)];
            var scanStart = row * (stride + 1) + 1;
            var raw = decompressed.AsSpan(scanStart, stride);
            var cur = new byte[stride];

            switch (filterByte)
            {
                case 0: // None
                    raw.CopyTo(cur);
                    break;
                case 1: // Sub
                    for (var x = 0; x < stride; x++)
                        cur[x] = (byte)(raw[x] + (x >= filterUnit ? cur[x - filterUnit] : 0));
                    break;
                case 2: // Up
                    for (var x = 0; x < stride; x++)
                        cur[x] = (byte)(raw[x] + prevRow[x]);
                    break;
                case 3: // Average
                    for (var x = 0; x < stride; x++)
                    {
                        var a = x >= filterUnit ? cur[x - filterUnit] : 0;
                        cur[x] = (byte)(raw[x] + (a + prevRow[x]) / 2);
                    }
                    break;
                case 4: // Paeth
                    for (var x = 0; x < stride; x++)
                    {
                        var a = x >= filterUnit ? cur[x - filterUnit] : 0;
                        var b = prevRow[x];
                        var c = x >= filterUnit ? prevRow[x - filterUnit] : 0;
                        cur[x] = (byte)(raw[x] + PaethPredictor(a, b, c));
                    }
                    break;
                default:
                    raw.CopyTo(cur);
                    break;
            }

            // Convert to RGB; handle palette mapping for indexed color
            var outBase = row * width * 3;
            if (colorType == 3)
            {
                // Palette: each pixel is an index into the PLTE table
                for (var px = 0; px < width; px++)
                {
                    int idx;
                    if (bitDepth == 8)
                        idx = cur[px];
                    else
                    {
                        // Sub-byte packing: extract the pixel index from packed bytes
                        var pixelsPerByte = 8 / bitDepth;
                        var byteIdx = px / pixelsPerByte;
                        var bitShift = (pixelsPerByte - 1 - px % pixelsPerByte) * bitDepth;
                        var mask = (1 << bitDepth) - 1;
                        idx = (cur[byteIdx] >> bitShift) & mask;
                    }
                    var palBase = idx * 3;
                    if (palBase + 2 < palette!.Length)
                    {
                        outputRgb[outBase + px * 3]     = palette[palBase];
                        outputRgb[outBase + px * 3 + 1] = palette[palBase + 1];
                        outputRgb[outBase + px * 3 + 2] = palette[palBase + 2];
                    }
                    if (outputAlpha != null)
                        outputAlpha[row * width + px] = (trns != null && idx < trns.Length) ? trns[idx] : (byte)255;
                }
            }
            else
            {
                for (var px = 0; px < width; px++)
                {
                    outputRgb[outBase + px * 3]     = cur[px * channels];
                    outputRgb[outBase + px * 3 + 1] = cur[px * channels + 1];
                    outputRgb[outBase + px * 3 + 2] = cur[px * channels + 2];
                    if (channels == 4)
                        outputAlpha![row * width + px] = cur[px * channels + 3];
                }
            }

            cur.CopyTo(prevRow, 0);
        }

        rgb = outputRgb;
        alpha = outputAlpha;
        return true;
    }

    private static int PaethPredictor(int a, int b, int c)
    {
        var p = a + b - c;
        var pa = Math.Abs(p - a);
        var pb = Math.Abs(p - b);
        var pc = Math.Abs(p - c);
        return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
    }

    /// <summary>
    /// Compresses raw bytes using zlib framing (RFC 1950) for PDF FlateDecode streams.
    /// </summary>
    private static byte[] CompressToZlib(byte[] rawBytes)
    {
        using var ms = new System.IO.MemoryStream();

        using (var zlib = new System.IO.Compression.ZLibStream(ms, System.IO.Compression.CompressionLevel.Optimal, leaveOpen: true))
            zlib.Write(rawBytes, 0, rawBytes.Length);

        return ms.ToArray();
    }

    private long Position => _position;
}

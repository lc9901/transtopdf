using System.IO.Compression;
using Transtopdf.Core;

namespace Transtopdf.Pdf;

/// <summary>
/// PNG → PDF 图像流转换。仅处理 8-bit 非交错 PNG（由 PdfImageSource.TryCreate 保证）。
/// 统一重建为每行的 None filter（0），PDF 侧以 /Predictor 15 标准解码。
/// </summary>
internal static class PngImageReader
{
    private sealed record PngChunks(
        int Width, int Height, int ColorType,
        byte[]? Palette, byte[]? Trns, List<byte[]> Idat);

    internal sealed record PngPdfData(
        byte[] MainRaw,
        byte[]? SMaskRaw,
        int Channels,
        string? PaletteHex);

    public static PngPdfData Convert(byte[] data)
    {
        PngChunks chunks = ParseChunks(data);
        int w = chunks.Width;
        int h = chunks.Height;
        int colorType = chunks.ColorType;

        int sourceChannels = colorType switch
        {
            0 => 1, // Gray
            2 => 3, // RGB
            3 => 1, // Indexed
            4 => 2, // Gray + Alpha
            6 => 4, // RGBA
            _ => throw new ConversionException("不支持的 PNG 颜色类型。"),
        };
        int srcRowBytes = w * sourceChannels;

        byte[] inflated = Inflate(chunks.Idat);
        if (inflated.Length < h * (srcRowBytes + 1))
            throw new ConversionException("PNG 图像数据不完整。");

        byte[] pixels = Unfilter(inflated, h, srcRowBytes, sourceChannels);

        int outChannels = colorType is 2 or 6 ? 3 : 1;
        byte[] mainRaw = new byte[h * (1 + w * outChannels)];
        byte[]? smaskRaw = NeedSMask(colorType, chunks.Trns)
            ? new byte[h * (1 + w)]
            : null;

        for (int y = 0; y < h; y++)
        {
            int srcRow = y * srcRowBytes;
            int mainRow = y * (1 + w * outChannels);
            int maskRow = y * (1 + w);
            mainRaw[mainRow] = 0;
            if (smaskRaw is not null) smaskRaw[maskRow] = 0;

            for (int x = 0; x < w; x++)
            {
                int s = srcRow + x * sourceChannels;
                int m = mainRow + 1 + x * outChannels;
                byte alpha = 255;

                switch (colorType)
                {
                    case 0: // Gray
                        mainRaw[m] = pixels[s];
                        if (smaskRaw is not null && chunks.Trns is { Length: >= 2 })
                        {
                            ushort transparent = (ushort)((chunks.Trns[0] << 8) | chunks.Trns[1]);
                            if (pixels[s] == transparent) alpha = 0;
                        }
                        break;
                    case 2: // RGB
                        mainRaw[m] = pixels[s];
                        mainRaw[m + 1] = pixels[s + 1];
                        mainRaw[m + 2] = pixels[s + 2];
                        if (smaskRaw is not null && chunks.Trns is { Length: >= 6 })
                        {
                            if (pixels[s] == chunks.Trns[0] &&
                                pixels[s + 1] == chunks.Trns[2] &&
                                pixels[s + 2] == chunks.Trns[4])
                                alpha = 0;
                        }
                        break;
                    case 3: // Indexed
                        int index = pixels[s];
                        mainRaw[m] = (byte)index;
                        if (chunks.Trns is not null && index < chunks.Trns.Length)
                            alpha = chunks.Trns[index];
                        break;
                    case 4: // Gray + Alpha
                        mainRaw[m] = pixels[s];
                        alpha = pixels[s + 1];
                        break;
                    case 6: // RGBA
                        mainRaw[m] = pixels[s];
                        mainRaw[m + 1] = pixels[s + 1];
                        mainRaw[m + 2] = pixels[s + 2];
                        alpha = pixels[s + 3];
                        break;
                }

                if (smaskRaw is not null)
                    smaskRaw[maskRow + 1 + x] = alpha;
            }
        }

        string? paletteHex = chunks.Palette is null ? null : System.Convert.ToHexString(chunks.Palette);
        return new PngPdfData(mainRaw, smaskRaw, outChannels, paletteHex);
    }

    private static bool NeedSMask(int colorType, byte[]? trns)
        => colorType is 4 or 6 || (trns is not null && trns.Length > 0 && colorType is 0 or 2 or 3);

    private static PngChunks ParseChunks(byte[] data)
    {
        int width = 0, height = 0, colorType = -1;
        byte[]? palette = null, trns = null;
        var idat = new List<byte[]>();
        int pos = 8;
        while (pos + 12 <= data.Length)
        {
            int length = (data[pos] << 24) | (data[pos + 1] << 16) | (data[pos + 2] << 8) | data[pos + 3];
            if (length < 0 || length > data.Length - pos - 12)
                throw new ConversionException("PNG 数据块长度非法。");
            string type = System.Text.Encoding.ASCII.GetString(data, pos + 4, 4);
            int contentOffset = pos + 8;
            switch (type)
            {
                case "IHDR":
                    if (length < 13) throw new ConversionException("PNG IHDR 长度非法。");
                    width = (data[contentOffset] << 24) | (data[contentOffset + 1] << 16) |
                            (data[contentOffset + 2] << 8) | data[contentOffset + 3];
                    height = (data[contentOffset + 4] << 24) | (data[contentOffset + 5] << 16) |
                             (data[contentOffset + 6] << 8) | data[contentOffset + 7];
                    colorType = data[contentOffset + 9];
                    break;
                case "PLTE":
                    palette = data.AsSpan(contentOffset, length).ToArray();
                    break;
                case "tRNS":
                    trns = data.AsSpan(contentOffset, length).ToArray();
                    break;
                case "IDAT":
                    idat.Add(data.AsSpan(contentOffset, length).ToArray());
                    break;
                case "IEND":
                    goto Done;
            }
            pos += 12 + length;
        }
    Done:
        if (width <= 0 || height <= 0 || colorType < 0 || idat.Count == 0)
            throw new ConversionException("PNG 缺少必要的 IHDR 或 IDAT 数据块。");
        if (colorType == 3 && palette is null)
            throw new ConversionException("索引色 PNG 缺少 PLTE 调色板。");
        return new PngChunks(width, height, colorType, palette, trns, idat);
    }

    private static byte[] Inflate(List<byte[]> idat)
    {
        using var compressed = new MemoryStream();
        foreach (var chunk in idat) compressed.Write(chunk, 0, chunk.Length);
        compressed.Position = 0;
        using var zlib = new ZLibStream(compressed, CompressionMode.Decompress);
        using var output = new MemoryStream();
        zlib.CopyTo(output);
        return output.ToArray();
    }

    /// <summary>还原 PNG 的 5 种行过滤器（None/Sub/Up/Average/Paeth）。</summary>
    private static byte[] Unfilter(byte[] inflated, int height, int rowBytes, int bpp)
    {
        byte[] result = new byte[height * rowBytes];
        int src = 0;
        byte[] prev = new byte[rowBytes];
        byte[] cur = new byte[rowBytes];

        for (int y = 0; y < height; y++)
        {
            byte filter = inflated[src++];
            if (filter > 4)
                throw new ConversionException("PNG 行过滤器类型非法。");
            Buffer.BlockCopy(inflated, src, cur, 0, rowBytes);
            src += rowBytes;

            for (int i = 0; i < rowBytes; i++)
            {
                int left = i >= bpp ? cur[i - bpp] : 0;
                int up = prev[i];
                int upLeft = i >= bpp ? prev[i - bpp] : 0;
                cur[i] = filter switch
                {
                    1 => (byte)(cur[i] + left),
                    2 => (byte)(cur[i] + up),
                    3 => (byte)(cur[i] + ((left + up) >> 1)),
                    4 => (byte)(cur[i] + Paeth(left, up, upLeft)),
                    _ => cur[i],
                };
            }

            Buffer.BlockCopy(cur, 0, result, y * rowBytes, rowBytes);
            (prev, cur) = (cur, prev);
        }
        return result;
    }

    private static int Paeth(int a, int b, int c)
    {
        int p = a + b - c;
        int pa = Math.Abs(p - a);
        int pb = Math.Abs(p - b);
        int pc = Math.Abs(p - c);
        if (pa <= pb && pa <= pc) return a;
        return pb <= pc ? b : c;
    }
}

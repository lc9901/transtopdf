using System.IO.Compression;
using Transtopdf.Pdf;

namespace Transtopdf.Tests;

/// <summary>测试用 PNG 编解码：仅 8-bit RGB、None filter，用于视觉回归基线读写。</summary>
internal static class TestPng
{
    public static byte[] EncodeRgb(int width, int height, byte[] rgb)
    {
        if (rgb.Length != width * height * 3)
            throw new ArgumentException("RGB 缓冲区长度与宽高不匹配。", nameof(rgb));

        using var ms = new MemoryStream();
        ms.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A });

        var ihdr = new byte[13];
        WriteInt32BE(ihdr, 0, width);
        WriteInt32BE(ihdr, 4, height);
        ihdr[8] = 8; // bit depth
        ihdr[9] = 2; // color type: RGB
        WriteChunk(ms, "IHDR", ihdr);

        byte[] raw = new byte[height * (1 + width * 3)];
        for (int y = 0; y < height; y++)
        {
            int row = y * (1 + width * 3);
            raw[row] = 0; // filter None
            Buffer.BlockCopy(rgb, y * width * 3, raw, row + 1, width * 3);
        }
        using var compressed = new MemoryStream();
        using (var zlib = new ZLibStream(compressed, CompressionLevel.Optimal, leaveOpen: true))
            zlib.Write(raw, 0, raw.Length);
        WriteChunk(ms, "IDAT", compressed.ToArray());
        WriteChunk(ms, "IEND", Array.Empty<byte>());
        return ms.ToArray();
    }

    /// <summary>解码本类生成的 RGB PNG（复用被测项目的 PngImageReader，避免另写解码器）。</summary>
    public static (int Width, int Height, byte[] Rgb) DecodeRgb(byte[] png)
    {
        if (png.Length < 33) throw new ArgumentException("PNG 数据过短。", nameof(png));
        int width = ReadInt32BE(png, 16);
        int height = ReadInt32BE(png, 20);
        var data = PngImageReader.Convert(png);
        if (data.Channels != 3 || data.PaletteHex is not null)
            throw new InvalidOperationException("基线 PNG 必须为 8-bit RGB。");
        int stride = 1 + width * 3;
        if (data.MainRaw.Length != height * stride)
            throw new InvalidOperationException("基线 PNG 像素长度不匹配。");
        byte[] rgb = new byte[width * height * 3];
        for (int y = 0; y < height; y++)
            Buffer.BlockCopy(data.MainRaw, y * stride + 1, rgb, y * width * 3, width * 3);
        return (width, height, rgb);
    }

    private static int ReadInt32BE(byte[] data, int offset)
        => (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];

    private static void WriteInt32BE(byte[] buffer, int offset, int value)
    {
        buffer[offset] = (byte)(value >> 24);
        buffer[offset + 1] = (byte)(value >> 16);
        buffer[offset + 2] = (byte)(value >> 8);
        buffer[offset + 3] = (byte)value;
    }

    private static void WriteChunk(Stream stream, string type, byte[] content)
    {
        byte[] typeBytes = System.Text.Encoding.ASCII.GetBytes(type);
        byte[] header = new byte[4];
        WriteInt32BE(header, 0, content.Length);
        stream.Write(header);
        stream.Write(typeBytes);
        stream.Write(content);
        byte[] crcInput = new byte[typeBytes.Length + content.Length];
        Buffer.BlockCopy(typeBytes, 0, crcInput, 0, typeBytes.Length);
        Buffer.BlockCopy(content, 0, crcInput, typeBytes.Length, content.Length);
        uint crc = Crc32(crcInput);
        byte[] crcBytes = new byte[4];
        WriteInt32BE(crcBytes, 0, unchecked((int)crc));
        stream.Write(crcBytes);
    }

    private static uint Crc32(byte[] data)
    {
        uint crc = 0xFFFFFFFF;
        foreach (byte b in data)
        {
            crc ^= b;
            for (int i = 0; i < 8; i++)
                crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1;
        }
        return ~crc;
    }
}

using System.Security.Cryptography;

namespace Transtopdf.Core;

/// <summary>公开、稳定的转换异常类型；错误消息不泄露宿主绝对路径。</summary>
public sealed class ConversionException : Exception
{
    public ConversionException(string message) : base(message) { }
    public ConversionException(string message, Exception innerException) : base(message, innerException) { }
}

/// <summary>RGB 颜色，分量范围 0..255。</summary>
public readonly record struct PdfColor(byte R, byte G, byte B)
{
    public static PdfColor Black => new(0, 0, 0);
    public static PdfColor White => new(255, 255, 255);
}

/// <summary>HarfBuzz 整形后的单个字形，XAdvance/XOffset/YOffset 为字体设计单位。</summary>
public readonly record struct ShapedGlyph(
    ushort GlyphId,
    uint Unicode,
    int XAdvance,
    int XOffset,
    int YOffset);

/// <summary>字体字节源。Data 为完整 SFNT/TTC 文件字节，FaceIndex 指定 TTC 中的面索引。</summary>
public sealed class FontSource
{
    private readonly string _key;
    private readonly string _subsetTag;

    public string FamilyName { get; }
    public byte[] Data { get; }
    public int FaceIndex { get; }
    public bool Bold { get; }
    public bool Italic { get; }

    /// <summary>
    /// 调用方请求斜体、但选中的字体文件本身不含斜体字形（如 SimHei / SimSun / 微软雅黑）时为 true。
    /// 写入器据此做合成斜体（文本矩阵斜切）；若字体自带斜体字形则为 false，避免二次倾斜。
    /// </summary>
    public bool SyntheticItalic { get; }

    /// <summary>
    /// 调用方请求粗体、但选中的字体文件本身不是粗体（如 SimHei / SimSun / 华文仿宋没有粗体变体）时为 true。
    /// 写入器据此做合成粗体（PDF 文本渲染模式 2 填充+描边）；字体自带粗体字形（msyhbd/Arial Bold 等）时为 false，
    /// 与 SyntheticItalic 同理避免二次加粗。
    /// </summary>
    public bool SyntheticBold { get; }

    /// <summary>基于字体字节的稳定标识，用于按字体分组与生成子集标签。</summary>
    public string Key => _key;

    /// <summary>6 字母 PDF 子集标签前缀（如 ABCDEF+）。</summary>
    public string SubsetTag => _subsetTag;

    public FontSource(string familyName, byte[] data, int faceIndex = 0, bool bold = false, bool italic = false,
        bool syntheticItalic = false, bool syntheticBold = false)
    {
        if (string.IsNullOrWhiteSpace(familyName))
            throw new ArgumentException("字体名称不能为空。", nameof(familyName));
        Data = data ?? throw new ArgumentNullException(nameof(data));
        if (data.Length == 0)
            throw new ArgumentException("字体字节不能为空。", nameof(data));
        if (faceIndex < 0)
            throw new ArgumentOutOfRangeException(nameof(faceIndex));

        FamilyName = familyName;
        FaceIndex = faceIndex;
        Bold = bold;
        Italic = italic;
        SyntheticItalic = syntheticItalic;
        SyntheticBold = syntheticBold;

        byte[] hash = SHA256.HashData(data);
        _key = Convert.ToHexString(hash.AsSpan(0, 8)) + ":" + faceIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
        const string alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        Span<char> tag = stackalloc char[6];
        for (int i = 0; i < 6; i++)
            tag[i] = alphabet[hash[i] % alphabet.Length];
        _subsetTag = new string(tag);
    }
}

/// <summary>写入层唯一输入指令。坐标单位统一为 PDF point，原点在页面左下角、Y 轴向上。</summary>
public abstract record DrawCommand;

public sealed record DrawTextCommand(
    double X,
    double BaselineY,
    string Text,
    IReadOnlyList<ShapedGlyph> Glyphs,
    FontSource Font,
    double FontSize,
    PdfColor Color) : DrawCommand;

public sealed record DrawRectangleCommand(
    double X,
    double Y,
    double Width,
    double Height,
    PdfColor? Fill,
    PdfColor? Stroke,
    double StrokeWidth) : DrawCommand;

public sealed record DrawLineCommand(
    double X1,
    double Y1,
    double X2,
    double Y2,
    PdfColor Color,
    double StrokeWidth) : DrawCommand;

/// <summary>可直接嵌入 PDF 的位图格式。</summary>
public enum PdfImageFormat
{
    Jpeg = 0,
    Png = 1,
}

/// <summary>
/// 图像字节源。Data 为原始 JPEG 或 PNG 文件字节；写入器直接嵌入，不重编码。
/// 通过 TryCreate 校验魔数与图像头，无法直接嵌入的格式返回 null。
/// </summary>
public sealed class PdfImageSource
{
    private readonly string _key;

    public PdfImageFormat Format { get; }
    public byte[] Data { get; }
    public int PixelWidth { get; }
    public int PixelHeight { get; }
    /// <summary>颜色通道数：JPEG 为 1/3/4；PNG 为不含 alpha 的主通道数（1 或 3）。</summary>
    public int ColorChannels { get; }
    public string Key => _key;

    private PdfImageSource(PdfImageFormat format, byte[] data, int pixelWidth, int pixelHeight, int colorChannels)
    {
        Format = format;
        Data = data;
        PixelWidth = pixelWidth;
        PixelHeight = pixelHeight;
        ColorChannels = colorChannels;
        _key = Convert.ToHexString(SHA256.HashData(data).AsSpan(0, 12));
    }

    /// <summary>根据文件魔数识别 JPEG / PNG 并校验基本头；不支持的图象返回 null。</summary>
    public static PdfImageSource? TryCreate(byte[] data)
    {
        if (data is null || data.Length < 24) return null;
        if (data.AsSpan(0, 8).SequenceEqual(PngSignature))
            return TryCreatePng(data);
        if (data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF)
            return TryCreateJpeg(data);
        return null;
    }

    private static readonly byte[] PngSignature = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };

    private static PdfImageSource? TryCreatePng(byte[] data)
    {
        // IHDR 固定位于 8..33：长度(4) + "IHDR"(4) + 宽(4) + 高(4) + bpc(1) + colorType(1) + ...
        if (data.Length < 33) return null;
        if (data[12] != 'I' || data[13] != 'H' || data[14] != 'D' || data[15] != 'R') return null;
        int width = ReadInt32BE(data, 16);
        int height = ReadInt32BE(data, 20);
        int bitDepth = data[24];
        int colorType = data[25];
        int interlace = data[28];
        if (width <= 0 || height <= 0) return null;
        if (bitDepth != 8 || interlace != 0) return null;
        if (colorType is not (0 or 2 or 3 or 4 or 6)) return null;
        int channels = colorType is 2 or 6 ? 3 : 1;
        return new PdfImageSource(PdfImageFormat.Png, data, width, height, channels);
    }

    private static PdfImageSource? TryCreateJpeg(byte[] data)
    {
        // 扫描 SOF0..SOF3 / SOF5..SOF7 / SOF9..SOF11 / SOF13..SOF15 获取宽高
        int pos = 2;
        while (pos + 9 < data.Length)
        {
            if (data[pos] != 0xFF) return null;
            while (pos < data.Length && data[pos] == 0xFF) pos++;
            if (pos >= data.Length) return null;
            byte marker = data[pos++];
            if (marker == 0xD9 || marker == 0xDA) break; // EOI / SOS
            if (marker == 0x01 || (marker >= 0xD0 && marker <= 0xD8)) continue;
            if (pos + 2 > data.Length) return null;
            int length = (data[pos] << 8) | data[pos + 1];
            if (length < 2 || pos + length > data.Length) return null;
            bool isSof = marker is >= 0xC0 and <= 0xCF &&
                marker is not (0xC4 or 0xC8 or 0xCC);
            if (isSof && length >= 7)
            {
                int height = (data[pos + 3] << 8) | data[pos + 4];
                int width = (data[pos + 5] << 8) | data[pos + 6];
                int components = data[pos + 7];
                if (width <= 0 || height <= 0 || components is not (1 or 3 or 4)) return null;
                return new PdfImageSource(PdfImageFormat.Jpeg, data, width, height, components);
            }
            pos += length;
        }
        return null;
    }

    private static int ReadInt32BE(byte[] data, int offset)
        => (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];
}

/// <summary>
/// 图片裁剪区域：四边各自裁掉的源图比例（0..1），Left/Right 为水平方向，Top/Bottom 为垂直方向。
/// 要求 Left+Right &lt; 1 且 Top+Bottom &lt; 1，否则视为无效裁剪。
/// </summary>
public readonly record struct ImageCrop(double Left, double Top, double Right, double Bottom)
{
    public bool IsEmpty => Left <= 0 && Top <= 0 && Right <= 0 && Bottom <= 0;
    public double VisibleWidth => 1 - Left - Right;
    public double VisibleHeight => 1 - Top - Bottom;
    public bool IsValid => Left >= 0 && Top >= 0 && Right >= 0 && Bottom >= 0 &&
                           VisibleWidth > 1e-6 && VisibleHeight > 1e-6;
}

/// <summary>按左下角原点坐标系放置一张位图；Crop 非空时只显示源图裁剪后的区域。</summary>
public sealed record DrawImageCommand(
    double X,
    double Y,
    double Width,
    double Height,
    PdfImageSource Image,
    ImageCrop? Crop = null) : DrawCommand;

/// <summary>内部跳转目标：目标页索引（从 0 起）与 PDF 坐标系下的落点。</summary>
public sealed record PdfDestination(int PageIndex, double X, double Y);

/// <summary>
/// PDF 大纲（书签）条目：Level 从 0 起表示层级，Destination 为目标页索引与 PDF 坐标。
/// 同层条目按加入顺序排列，写入器据此构造 /Outlines 父子与兄弟链。
/// </summary>
public sealed record PdfOutlineItem(
    string Title,
    PdfDestination Destination,
    int Level = 0);

/// <summary>
/// 链接注释：矩形以 PDF point 表示（原点左下），<see cref="Uri"/> 与 <see cref="Destination"/> 二选一。
/// </summary>
public sealed record PdfLinkAnnotation(
    double Left,
    double Bottom,
    double Right,
    double Top,
    string? Uri,
    PdfDestination? Destination);

/// <summary>
/// 外部超链接协议白名单：仅允许 http / https / mailto。
/// 解析层与写入层都必须调用，防止 file: 等本地协议注入。
/// </summary>
public static class LinkUriPolicy
{
    /// <summary>校验并规范化（去首尾空白）外部链接；协议不在白名单内返回 false。</summary>
    public static bool TryNormalize(string? raw, out string normalized)
    {
        normalized = string.Empty;
        if (string.IsNullOrWhiteSpace(raw)) return false;
        string candidate = raw.Trim();
        if (!Uri.TryCreate(candidate, UriKind.Absolute, out Uri? uri)) return false;
        if (uri.Scheme != Uri.UriSchemeHttp &&
            uri.Scheme != Uri.UriSchemeHttps &&
            uri.Scheme != "mailto")
            return false;
        if (uri.Scheme != "mailto" && string.IsNullOrEmpty(uri.Host)) return false;
        normalized = candidate;
        return true;
    }
}

/// <summary>单页绘制指令集合；Annotations 为可选的链接注释列表。</summary>
public sealed record PdfPage(
    double Width,
    double Height,
    IReadOnlyList<DrawCommand> Commands,
    IReadOnlyList<PdfLinkAnnotation>? Annotations = null);

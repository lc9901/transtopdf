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

    /// <summary>基于字体字节的稳定标识，用于按字体分组与生成子集标签。</summary>
    public string Key => _key;

    /// <summary>6 字母 PDF 子集标签前缀（如 ABCDEF+）。</summary>
    public string SubsetTag => _subsetTag;

    public FontSource(string familyName, byte[] data, int faceIndex = 0, bool bold = false, bool italic = false)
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

/// <summary>单页绘制指令集合。</summary>
public sealed record PdfPage(
    double Width,
    double Height,
    IReadOnlyList<DrawCommand> Commands);

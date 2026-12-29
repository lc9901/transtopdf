namespace Transtopdf.Docx;

/// <summary>
/// DOCX 主题字体（word/theme/theme1.xml 的 a:fontScheme）：主/次字体的西文与东亚字体名。
/// 供 w:rFonts 的 asciiTheme / hAnsiTheme / eastAsiaTheme 等主题引用解析为真实字体家族名。
/// </summary>
internal sealed class ThemeFonts
{
    public string? MajorLatin { get; init; }
    public string? MajorEastAsian { get; init; }
    public string? MinorLatin { get; init; }
    public string? MinorEastAsian { get; init; }

    /// <summary>
    /// 解析主题字体引用：majorHAnsi / majorAscii / majorEastAsia / minorHAnsi / minorAscii /
    /// minorEastAsia / majorBidi / minorBidi 等；东亚槽取主题东亚字体，其余取西文字体。
    /// 未知引用返回 null。
    /// </summary>
    public string? Resolve(string? themeReference, bool eastAsian)
    {
        if (string.IsNullOrWhiteSpace(themeReference)) return null;
        bool major = themeReference.StartsWith("major", StringComparison.OrdinalIgnoreCase);
        if (eastAsian) return major ? MajorEastAsian : MinorEastAsian;
        return major ? MajorLatin : MinorLatin;
    }
}

using System.Text;

namespace Transtopdf.PlainText;

/// <summary>
/// 纯文本编码探测与解码。.NET 8 默认不含 GBK/GB18030 代码页，静态构造时注册
/// <see cref="CodePagesEncodingProvider"/>（System.Text.Encoding.CodePages，MIT）。
/// 探测顺序：BOM（UTF-32/UTF-8/UTF-16）→ 无 BOM 的 UTF-16 NUL 分布启发 → 严格 UTF-8 → GB18030 → Latin-1 兜底。
/// 已知限制：极少数 GBK 字节序列恰好构成合法 UTF-8，会被误判为 UTF-8（业界通用启发式同样难以完全避免）。
/// </summary>
internal static class PlainTextEncoding
{
    private static readonly UTF8Encoding StrictUtf8 = new(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
    private static readonly UTF8Encoding LenientUtf8 = new(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: false);

    static PlainTextEncoding()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    /// <summary>解码字节流；返回文本与编码名称（BOM 已剔除）。</summary>
    public static (string Text, string EncodingName) Decode(byte[] data, WarningSink warnings)
    {
        if (data.Length == 0) return (string.Empty, "UTF-8");

        // UTF-32 LE 的 BOM（FF FE 00 00）以 FF FE 开头，必须先于 UTF-16 LE 判断
        if (data.Length >= 4 && data[0] == 0xFF && data[1] == 0xFE && data[2] == 0x00 && data[3] == 0x00)
        {
            warnings.Add("纯文本为 UTF-32 LE 编码。");
            return (new UTF32Encoding(bigEndian: false, byteOrderMark: false, throwOnInvalidCharacters: false)
                .GetString(data, 4, data.Length - 4), "UTF-32 LE");
        }
        if (data.Length >= 4 && data[0] == 0x00 && data[1] == 0x00 && data[2] == 0xFE && data[3] == 0xFF)
        {
            warnings.Add("纯文本为 UTF-32 BE 编码。");
            return (new UTF32Encoding(bigEndian: true, byteOrderMark: false, throwOnInvalidCharacters: false)
                .GetString(data, 4, data.Length - 4), "UTF-32 BE");
        }
        if (data.Length >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF)
            return (LenientUtf8.GetString(data, 3, data.Length - 3), "UTF-8");

        if (data.Length >= 2 && data[0] == 0xFF && data[1] == 0xFE)
            return (new UnicodeEncoding(bigEndian: false, byteOrderMark: false, throwOnInvalidBytes: false)
                .GetString(data, 2, data.Length - 2), "UTF-16 LE");
        if (data.Length >= 2 && data[0] == 0xFE && data[1] == 0xFF)
            return (new UnicodeEncoding(bigEndian: true, byteOrderMark: false, throwOnInvalidBytes: false)
                .GetString(data, 2, data.Length - 2), "UTF-16 BE");

        // 无 BOM 的 UTF-16：ASCII 为主时 NUL 字节固定落在偶数位（BE）或奇数位（LE）
        if (LooksLikeUtf16(data, out bool bigEndian))
        {
            string name = bigEndian ? "UTF-16 BE" : "UTF-16 LE";
            warnings.Add($"纯文本无 BOM，按 {name} 解码。");
            return (new UnicodeEncoding(bigEndian, byteOrderMark: false, throwOnInvalidBytes: false)
                .GetString(data), name);
        }

        try
        {
            return (StrictUtf8.GetString(data), "UTF-8");
        }
        catch (DecoderFallbackException)
        {
            // 非合法 UTF-8：中文 Windows 记事本默认 ANSI 文本为 GBK，用其超集 GB18030 解码
        }

        try
        {
            Encoding gb = Encoding.GetEncoding("GB18030");
            string text = gb.GetString(data);
            if (text.Contains('\uFFFD'))
                warnings.Add("GB18030 解码出现无法识别的字节，已替换为 U+FFFD。");
            else
                warnings.Add("纯文本非 UTF-8，已按 GB18030（GBK 超集）解码。");
            return (text, "GB18030");
        }
        catch (ArgumentException)
        {
            // ArgumentException 同时覆盖"代码页未注册"与 DecoderFallbackException（非法字节）
            warnings.Add("GB18030 不可用或解码失败，已按 Latin-1 兜底解码。");
            return (Encoding.Latin1.GetString(data), "Latin-1");
        }
    }

    /// <summary>无 BOM 时按 NUL 字节分布猜测 UTF-16；非偶数长度直接排除。</summary>
    private static bool LooksLikeUtf16(byte[] data, out bool bigEndian)
    {
        bigEndian = false;
        if (data.Length < 4 || data.Length % 2 != 0) return false;

        int sample = Math.Min(data.Length, 4096);
        sample -= sample % 2;
        int evenNul = 0, oddNul = 0;
        for (int i = 0; i < sample; i += 2)
        {
            if (data[i] == 0) evenNul++;
            if (data[i + 1] == 0) oddNul++;
        }
        int pairs = sample / 2;
        if (oddNul > pairs * 0.3 && oddNul > evenNul * 4) return true;
        if (evenNul > pairs * 0.3 && evenNul > oddNul * 4)
        {
            bigEndian = true;
            return true;
        }
        return false;
    }
}

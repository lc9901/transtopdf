namespace Transtopdf.Core;

/// <summary>
/// 字符脚本归类：判断字符属于东亚（中日韩）文字区间，决定排版时选用东亚字体还是西文字体。
/// 区间与 Word/PowerPoint 的东亚字符判定保持一致（CJK 部首扩展、假名、汉字、兼容汉字、CJK 标点与全角字符）。
/// </summary>
internal static class TextScript
{
    public static bool IsEastAsian(char c)
        => (c >= 0x2E80 && c <= 0x9FFF)
        || (c >= 0xF900 && c <= 0xFAFF)
        || (c >= 0xFE30 && c <= 0xFE4F)
        || (c >= 0xFF00 && c <= 0xFFEF);
}

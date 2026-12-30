using System.Globalization;
using System.Text;

namespace Transtopdf.Docx;

/// <summary>脚注/尾注/节页码编号格式化：覆盖 OOXML w:numFmt / w:pgNumType@w:fmt 的常用取值（十进制、罗马、字母、中文计数）。</summary>
internal static class NoteFormatter
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    public static string Format(int number, string? format)
    {
        if (number <= 0) return "";
        return (format ?? "decimal").Trim().ToLowerInvariant() switch
        {
            "decimal" or "decimalhalfwidth" or "" => number.ToString(Inv),
            "decimalzero" => number.ToString("00", Inv),
            "lowerroman" => ToRoman(number).ToLowerInvariant(),
            "upperroman" => ToRoman(number),
            "lowerletter" => ToLetters(number).ToLowerInvariant(),
            "upperletter" => ToLetters(number),
            "chinesecounting" or "chinesecountingthousand" or "ideographdigital" => ToChinese(number),
            "none" => "",
            _ => number.ToString(Inv),
        };
    }

    /// <summary>1..3999 标准罗马数字；超出范围回落阿拉伯数字。</summary>
    internal static string ToRoman(int number)
    {
        if (number <= 0 || number >= 4000) return number.ToString(Inv);
        int[] values = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
        string[] symbols = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
        var sb = new StringBuilder();
        int remaining = number;
        for (int i = 0; i < values.Length; i++)
        {
            while (remaining >= values[i])
            {
                sb.Append(symbols[i]);
                remaining -= values[i];
            }
        }
        return sb.ToString();
    }

    /// <summary>字母序号：1→A、26→Z、27→AA（Word 的 lowerLetter/upperLetter 语义）。</summary>
    internal static string ToLetters(int number)
    {
        if (number <= 0) return "";
        var sb = new StringBuilder();
        int n = number;
        while (n > 0)
        {
            n--;
            sb.Insert(0, (char)('A' + n % 26));
            n /= 26;
        }
        return sb.ToString();
    }

    /// <summary>中文计数：1→一、10→十、21→二十一；超过 99 回落阿拉伯数字。</summary>
    internal static string ToChinese(int number)
    {
        const string digits = "零一二三四五六七八九";
        if (number <= 0 || number > 99) return number.ToString(Inv);
        if (number < 10) return digits[number].ToString();
        int tens = number / 10;
        int ones = number % 10;
        var sb = new StringBuilder();
        if (tens > 1) sb.Append(digits[tens]);
        sb.Append('十');
        if (ones > 0) sb.Append(digits[ones]);
        return sb.ToString();
    }
}

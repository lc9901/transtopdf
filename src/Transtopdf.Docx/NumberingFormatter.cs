using System.Globalization;
using System.Text;

namespace Transtopdf.Docx;

/// <summary>按 numbering.xml 的 numFmt / lvlText 生成列表编号前缀并维护多级计数。</summary>
internal sealed class NumberingFormatter
{
    private readonly NumberingModel _numbering;
    private readonly Dictionary<(int NumId, int Level), int> _counters = new();

    public NumberingFormatter(NumberingModel numbering) => _numbering = numbering;

    public string Format(NumberingRef reference)
    {
        if (!_numbering.NumToAbstract.TryGetValue(reference.NumId, out int abstractId) ||
            !_numbering.AbstractNums.TryGetValue(abstractId, out var levels) ||
            !levels.TryGetValue(reference.LevelIndex, out var level))
            return "";

        int levelIndex = reference.LevelIndex;
        _counters[(reference.NumId, levelIndex)] =
            _counters.GetValueOrDefault((reference.NumId, levelIndex)) + 1;
        foreach (var key in _counters.Keys.Where(k => k.NumId == reference.NumId && k.Level > levelIndex).ToList())
            _counters.Remove(key);

        if (level.NumberFormat == "none") return "";
        if (level.NumberFormat == "bullet")
        {
            string text = level.LevelText.Replace("%1", "", StringComparison.Ordinal).Trim();
            return text.Length > 0 ? text[..1] : "•";
        }

        var sb = new StringBuilder();
        string pattern = level.LevelText;
        for (int i = 0; i < pattern.Length; i++)
        {
            if (pattern[i] == '%' && i + 1 < pattern.Length && char.IsDigit(pattern[i + 1]))
            {
                int refLevel = pattern[i + 1] - '1';
                int value = _counters.GetValueOrDefault((reference.NumId, refLevel));
                string? fmt = levels.TryGetValue(refLevel, out var refDef) ? refDef.NumberFormat : "decimal";
                sb.Append(FormatNumber(fmt, value));
                i++;
            }
            else
            {
                sb.Append(pattern[i]);
            }
        }
        return sb.ToString();
    }

    private static string FormatNumber(string fmt, int value)
    {
        if (value <= 0) return "";
        return fmt switch
        {
            "decimal" => value.ToString(CultureInfo.InvariantCulture),
            "decimalZero" => value.ToString("00", CultureInfo.InvariantCulture),
            "lowerLetter" => ToLetters(value, upper: false),
            "upperLetter" => ToLetters(value, upper: true),
            "lowerRoman" => ToRoman(value).ToLowerInvariant(),
            "upperRoman" => ToRoman(value),
            "chineseCounting" or "ideographDigital" => ToChinese(value),
            _ => value.ToString(CultureInfo.InvariantCulture),
        };
    }

    private static string ToLetters(int value, bool upper)
    {
        var sb = new StringBuilder();
        while (value > 0)
        {
            value--;
            sb.Insert(0, (char)('a' + value % 26));
            value /= 26;
        }
        return upper ? sb.ToString().ToUpperInvariant() : sb.ToString();
    }

    private static string ToRoman(int value)
    {
        if (value > 3999) return value.ToString(CultureInfo.InvariantCulture);
        string[,] table =
        {
            { "M", "1000" }, { "CM", "900" }, { "D", "500" }, { "CD", "400" },
            { "C", "100" }, { "XC", "90" }, { "L", "50" }, { "XL", "40" },
            { "X", "10" }, { "IX", "9" }, { "V", "5" }, { "IV", "4" }, { "I", "1" },
        };
        var sb = new StringBuilder();
        for (int i = 0; i < table.GetLength(0); i++)
        {
            int n = int.Parse(table[i, 1], CultureInfo.InvariantCulture);
            while (value >= n) { sb.Append(table[i, 0]); value -= n; }
        }
        return sb.ToString();
    }

    private static string ToChinese(int value)
    {
        if (value > 9999) return value.ToString(CultureInfo.InvariantCulture);
        string[] digits = { "零", "一", "二", "三", "四", "五", "六", "七", "八", "九" };
        string[] units = { "", "十", "百", "千" };
        var sb = new StringBuilder();
        bool zeroPending = false;
        int unit = 0;
        while (value > 0)
        {
            int d = value % 10;
            if (d == 0)
            {
                zeroPending = sb.Length > 0;
            }
            else
            {
                if (zeroPending) { sb.Append(digits[0]); zeroPending = false; }
                sb.Insert(0, units[unit]);
                sb.Insert(0, digits[d]);
            }
            value /= 10;
            unit++;
        }
        return sb.ToString();
    }
}

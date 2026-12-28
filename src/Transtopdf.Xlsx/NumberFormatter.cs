using System.Globalization;
using System.Text;

namespace Transtopdf.Xlsx;

/// <summary>
/// Excel 数字格式（内置 ID 0–49 与自定义 formatCode）：General、整数/小数/千分位、
/// 百分比、科学计数、货币/字面量、四段式正/负/零/文本、日期时间（1900/1904 系统）。
/// 仅做格式化，不做几何测量。
/// </summary>
internal static class NumberFormatter
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly DateOnly Date1900Epoch = new(1899, 12, 30); // 序列 > 60
    private static readonly DateOnly Date1900EarlyEpoch = new(1899, 12, 31); // 序列 1..59
    private static readonly DateOnly Date1904Epoch = new(1904, 1, 1);

    public static string Format(double value, CellStyleModel style, bool date1904, WarningSink warnings)
    {
        string? rawCode = style.NumFmtCode;
        if (string.IsNullOrWhiteSpace(rawCode) && style.NumFmtId is 0 or 49)
            return GeneralNumber(value);
        string code = rawCode ?? BuiltIn(style.NumFmtId);
        if (string.IsNullOrWhiteSpace(code) || code is "General" or "@")
            return GeneralNumber(value);

        var sections = SplitSections(code);
        int index = value < 0 && sections.Count > 1 ? 1 : (value == 0 && sections.Count > 2 ? 2 : 0);
        string raw = sections[index];
        string cleaned = Clean(raw, out bool supported);
        if (!supported || cleaned.Length == 0)
        {
            warnings.Add($"数字格式 {code} 暂不支持，已按 General 显示。");
            return GeneralNumber(value);
        }
        if (cleaned == "General") return GeneralNumber(value);
        if (cleaned == "@" && sections.Count == 4) return GeneralNumber(value);

        if (TryFormatDate(value, cleaned, date1904, out string dateText)) return dateText;
        if (TryFormatScientific(value, cleaned, out string sciText)) return sciText;
        return FormatNumeric(value, cleaned, index == 1);
    }

    public static string GeneralNumber(double value)
    {
        if (Math.Abs(value) >= 1e15 || (value != 0 && Math.Abs(value) < 1e-9))
            return value.ToString("G15", Inv);
        if (Math.Abs(value - Math.Round(value)) < 1e-9)
            return Math.Round(value).ToString(Inv);
        return value.ToString("0.############", Inv);
    }

    // ---------------- 内置格式 ----------------

    private static string BuiltIn(int id) => id switch
    {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "\"$\"#,##0_);(\"$\"#,##0)",
        6 => "\"$\"#,##0_);[Red](\"$\"#,##0)",
        7 => "\"$\"#,##0.00_);(\"$\"#,##0.00)",
        8 => "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        _ => string.Empty,
    };

    // ---------------- 分段与清理 ----------------

    private static List<string> SplitSections(string code)
    {
        var result = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < code.Length; i++)
        {
            char c = code[i];
            if (c == '"')
            {
                sb.Append(c);
                while (i + 1 < code.Length && code[i + 1] != '"') sb.Append(code[++i]);
                if (i + 1 < code.Length) sb.Append(code[++i]);
                continue;
            }
            if (c == '\\' || c == '_' || c == '*')
            {
                sb.Append(c);
                if (i + 1 < code.Length) sb.Append(code[++i]);
                continue;
            }
            if (c == '[')
            {
                int close = code.IndexOf(']', i);
                if (close < 0) break;
                sb.Append(code, i, close - i + 1);
                i = close;
                continue;
            }
            if (c == ';')
            {
                result.Add(sb.ToString());
                sb.Clear();
                continue;
            }
            sb.Append(c);
        }
        result.Add(sb.ToString());
        return result;
    }

    private static string Clean(string section, out bool supported)
    {
        supported = true;
        var sb = new StringBuilder();
        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            if (c == '"')
            {
                i++;
                while (i < section.Length && section[i] != '"') sb.Append(section[i++]); // 引号内为字面量
                continue;
            }
            if (c == '\\')
            {
                if (i + 1 < section.Length) sb.Append(section[++i]);
                continue;
            }
            if (c == '_' || c == '*')
            {
                i++; // 占位宽度/填充字符：跳过其后的一个字符
                continue;
            }
            if (c == '[')
            {
                int close = section.IndexOf(']', i);
                if (close < 0) { supported = false; return string.Empty; }
                string tag = section[(i + 1)..close];
                if (tag.Length > 0 && (char.IsDigit(tag[0]) || tag[0] is '>' or '<' or '='))
                {
                    supported = false; // 条件格式段无法仅凭数值静态选择
                    return string.Empty;
                }
                i = close;
                continue;
            }
            sb.Append(c);
        }
        return sb.ToString();
    }

    // ---------------- 数值与科学计数 ----------------

    private static string FormatNumeric(double value, string cleaned, bool negativeSection)
    {
        double scaled = negativeSection ? Math.Abs(value) : value;
        bool percent = cleaned.Contains('%');
        int trailingCommas = 0;
        var pattern = new StringBuilder();
        var prefix = new StringBuilder();
        var suffix = new StringBuilder();
        bool inNumber = false;
        bool numberStarted = false;

        foreach (char c in cleaned)
        {
            if (c is '0' or '#' or '?' or '.' or ',' or '%')
            {
                inNumber = true;
                numberStarted = true;
                if (c == '%') percent = true;
                else pattern.Append(c);
            }
            else if (!inNumber)
            {
                prefix.Append(c);
            }
            else
            {
                suffix.Append(c);
            }
        }
        if (!numberStarted) return cleaned;

        string numPattern = pattern.ToString();
        while (numPattern.EndsWith(','))
        {
            trailingCommas++;
            numPattern = numPattern[..^1];
        }
        if (trailingCommas > 0) scaled /= Math.Pow(1000, trailingCommas);
        if (percent) scaled *= 100;

        bool thousands = numPattern.Contains(',');
        string numericOnly = numPattern.Replace(",", string.Empty);
        int dot = numericOnly.IndexOf('.');
        int decimals = dot < 0 ? 0 : numericOnly[(dot + 1)..].Count(ch => ch is '0' or '#' or '?');
        int minIntDigits = dot < 0
            ? numericOnly.Count(ch => ch == '0')
            : numericOnly[..dot].Count(ch => ch == '0');
        decimals = Math.Clamp(decimals, 0, 10);

        scaled = Math.Round(scaled, decimals, MidpointRounding.AwayFromZero);
        string formatted = scaled.ToString((thousands ? "N" : "F") + decimals.ToString(Inv), Inv);
        if (minIntDigits > 1 && decimals == 0)
        {
            string sign = formatted.StartsWith("-", StringComparison.Ordinal) ? "-" : string.Empty;
            string digits = formatted.TrimStart('-');
            if (digits.Length < minIntDigits) formatted = sign + digits.PadLeft(minIntDigits, '0');
        }
        return prefix + formatted + (percent ? "%" : string.Empty) + suffix;
    }

    private static bool TryFormatScientific(double value, string cleaned, out string result)
    {
        result = string.Empty;
        int ePos = cleaned.IndexOfAny(new[] { 'E', 'e' });
        if (ePos < 0) return false;
        string mantissa = cleaned[..ePos];
        int decimals = mantissa.Contains('.')
            ? mantissa[(mantissa.IndexOf('.') + 1)..].Count(ch => ch is '0' or '#' or '?')
            : 0;
        decimals = Math.Clamp(decimals, 0, 10);
        var prefix = new StringBuilder();
        var suffix = new StringBuilder();
        var num = new StringBuilder();
        bool inNumber = false;
        foreach (char c in mantissa)
        {
            if (c is '0' or '#' or '?' or '.') { inNumber = true; num.Append(c); }
            else if (!inNumber) prefix.Append(c);
            else suffix.Append(c);
        }
        if (num.Length == 0) return false;
        string expPattern = cleaned[(ePos + 1)..];
        int expDigits = Math.Max(1, expPattern.Count(ch => ch == '0'));
        int exponent = value == 0 ? 0 : (int)Math.Floor(Math.Log10(Math.Abs(value)));
        double mantissaValue = value == 0 ? 0 : value / Math.Pow(10, exponent);
        mantissaValue = Math.Round(mantissaValue, decimals, MidpointRounding.AwayFromZero);
        if (Math.Abs(mantissaValue) >= 10)
        {
            mantissaValue /= 10;
            exponent++;
        }
        string mantissaText = mantissaValue.ToString("F" + decimals.ToString(Inv), Inv);
        string exponentText = (exponent < 0 ? "-" : "+") + Math.Abs(exponent).ToString("D" + expDigits, Inv);
        result = prefix + mantissaText + "E" + exponentText + suffix;
        return true;
    }

    // ---------------- 日期与时间 ----------------

    private static bool TryFormatDate(double value, string cleaned, bool date1904, out string result)
    {
        result = string.Empty;
        if (!HasDateTokens(cleaned)) return false;

        // 展开 [h] / [m] / [s] 累计时段
        string pattern = cleaned
            .Replace("[h]", "\u0001", StringComparison.OrdinalIgnoreCase)
            .Replace("[m]", "\u0002", StringComparison.OrdinalIgnoreCase)
            .Replace("[s]", "\u0003", StringComparison.OrdinalIgnoreCase);
        if (pattern.IndexOfAny(new[] { '[', ']' }) >= 0) return false;

        double days = Math.Floor(value);
        double frac = value - days;
        if (!date1904 && days == 60)
        {
            // 1900 系统的历史偏差：序列 60 是 1900-02-29，按 1900-02-28 近似
            days = 59;
        }
        DateTime date;
        try
        {
            var epoch = date1904 ? Date1904Epoch : (days <= 60 ? Date1900EarlyEpoch : Date1900Epoch);
            date = epoch.ToDateTime(TimeOnly.MinValue)
                .AddDays((int)days)
                .AddSeconds(Math.Round(frac * 86400, MidpointRounding.AwayFromZero));
        }
        catch (ArgumentOutOfRangeException)
        {
            return false;
        }

        bool hasAmPm = pattern.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) ||
                       pattern.Contains("A/P", StringComparison.OrdinalIgnoreCase);
        var sb = new StringBuilder();
        int i = 0;
        while (i < pattern.Length)
        {
            char c = pattern[i];
            if (c is '\u0001' or '\u0002' or '\u0003')
            {
                int count = 1;
                while (i + count < pattern.Length && pattern[i + count] == c) count++;
                double elapsed = c == '\u0001' ? (value * 24)
                    : c == '\u0002' ? (value * 24 * 60)
                    : (value * 24 * 3600);
                sb.Append(Math.Floor(elapsed).ToString(Inv));
                i += count;
                continue;
            }
            if (c is 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S')
            {
                char lower = char.ToLowerInvariant(c);
                int start = i;
                while (i < pattern.Length && char.ToLowerInvariant(pattern[i]) == lower) i++;
                int count = i - start;
                bool minute = lower == 'm' &&
                    (HasTokenBefore(pattern, start, 'h') || HasTokenBefore(pattern, start, 's')) &&
                    !HasTokenAfter(pattern, i, 'd') && !HasTokenAfter(pattern, i, 'y');
                sb.Append(lower switch
                {
                    'y' => count >= 4 ? date.Year.ToString("D4", Inv) : (date.Year % 100).ToString("D2", Inv),
                    'm' => minute ? date.Minute.ToString(count >= 2 ? "D2" : "", Inv)
                                  : date.Month.ToString(count >= 2 ? "D2" : "", Inv),
                    'd' => date.Day.ToString(count >= 2 ? "D2" : "", Inv),
                    'h' => hasAmPm
                        ? (date.Hour % 12 == 0 ? 12 : date.Hour % 12).ToString(count >= 2 ? "D2" : "", Inv)
                        : date.Hour.ToString(count >= 2 ? "D2" : "", Inv),
                    's' => date.Second.ToString(count >= 2 ? "D2" : "", Inv),
                    _ => string.Empty,
                });
                continue;
            }
            if (pattern.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase))
            {
                sb.Append(date.Hour < 12 ? "AM" : "PM");
                i += 5;
                continue;
            }
            if (pattern.AsSpan(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase))
            {
                sb.Append(date.Hour < 12 ? "A" : "P");
                i += 3;
                continue;
            }
            sb.Append(c);
            i++;
        }
        result = sb.ToString();
        return true;
    }

    private static bool HasDateTokens(string cleaned)
    {
        foreach (char c in cleaned)
            if (c is 'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 'h' or 'H' or 's' or 'S' or '\u0001' or '\u0002' or '\u0003')
                return true;
        return false;
    }

    private static bool HasTokenBefore(string pattern, int index, char token)
    {
        for (int i = 0; i < index; i++)
            if (char.ToLowerInvariant(pattern[i]) == token) return true;
        return false;
    }

    private static bool HasTokenAfter(string pattern, int index, char token)
    {
        for (int i = index; i < pattern.Length; i++)
            if (char.ToLowerInvariant(pattern[i]) == token) return true;
        return false;
    }
}

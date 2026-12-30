using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Tabular;

/// <summary>
/// CSV / TSV 解析：CSV 遵循 RFC 4180（引号包围、"" 转义、引号内换行与分隔符）；
/// TSV 仅按制表符切列，引号视为普通字符。编码探测复用纯文本模块。
/// </summary>
internal static class TabularParser
{
    public const long MaxInputBytes = 50L * 1024 * 1024;
    public const int MaxRows = 200_000;
    public const int MaxColumns = 1_024;

    public static TabularDocument Parse(Stream input, char delimiter, WarningSink warnings)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        if (delimiter != ',' && delimiter != '\t')
            throw new ArgumentOutOfRangeException(nameof(delimiter), "仅支持逗号与制表符分隔。");

        using var buffer = new MemoryStream();
        input.CopyTo(buffer);
        byte[] data = buffer.ToArray();
        if (data.Length > MaxInputBytes)
            throw new ConversionException($"输入超过 {MaxInputBytes / (1024 * 1024)} MB 上限，无法转换。");

        (string text, string encodingName) = PlainTextEncoding.Decode(data, warnings);
        return ParseText(text, delimiter, encodingName, warnings);
    }

    internal static TabularDocument ParseText(string text, char delimiter, string encodingName, WarningSink warnings)
    {
        var doc = new TabularDocument { Delimiter = delimiter, EncodingName = encodingName };
        if (text.Length == 0) return doc;

        bool csvQuotes = delimiter == ',';
        var rows = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;
        bool fieldQuoted = false;
        int controlChars = 0;

        void EndField()
        {
            string raw = field.ToString();
            var clean = new StringBuilder(raw.Length);
            foreach (char c in raw)
            {
                if (c == '\t')
                {
                    clean.Append("    ");
                    controlChars++;
                }
                else if ((c < 0x20 && c != '\n' && c != '\r') || c == 0x7F)
                {
                    controlChars++;
                }
                else
                {
                    clean.Append(c);
                }
            }
            row.Add(clean.ToString());
            field.Clear();
            fieldQuoted = false;
        }

        void EndRow()
        {
            rows.Add(row);
            if (rows.Count > MaxRows)
                throw new ConversionException($"表格行数超过 {MaxRows} 上限，无法转换。");
            row = new List<string>();
        }

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        field.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    field.Append(c);
                }
                continue;
            }

            if (csvQuotes && c == '"' && field.Length == 0 && !fieldQuoted)
            {
                inQuotes = true;
                fieldQuoted = true;
            }
            else if (c == delimiter)
            {
                EndField();
                if (row.Count > MaxColumns)
                    throw new ConversionException($"表格列数超过 {MaxColumns} 上限，无法转换。");
            }
            else if (c == '\r' || c == '\n')
            {
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                EndField();
                EndRow();
            }
            else
            {
                field.Append(c);
            }
        }

        if (inQuotes)
            warnings.Add("CSV 存在未闭合的引号，已按文件末尾闭合处理。");

        char last = text[^1];
        bool endsWithNewline = last == '\n' || last == '\r';
        if (!endsWithNewline)
        {
            EndField();
            EndRow();
        }
        else if (rows.Count > 0 && rows[^1].Count == 1 && rows[^1][0].Length == 0)
        {
            // 文件末尾的单个换行只结束最后一条记录，不额外生成空行
            rows.RemoveAt(rows.Count - 1);
        }

        int maxCols = 0;
        foreach (var r in rows) maxCols = Math.Max(maxCols, r.Count);
        if (maxCols > MaxColumns)
            throw new ConversionException($"表格列数超过 {MaxColumns} 上限，无法转换。");

        if (controlChars > 0)
            warnings.Add($"已剔除 {controlChars} 个控制字符或展开制表符。");

        foreach (var r in rows)
        {
            var tabularRow = new TabularRow();
            for (int c = 0; c < maxCols; c++)
                tabularRow.Cells.Add(new TabularCell(c < r.Count ? r[c] : string.Empty));
            doc.Rows.Add(tabularRow);
        }
        return doc;
    }
}

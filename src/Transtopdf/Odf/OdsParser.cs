using System.Text.RegularExpressions;
using System.Xml.Linq;
using Transtopdf.Core;
using Transtopdf.PlainText;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>ODS（OpenDocument Spreadsheet）解析：工作表顺序、重复行列、合并单元格与打印范围。</summary>
internal static class OdsParser
{
    private static readonly Regex PrintRangeRegex = new(
        @"^\$?[^.]+\.\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    public static OdfDocument Parse(OdfPackage package)
    {
        var doc = new OdfDocument { MimeType = OdfPipeline.MimeSpreadsheet };
        var styles = package.StyleResolver;
        var warnings = package.Warnings;
        doc.PageLayout = styles.GetPageLayout(styles.FindMasterPage(null)?.Attr(Style, "name"));

        XElement? spreadsheet = package.Content.Root?.Element(Office + "body")?.Element(Office + "spreadsheet");
        if (spreadsheet is null) throw new ConversionException("ODS 缺少 office:body/office:spreadsheet。");

        foreach (var tableEl in spreadsheet.Elements(Table + "table"))
        {
            if (tableEl.Attr(Table, "print") == "false") continue;
            OdfTable table = OdfTableParser.Parse(tableEl, styles, warnings);
            if (!string.IsNullOrEmpty(table.PrintRange))
            {
                ApplyPrintRange(table, table.PrintRange!, warnings);
            }
            doc.Tables.Add(table);
        }
        return doc;
    }

    private static void ApplyPrintRange(OdfTable table, string raw, WarningSink warnings)
    {
        var parts = raw.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length > 1) warnings.Add("ODS 打印区域包含多个范围，仅使用第一个。");
        var match = PrintRangeRegex.Match(parts[0]);
        if (!match.Success)
        {
            warnings.Add("ODS 打印区域格式无法解析，已按整表输出。");
            return;
        }
        int c1 = ColumnIndex(match.Groups[1].Value) - 1;
        int r1 = int.Parse(match.Groups[2].Value) - 1;
        int c2 = ColumnIndex(match.Groups[3].Value) - 1;
        int r2 = int.Parse(match.Groups[4].Value) - 1;
        if (r1 < 0 || c1 < 0 || r2 < r1 || c2 < c1)
        {
            warnings.Add("ODS 打印区域坐标无效，已按整表输出。");
            return;
        }

        if (r1 > 0) table.Rows.RemoveRange(0, Math.Min(r1, table.Rows.Count));
        if (r2 + 1 < table.Rows.Count) table.Rows.RemoveRange(r2 + 1, table.Rows.Count - (r2 + 1));
        foreach (var row in table.Rows)
        {
            if (c1 > 0 && row.Cells.Count > c1) row.Cells.RemoveRange(0, Math.Min(c1, row.Cells.Count));
            if (c2 + 1 < row.Cells.Count) row.Cells.RemoveRange(c2 + 1, row.Cells.Count - (c2 + 1));
        }
        if (c1 > 0 && table.ColumnWidths.Count > c1) table.ColumnWidths.RemoveRange(0, Math.Min(c1, table.ColumnWidths.Count));
        if (c2 + 1 < table.ColumnWidths.Count)
            table.ColumnWidths.RemoveRange(c2 + 1, table.ColumnWidths.Count - (c2 + 1));
    }

    private static int ColumnIndex(string letters)
    {
        int value = 0;
        foreach (char c in letters.ToUpperInvariant())
        {
            if (c < 'A' || c > 'Z') return 0;
            value = value * 26 + (c - 'A' + 1);
        }
        return value;
    }
}

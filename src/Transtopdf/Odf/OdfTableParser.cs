using System.Globalization;
using System.Xml.Linq;
using Transtopdf.PlainText;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>ODF 表格解析（ODT text:table 与 ODS table:table 共用）：列宽、重复行列、合并格与单元格样式。</summary>
internal static class OdfTableParser
{
    public const int MaxRows = 200_000;
    public const int MaxColumns = 1_024;

    public static OdfTable Parse(XElement tableElement, OdfStyleResolver styles, WarningSink warnings)
    {
        var table = new OdfTable
        {
            Name = tableElement.Attr(Table, "name") ?? string.Empty,
            PrintRange = tableElement.Attr(Table, "print-ranges"),
        };

        bool repeatHeader = tableElement.Attr(Table, "header-rows") == "repeat" ||
                            tableElement.Attr(Table, "header-columns") == "repeat";

        foreach (var col in tableElement.Elements(Table + "table-column"))
        {
            double width = styles.Resolve(col.Attr(Table, "style-name"), "table-column").ColumnWidth ?? 0;
            int repeat = Math.Min(MaxColumns - table.ColumnWidths.Count, Math.Max(1, col.IntAttr(Table, "number-columns-repeated", 1)));
            for (int i = 0; i < repeat; i++) table.ColumnWidths.Add(width);
            if (table.ColumnWidths.Count >= MaxColumns) break;
        }

        ParseRows(tableElement, table, styles, warnings, header: false);
        if (repeatHeader && table.Rows.Count > 0) table.HeaderRowCount = 1;
        return table;
    }

    private static void ParseRows(XElement container, OdfTable table, OdfStyleResolver styles,
        WarningSink warnings, bool header)
    {
        foreach (var element in container.Elements())
        {
            if (element.Name == Table + "table-header-rows")
            {
                ParseRows(element, table, styles, warnings, header: true);
                continue;
            }
            if (element.Name != Table + "table-row") continue;

            int rowRepeat = element.IntAttr(Table, "number-rows-repeated", 1);
            if (table.Rows.Count + rowRepeat > MaxRows)
            {
                warnings.Add("ODF 表格行数超过安全上限，已截断。");
                rowRepeat = Math.Max(0, MaxRows - table.Rows.Count);
            }
            if (rowRepeat <= 0) return;

            var rowStyle = styles.Resolve(element.Attr(Table, "style-name"), "table-row");
            var rowCells = ParseRow(element, styles, warnings, header);
            for (int r = 0; r < rowRepeat; r++)
            {
                var copied = new OdfTableRow { Style = rowStyle, IsHeader = header };
                foreach (var cell in rowCells) copied.Cells.Add(cell);
                table.Rows.Add(copied);
            }
        }
    }

    private static List<OdfTableCell> ParseRow(XElement row, OdfStyleResolver styles,
        WarningSink warnings, bool header)
    {
        var cells = new List<OdfTableCell>();
        foreach (var element in row.Elements())
        {
            if (element.Name != Table + "table-cell" && element.Name != Table + "covered-table-cell") continue;
            int repeat = element.IntAttr(Table, "number-columns-repeated", 1);
            if (repeat > MaxColumns) repeat = MaxColumns;
            if (cells.Count + repeat > MaxColumns)
            {
                warnings.Add("ODF 表格列数超过安全上限，已截断。");
                repeat = Math.Max(0, MaxColumns - cells.Count);
            }
            if (repeat <= 0) break;

            var cellStyle = styles.Resolve(element.Attr(Table, "style-name"), "table-cell");
            var textStyle = styles.Resolve(element.Attr(Table, "style-name"), "text");
            cellStyle = OdfInlineParser.Merge(cellStyle, textStyle);
            cellStyle.VerticalAlign = textStyle.VerticalAlign ?? cellStyle.VerticalAlign;

            var cell = new OdfTableCell
            {
                Style = cellStyle,
                Covered = element.Name == Table + "covered-table-cell",
                ColSpan = Math.Max(1, element.IntAttr(Table, "number-columns-spanned", 1)),
                RowSpan = Math.Max(1, element.IntAttr(Table, "number-rows-spanned", 1)),
            };
            ParseCellContent(element, cell, styles);

            for (int i = 0; i < repeat; i++) cells.Add(i == 0 ? cell : CloneCell(cell));
        }
        return cells;
    }

    private static OdfTableCell CloneCell(OdfTableCell cell)
    {
        var copy = new OdfTableCell
        {
            Style = cell.Style, Covered = cell.Covered, ColSpan = cell.ColSpan, RowSpan = cell.RowSpan,
        };
        foreach (var p in cell.Paragraphs) copy.Paragraphs.Add(p);
        return copy;
    }

    private static void ParseCellContent(XElement cellElement, OdfTableCell cell, OdfStyleResolver styles)
    {
        var paragraphs = cellElement.Elements(Text + "p").ToList();
        if (paragraphs.Count > 0)
        {
            foreach (var p in paragraphs)
            {
                var para = new OdfParagraph();
                OdfStyle paraStyle = OdfInlineParser.Merge(cell.Style,
                    styles.Resolve(p.Attr(Text, "style-name"), "paragraph"));
                para.Style = paraStyle;
                OdfInlineParser.Parse(p, styles, paraStyle, para.Runs);
                cell.Paragraphs.Add(para);
            }
            return;
        }
        string display = FormatCellValue(cellElement);
        cell.Paragraphs.Add(new OdfParagraph { Style = cell.Style });
        if (display.Length > 0)
            cell.Paragraphs[0].Runs.Add(new OdfRun(display, cell.Style));
    }

    /// <summary>无 text:p 时按 office:value-type / office:value 生成基本显示文本（不实现完整 ODF number-style）。</summary>
    private static string FormatCellValue(XElement cellElement)
    {
        string? valueType = cellElement.Attr(Office, "value-type");
        // 日期/时间/布尔/字符串单元格使用各自专用的值属性，并非 office:value
        string? raw = cellElement.Attr(Office, "value")
            ?? cellElement.Attr(Office, "date-value")
            ?? cellElement.Attr(Office, "time-value")
            ?? cellElement.Attr(Office, "boolean-value")
            ?? cellElement.Attr(Office, "string-value");
        if (valueType is null || raw is null) return string.Empty;
        switch (valueType)
        {
            case "float":
            case "currency":
            case "percentage":
                if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
                    return raw;
                if (valueType == "percentage") return (number * 100).ToString("0.##", CultureInfo.InvariantCulture) + "%";
                string? currency = cellElement.Attr(Office, "currency");
                string formatted = number.ToString(number % 1 == 0 ? "0" : "0.##", CultureInfo.InvariantCulture);
                return valueType == "currency" && !string.IsNullOrEmpty(currency) ? currency + formatted : formatted;
            case "date":
                return cellElement.Attr(Office, "date-value") ?? raw;
            case "time":
                return cellElement.Attr(Office, "time-value") ?? raw;
            case "boolean":
                return raw == "true" ? "TRUE" : "FALSE";
            default:
                return raw;
        }
    }
}

namespace Transtopdf.Tabular;

/// <summary>CSV / TSV 解析结果：按行保存的矩形单元格网格与探测到的源编码。</summary>
internal sealed class TabularDocument
{
    public List<TabularRow> Rows { get; } = new();
    public string EncodingName { get; set; } = "UTF-8";
    public char Delimiter { get; init; } = ',';
}

internal sealed class TabularRow
{
    public List<TabularCell> Cells { get; } = new();
}

internal sealed class TabularCell
{
    public string Text { get; }
    public TabularCell(string text) => Text = text;
}

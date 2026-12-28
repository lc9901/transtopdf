namespace Transtopdf.PlainText;

/// <summary>纯文本解析结果：按逻辑行保存的文本流与探测到的源编码名称。</summary>
internal sealed class PlainTextModel
{
    public List<PlainTextLine> Lines { get; } = new();

    /// <summary>探测到的源编码（如 UTF-8、UTF-16 LE、GB18030），供告警与测试断言。</summary>
    public string EncodingName { get; set; } = "UTF-8";
}

/// <summary>一个逻辑行；StartsNewPage 为 true 表示该行来自换页符（\f）之后，必须从新页顶部开始。</summary>
internal sealed record PlainTextLine(string Text, bool StartsNewPage = false);

/// <summary>解析与布局共用的去重告警收集器（与 Xlsx/Pptx 同形，各自 internal 以保持项目间零耦合）。</summary>
internal sealed class WarningSink
{
    private readonly List<string> _items = new();
    private readonly HashSet<string> _seen = new(StringComparer.Ordinal);

    public IReadOnlyList<string> Items => _items;

    public void Add(string message)
    {
        if (_seen.Add(message)) _items.Add(message);
    }
}

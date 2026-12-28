namespace Transtopdf.Markdown;

/// <summary>Markdown 解析结果：块级树与探测到的源编码名称。</summary>
internal sealed class MarkdownDocument
{
    public List<MdBlock> Blocks { get; } = new();

    /// <summary>探测到的源编码（如 UTF-8、GB18030），供告警与测试断言。</summary>
    public string EncodingName { get; set; } = "UTF-8";
}

/// <summary>块级元素基类。</summary>
internal abstract record MdBlock;

/// <summary>段落；行内换行以 <see cref="MdRun.Text"/> 中的 '\n' 表示硬换行。</summary>
internal sealed record MdParagraph(IReadOnlyList<MdRun> Runs) : MdBlock;

/// <summary>ATX / Setext 标题（Level 1–6）。</summary>
internal sealed record MdHeading(int Level, IReadOnlyList<MdRun> Runs) : MdBlock;

/// <summary>围栏代码块；Code 保留原始换行（'\n'），不解析行内标记。</summary>
internal sealed record MdCodeBlock(string? Language, string Code) : MdBlock;

/// <summary>分隔线（--- / *** / ___）。</summary>
internal sealed record MdThematicBreak : MdBlock;

/// <summary>独占段落的图片。</summary>
internal sealed record MdImageBlock(string Source, string? Title, string Alt) : MdBlock;

/// <summary>引用块（可嵌套）。</summary>
internal sealed record MdQuote(IReadOnlyList<MdBlock> Children) : MdBlock;

/// <summary>有序/无序列表；Start 为起始编号（无序列表为 0）。</summary>
internal sealed record MdListBlock(bool Ordered, int Start, IReadOnlyList<MdListItem> Items) : MdBlock;

/// <summary>列表项：CheckState 为 null 非任务列表，0 未勾选，1 已勾选；Number 为该项序号（1 起）。</summary>
internal sealed record MdListItem(int? CheckState, int Number, IReadOnlyList<MdBlock> Children);

/// <summary>GFM 管道表格：表头 + 数据行；Aligns 与列一一对应（left/center/right）。</summary>
internal sealed record MdTable(IReadOnlyList<string> Aligns,
    IReadOnlyList<MdTableCell> Header, IReadOnlyList<IReadOnlyList<MdTableCell>> Rows) : MdBlock;

/// <summary>表格单元格（行内 run 列表）。</summary>
internal sealed record MdTableCell(IReadOnlyList<MdRun> Runs);

[Flags]
internal enum MdRunFlags
{
    None = 0,
    Bold = 1,
    Italic = 2,
    Code = 4,
    Strike = 8,
    /// <summary>围栏代码块内部文本（等宽字体但不画行内代码底色，整块背景由布局层绘制）。</summary>
    CodeBlock = 16,
}

/// <summary>行内文本片段：统一承载文字、样式标记与所属链接地址。</summary>
internal sealed record MdRun(string Text, MdRunFlags Flags = MdRunFlags.None, string? LinkUri = null);

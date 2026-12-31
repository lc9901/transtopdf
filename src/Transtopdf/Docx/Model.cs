using Transtopdf.Core;

namespace Transtopdf.Docx;

internal enum ParagraphAlignment { Left, Center, Right, Justify }

/// <summary>制表位类型（w:tab@val）：left/center/right 等，当前支持左/中/右对齐。</summary>
internal enum TabAlignment { Left, Center, Right, Decimal, Bar }

/// <summary>制表位定义（w:tabs/w:tab）：Position 为自左缩进（版面相对左边界）起算的 pt 位置。</summary>
internal sealed record TabStopDef(double Position, TabAlignment Alignment = TabAlignment.Left, string Leader = "none");

internal sealed class ParagraphProperties
{
    public string? StyleId { get; set; }
    public ParagraphAlignment Alignment { get; set; } = ParagraphAlignment.Left;
    public bool AlignmentSet { get; set; }
    public double LeftIndent { get; set; }
    public double RightIndent { get; set; }
    public double FirstLineIndent { get; set; }
    public double SpaceBefore { get; set; }
    public double SpaceAfter { get; set; }
    /// <summary>
    /// 是否显式声明过 w:spacing@before / @after。仅凭值 0 无法区分「未声明」与「显式 0」：
    /// 显式 0 必须覆盖样式继承的段前/段后距（中文 Title 等样式常带 before/after，段落再写 0 清零）。
    /// </summary>
    public bool SpaceBeforeSet { get; set; }
    public bool SpaceAfterSet { get; set; }
    /// <summary>w:spacing@beforeAutospacing/afterAutospacing：true 时忽略 before/after 与 *Lines，按自动段距；null 未声明。</summary>
    public bool? SpaceBeforeAuto { get; set; }
    public bool? SpaceAfterAuto { get; set; }
    /// <summary>w:spacing@beforeLines/afterLines：以「百分之一行」为单位的段前/段后距；0 视为未以行指定（回落 before/after）。</summary>
    public double? SpaceBeforeLines { get; set; }
    public double? SpaceAfterLines { get; set; }
    /// <summary>行距：自动行距时为倍数（缺省单倍），exact/atLeast 时为磅值（point）。</summary>
    public double LineSpacing { get; set; } = 1.0;
    /// <summary>
    /// pPr/rPr 是否显式声明过 w:spacing@line。用于让显式单倍行距（line=240 → 1.0）覆盖样式继承的多倍行距：
    /// 仅凭 LineSpacing==1.0 无法区分「未声明」与「显式单倍」。
    /// </summary>
    public bool LineSpacingSet { get; set; }
    public bool LineSpacingExact { get; set; }
    public bool LineSpacingAtLeast { get; set; }
    /// <summary>w:outlineLvl（0..8 为大纲层级，9 表示正文）；null 表示未声明，可继承样式层级。</summary>
    public int? OutlineLevel { get; set; }
    public bool KeepNext { get; set; }
    public bool KeepLines { get; set; }
    public bool PageBreakBefore { get; set; }
    /// <summary>pPr 中是否显式出现过 w:keepNext/w:keepLines/w:pageBreakBefore。
    /// 这些开关可写 w:val="0" 取消样式继承（WPS 会给普通段落逐个写出 val="0"），
    /// 只看元素是否存在会把整篇文档误判为强制分页/与下段同页。</summary>
    public bool KeepNextSet { get; set; }
    public bool KeepLinesSet { get; set; }
    public bool PageBreakBeforeSet { get; set; }
    /// <summary>w:snapToGrid：是否对齐文档网格；null 表示未声明（继承缺省 true）。</summary>
    public bool? SnapToGrid { get; set; }
    /// <summary>段落四边边框（w:pBdr）；null 表示未声明（沿用样式继承值，显式 w:val="none/nil" 存 Present=false 以取消继承）。</summary>
    public ParagraphBorder? BorderTop { get; set; }
    public ParagraphBorder? BorderBottom { get; set; }
    public ParagraphBorder? BorderLeft { get; set; }
    public ParagraphBorder? BorderRight { get; set; }
    public NumberingRef? Numbering { get; set; }
    public double DefaultTabStop { get; set; } = 36;
    public List<TabStopDef> TabStops { get; set; } = new();
}

internal sealed class RunProperties
{
    public string? StyleId { get; set; }
    /// <summary>西文字体家族名（w:rFonts/@ascii 或 @hAnsi，或由 asciiTheme/hAnsiTheme 解析）。</summary>
    public string? AsciiFont { get; set; }
    /// <summary>东亚字体家族名（w:rFonts/@eastAsia 或由 eastAsiaTheme 解析）。</summary>
    public string? EastAsiaFont { get; set; }
    public double? FontSize { get; set; }
    public bool Bold { get; set; }
    /// <summary>rPr 中是否显式出现过 w:b（用于允许 w:b w:val="0" 取消样式继承的粗体）。</summary>
    public bool BoldSet { get; set; }
    public bool Italic { get; set; }
    /// <summary>rPr 中是否显式出现过 w:i（用于允许 w:i w:val="0" 取消样式继承的斜体）。</summary>
    public bool ItalicSet { get; set; }
    public bool Underline { get; set; }
    public bool Strike { get; set; }
    public bool Superscript { get; set; }
    public PdfColor? Color { get; set; }
    public double CharacterSpacing { get; set; }
}

/// <summary>脚注/尾注编号格式与起始、重启规则（来自 settings.xml 的 footnotePr / endnotePr）。</summary>
internal sealed class NoteSettings
{
    public string FootnoteNumberFormat { get; set; } = "decimal";
    public string EndnoteNumberFormat { get; set; } = "lowerRoman";
    public int FootnoteStart { get; set; } = 1;
    public int EndnoteStart { get; set; } = 1;
    public string FootnoteRestart { get; set; } = "continuous";
    public string EndnoteRestart { get; set; } = "continuous";
}

/// <summary>单条脚注/尾注内容；IsSeparator/IsContinuationSeparator 对应 Word 的特殊分隔注（不按正文渲染）。</summary>
internal sealed class NoteModel
{
    public int Id { get; init; }
    public bool IsEndnote { get; init; }
    public bool IsSeparator { get; init; }
    public bool IsContinuationSeparator { get; init; }
    public List<BlockNode> Blocks { get; init; } = new();
}

internal sealed record NumberingRef(int NumId, int LevelIndex);

internal abstract record BlockNode;

internal sealed record ParagraphNode(ParagraphProperties Properties, List<InlineNode> Inlines) : BlockNode;

internal sealed record TableNode(TableProperties Properties, List<TableRowNode> Rows) : BlockNode;

internal abstract record InlineNode;

internal sealed record RunNode(RunProperties Properties, string Text) : InlineNode;

/// <summary>
/// 符号字符（w:sym）：Font 为 w:font 指定的符号字体家族名（如 Wingdings 2），CodePoint 为 w:char 的码位。
/// 布局阶段优先用符号字体自身字形渲染，字体缺失时按映射表转 Unicode 等价字符（见 FontResolver.ResolveSymbol）。
/// </summary>
internal sealed record SymbolNode(string Font, int CodePoint, RunProperties Properties) : InlineNode;

internal sealed record TabNode(RunProperties Properties) : InlineNode;

internal sealed record BreakNode(RunProperties Properties, bool PageBreak, bool ColumnBreak = false) : InlineNode;

internal sealed record FieldNode(string Instruction, List<InlineNode> CachedResult) : InlineNode;

/// <summary>
/// 浮动对象锚点定位（wp:anchor 的 positionH/positionV 或 VML 的 margin-left/top 与相对基准）。
/// From 为基准名（page/margin/column/character/paragraph/line），Offset 为相对基准的偏移（pt）；
/// Align 非空时（left/center/right/top/bottom/inside/outside）按对齐规则忽略 Offset。
/// WrapMode 为文字环绕方式（none/square/tight/through/topAndBottom，后两者在布局层按 square 矩形近似）；
/// WrapDistance* 为对象与环绕文字之间的四侧间距（pt，来自 wp:anchor@distX 或 wrapSquare@distX）；
/// BehindDoc 对应 wp:anchor@behindDoc（置于文字下方，不参与文字避让）；
/// RelativeHeight 对应 wp:anchor@relativeHeight，仅为建议高度，实际用作同页浮动对象的绘制层序（值大者在上）。
/// </summary>
internal sealed record AnchorPosition(
    string? HorizontalFrom, double HorizontalOffset, string? HorizontalAlign,
    string? VerticalFrom, double VerticalOffset, string? VerticalAlign,
    string WrapMode = "none",
    double WrapDistanceLeft = 0, double WrapDistanceTop = 0,
    double WrapDistanceRight = 0, double WrapDistanceBottom = 0,
    bool BehindDoc = false,
    int RelativeHeight = 0);

/// <summary>
/// 文本框（DrawingML wps:txbx / VML v:textbox）：尺寸、内边距与填充描边已换算为 pt，
/// Blocks 为可递归布局的完整块级内容流。Anchor 非空表示浮动定位（脱离正文流）。
/// </summary>
internal sealed record TextBoxNode(
    double Width,
    double Height,
    double InsetLeft,
    double InsetTop,
    double InsetRight,
    double InsetBottom,
    PdfColor? Fill,
    PdfColor? Stroke,
    double StrokeWidth,
    AnchorPosition? Anchor,
    List<BlockNode> Blocks,
    bool AutoFit = false) : InlineNode;

/// <summary>可直接嵌入 PDF 的内联插图；Width/Height 已换算为 PDF point，Crop 为可选的源图裁剪区域。</summary>
internal sealed record ImageNode(
    PdfImageSource Image, double Width, double Height, bool IsFloating, ImageCrop? Crop = null,
    AnchorPosition? Anchor = null) : InlineNode;

/// <summary>
/// 超链接节点：Uri 为通过协议白名单校验的外部地址，Anchor 为文档内书签名称，二者至少一个非空。
/// 布局阶段按行拆分并记录每段矩形，最终写成 PDF /Link 注释。
/// </summary>
internal sealed record HyperlinkNode(string? Uri, string? Anchor, List<InlineNode> Children) : InlineNode;

/// <summary>书签起点（w:bookmarkStart）；布局阶段记录所在页与纵向位置，作为内部链接目标。</summary>
internal sealed record BookmarkNode(string Name) : InlineNode;

/// <summary>
/// 脚注/尾注引用（w:footnoteReference / w:endnoteReference）：Id 指向 footnotes.xml / endnotes.xml 中的注；
/// 编号由布局前的文档序预扫描统一分配，布局时渲染为上标并登记到所在页的注区。
/// </summary>
internal sealed record NoteReferenceNode(int Id, bool IsEndnote, RunProperties Properties) : InlineNode;

/// <summary>脚注/尾注内容起始处的编号占位（w:footnoteRef / w:endnoteRef），渲染为对应注编号的上标。</summary>
internal sealed record NoteMarkerNode(bool IsEndnote, RunProperties Properties) : InlineNode;

/// <summary>不受支持的图形/对象占位标记，按 ConversionOptions.ImageFallback 处理。</summary>
internal sealed record UnsupportedObjectNode(string Kind) : InlineNode;

internal sealed record BorderInfo(bool Present, PdfColor Color, double Width);

/// <summary>
/// 段落边框（w:pBdr 的 top/bottom/left/right）：Present=false 表示显式取消除继承；
/// Width 为线宽 pt（w:sz 为 1/8 pt），Space 为线到段落的距离 pt（w:space，0..31）。
/// 边框样式（single/double/dashed 等）当前统一按实线绘制。
/// </summary>
internal sealed record ParagraphBorder(bool Present, PdfColor Color, double Width, double Space);

/// <summary>
/// 表格或单元格四边及内部边框；null 表示未声明（单元格未声明的边须回落表级边框），
/// BorderInfo(Present=false) 表示显式 w:val="none"/"nil" 取消继承的边框。
/// </summary>
internal sealed class TableBorders
{
    public BorderInfo? Top { get; set; }
    public BorderInfo? Bottom { get; set; }
    public BorderInfo? Left { get; set; }
    public BorderInfo? Right { get; set; }
    public BorderInfo? InsideH { get; set; }
    public BorderInfo? InsideV { get; set; }
}

internal sealed class TableProperties
{
    public double[] ColumnWidths { get; set; } = Array.Empty<double>();
    public double Width { get; set; }
    public double LeftIndent { get; set; }
    public TableBorders Borders { get; set; } = new();
    public double CellMarginLeft { get; set; } = 5.4;
    public double CellMarginRight { get; set; } = 5.4;
    public double CellMarginTop { get; set; } = 0;
    public double CellMarginBottom { get; set; } = 0;
    public string? StyleId { get; set; }
}

internal sealed class TableRowNode
{
    public bool IsHeader { get; set; }
    public bool CantSplit { get; set; }
    public double Height { get; set; }
    public bool HeightExact { get; set; }
    public List<TableCellNode> Cells { get; set; } = new();
}

/// <summary>表格单元格垂直对齐（w:tcPr/w:vAlign，缺省 top）。</summary>
internal enum TableCellVerticalAlign
{
    Top,
    Center,
    Bottom,
}

internal sealed class TableCellNode
{
    public int GridSpan { get; set; } = 1;
    public bool IsVMergeContinue { get; set; }
    /// <summary>w:tcPr/w:vAlign：单元格内容在行高（vMerge 合并区为合并区总高）内的垂直对齐方式。</summary>
    public TableCellVerticalAlign VerticalAlign { get; set; } = TableCellVerticalAlign.Top;
    public double? Width { get; set; }
    public PdfColor? Shading { get; set; }
    public TableBorders? Borders { get; set; }
    public double? MarginLeft { get; set; }
    public double? MarginRight { get; set; }
    public double? MarginTop { get; set; }
    public double? MarginBottom { get; set; }
    public List<BlockNode> Blocks { get; set; } = new();
}

internal sealed class SectionModel
{
    public double PageWidth { get; set; } = 595.3;   // A4
    public double PageHeight { get; set; } = 841.9;
    public double MarginTop { get; set; } = 72;
    public double MarginBottom { get; set; } = 72;
    public double MarginLeft { get; set; } = 72;
    public double MarginRight { get; set; } = 72;
    public double Gutter { get; set; }
    /// <summary>页眉距页面顶端距离（pt，w:pgMar@header，缺省 36pt）。</summary>
    public double HeaderDistance { get; set; } = 36;
    /// <summary>页脚距页面底端距离（pt，w:pgMar@footer，缺省 36pt）。</summary>
    public double FooterDistance { get; set; } = 36;
    /// <summary>分栏数（w:cols@num，默认 1）。</summary>
    public int ColumnCount { get; set; } = 1;
    /// <summary>栏间距，pt（w:cols@space，默认 720 twips = 36pt）。</summary>
    public double ColumnSpacing { get; set; } = 36;
    /// <summary>是否在栏间绘制竖向分隔线（w:cols@sep）。</summary>
    public bool ColumnSeparator { get; set; }
    /// <summary>w:cols@equalWidth；为 false 时各栏宽度取自 ExplicitColumnWidths（当前仅支持等宽，不等宽由布局层告警并回落等宽）。</summary>
    public bool EqualColumns { get; set; } = true;
    /// <summary>w:cols/w:col@w 声明的各栏宽度（pt，按顺序）。</summary>
    public List<double> ExplicitColumnWidths { get; set; } = new();
    public bool DifferentFirstPage { get; set; }
    public int? PageNumberStart { get; set; }
    /// <summary>w:pgNumType@w:fmt：本节页码显示格式（decimal/lowerRoman/upperRoman/lowerLetter/upperLetter 等），缺省 decimal。</summary>
    public string PageNumberFormat { get; set; } = "decimal";
    /// <summary>w:docGrid@type（default/lines/linesAndChars/snapToChars）；null 表示未声明。</summary>
    public string? DocGridType { get; set; }
    /// <summary>w:docGrid@linePitch（twips 转 pt）：行网格每格的纵向间距；0 表示未声明。</summary>
    public double DocGridLinePitch { get; set; }
    /// <summary>w:docGrid@charSpace（twips 转 pt）：字符网格额外字距，当前仅记录不参与排版。</summary>
    public double DocGridCharSpace { get; set; }
    /// <summary>
    /// 本节是否启用行网格：type 为 lines 或 linesAndChars 且 linePitch &gt; 0。
    /// default（或未声明）表示无网格，snapToChars 仅字符网格，均不参与行高吸附。
    /// </summary>
    public bool HasLineGrid => DocGridLinePitch > 0.5 &&
        (string.Equals(DocGridType, "lines", StringComparison.OrdinalIgnoreCase) ||
         string.Equals(DocGridType, "linesAndChars", StringComparison.OrdinalIgnoreCase));
    public string? HeaderDefaultId { get; set; }
    public string? HeaderFirstId { get; set; }
    public string? HeaderEvenId { get; set; }
    public string? FooterDefaultId { get; set; }
    public string? FooterFirstId { get; set; }
    public string? FooterEvenId { get; set; }
    public List<BlockNode> Blocks { get; set; } = new();
}

internal sealed class ParagraphStyleDef
{
    public string? BasedOn { get; set; }
    public ParagraphProperties Paragraph { get; set; } = new();
    public RunProperties Run { get; set; } = new();
}

internal sealed class CharacterStyleDef
{
    public string? BasedOn { get; set; }
    public RunProperties Run { get; set; } = new();
}

internal sealed class StyleSheet
{
    public ParagraphProperties DefaultParagraph { get; set; } = new();
    public RunProperties DefaultRun { get; set; } = new();
    public Dictionary<string, ParagraphStyleDef> ParagraphStyles { get; set; } = new(StringComparer.Ordinal);
    public Dictionary<string, CharacterStyleDef> CharacterStyles { get; set; } = new(StringComparer.Ordinal);
    public string? DefaultParagraphStyleId { get; set; }
    public string? DefaultCharacterStyleId { get; set; }
}

internal sealed class NumberingLevelDef
{
    public int LevelIndex { get; set; }
    public string NumberFormat { get; set; } = "decimal";
    public string LevelText { get; set; } = "%1.";
    public double LeftIndent { get; set; }
    public double Hanging { get; set; }
    public string? FontFamily { get; set; }
}

internal sealed class NumberingModel
{
    public Dictionary<int, Dictionary<int, NumberingLevelDef>> AbstractNums { get; set; } = new();
    public Dictionary<int, int> NumToAbstract { get; set; } = new();
}

internal sealed class HeaderFooterModel
{
    public List<BlockNode> Blocks { get; set; } = new();
}

internal sealed class DocumentModel
{
    public required List<SectionModel> Sections { get; init; }
    public required StyleSheet Styles { get; init; }
    public required NumberingModel Numbering { get; init; }
    public required Dictionary<string, HeaderFooterModel> HeaderFooters { get; init; }
    /// <summary>word/fontTable.xml 的 w:name → w:altName 字体别名，供 FontResolver 就近回退。</summary>
    public Dictionary<string, string> FontAliases { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public required Dictionary<int, NoteModel> Footnotes { get; init; }
    public required Dictionary<int, NoteModel> Endnotes { get; init; }
    public required NoteSettings Notes { get; init; }
    public bool EvenAndOddHeaders { get; init; }
    public double DefaultTabStop { get; init; } = 36;
}

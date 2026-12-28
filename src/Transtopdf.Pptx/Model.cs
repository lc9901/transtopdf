using Transtopdf.Core;

namespace Transtopdf.Pptx;

/// <summary>
/// PPTX 演示文稿 IR（内部类型，不暴露到公开 API）。
/// 长度单位统一为 PDF point（1pt = 12700 EMU），坐标原点为幻灯片左上角、Y 轴向下；
/// 布局引擎输出 DrawCommand 时再转换为 PDF 左下角原点坐标系。
/// </summary>
internal sealed class PresentationModel
{
    public double Width { get; init; } = 720;
    public double Height { get; init; } = 540;
    public List<SlideModel> Slides { get; } = new();
}

internal sealed class SlideModel
{
    public string Name { get; init; } = string.Empty;
    public BackgroundModel? Background { get; init; }
    public List<ShapeNode> Shapes { get; } = new();
}

internal sealed class BackgroundModel
{
    public PdfColor? SolidColor { get; init; }
    public PdfImageSource? Image { get; init; }
}

/// <summary>形状公共变换：左上角坐标与尺寸（pt）、旋转角（度，正值为顺时针，绕中心）与翻转。</summary>
internal abstract class ShapeNode
{
    public string Name { get; init; } = string.Empty;
    public double X { get; init; }
    public double Y { get; init; }
    public double Width { get; init; }
    public double Height { get; init; }
    public double RotationDegrees { get; init; }
    public bool FlipH { get; init; }
    public bool FlipV { get; init; }
    /// <summary>形状级超链接（p:cNvPr/a:hlinkClick），经协议白名单校验后的 URI。</summary>
    public string? Hyperlink { get; init; }
}

internal enum PresetGeometryKind
{
    Rectangle,
    RoundRectangle,
    Ellipse,
    Line,
    Other,
}

internal sealed class AutoShapeNode : ShapeNode
{
    public PresetGeometryKind Geometry { get; init; }
    /// <summary>原始几何名（prst 值或 "custom"），用于告警与后续阶段映射。</summary>
    public string? PresetName { get; init; }
    public FillModel Fill { get; init; } = FillModel.None;
    public LineModel? Line { get; init; }
    public TextBodyModel? Text { get; init; }
}

internal sealed class ConnectorNode : ShapeNode
{
    public required LineModel Line { get; init; }
}

internal sealed class PictureNode : ShapeNode
{
    public required PdfImageSource Image { get; init; }
    public ImageCrop? Crop { get; init; }
}

/// <summary>暂不支持对象的占位框（图表、SmartArt、OLE、未知图形等），由 ImageFallbackPolicy 决定保留或跳过。</summary>
internal sealed class PlaceholderNode : ShapeNode
{
    public required string Kind { get; init; }
}

/// <summary>组合形状（p:grpSp）：子形状坐标按 chOff/chExt 映射到外层 off/ext。</summary>
internal sealed class GroupNode : ShapeNode
{
    public double ChildOffsetX { get; init; }
    public double ChildOffsetY { get; init; }
    public double ChildExtentWidth { get; init; }
    public double ChildExtentHeight { get; init; }
    public List<ShapeNode> Children { get; } = new();
}

/// <summary>表格（p:graphicFrame → a:tbl）：列宽、行高与单元格内容。</summary>
internal sealed class TableNode : ShapeNode
{
    public List<TableColumn> Columns { get; } = new();
    public List<TableRow> Rows { get; } = new();
}

internal sealed record TableColumn(double Width);

internal sealed class TableRow
{
    public double Height { get; init; }
    public List<TableCell> Cells { get; } = new();
}

internal sealed class TableCell
{
    public int ColumnSpan { get; init; } = 1;
    public int RowSpan { get; init; } = 1;
    public bool IsMergedContinuation { get; init; }
    public FillModel Fill { get; init; } = FillModel.None;
    public TableBorders Borders { get; init; } = TableBorders.Empty;
    public double MarginLeft { get; init; }
    public double MarginTop { get; init; }
    public double MarginRight { get; init; }
    public double MarginBottom { get; init; }
    public TextAnchor Anchor { get; init; } = TextAnchor.Top;
    public TextBodyModel? Text { get; init; }
}

internal sealed record TableBorders(LineModel? Left, LineModel? Right, LineModel? Top, LineModel? Bottom)
{
    public static TableBorders Empty { get; } = new(null, null, null, null);
}

internal abstract record FillModel
{
    public static FillModel None { get; } = new NoneFill();

    public sealed record SolidFill(PdfColor Color) : FillModel;

    private sealed record NoneFill : FillModel;
}

internal sealed record LineModel(PdfColor Color, double Width);

internal enum TextAnchor
{
    Top,
    Middle,
    Bottom,
}

internal enum TextAlign
{
    Left,
    Center,
    Right,
    Justify,
}

internal enum AutoFitMode
{
    None,
    Norm,
    Shape,
}

internal sealed class TextBodyModel
{
    public double LeftInset { get; init; }
    public double TopInset { get; init; }
    public double RightInset { get; init; }
    public double BottomInset { get; init; }
    public TextAnchor Anchor { get; init; } = TextAnchor.Top;
    public bool Wrap { get; init; } = true;
    public AutoFitMode AutoFit { get; init; }
    /// <summary>a:normAutofit@fontScale（1/1000 百分比）；为空时由布局引擎按溢出比例估算。</summary>
    public double? FontScale { get; init; }
    /// <summary>a:normAutofit@lnSpcReduction（1/1000 百分比）。</summary>
    public double LineSpacingReduction { get; init; }
    public List<TextParagraph> Paragraphs { get; } = new();
}

/// <summary>自动编号规则（a:buAutoNum），在解析文本体时按级别计数生成 BulletText。</summary>
internal sealed record BulletNumbering(string Type, int StartAt, int Level);

internal sealed class TextParagraph
{
    public TextAlign Align { get; init; } = TextAlign.Left;
    public int Level { get; init; }
    public double MarginLeft { get; init; }
    public double Indent { get; init; }
    public double SpaceBefore { get; init; }
    public double SpaceAfter { get; init; }
    /// <summary>百分比行距（100000 = 100%，按单倍行距 1.2×字号 折算）。</summary>
    public double LineSpacingMultiplier { get; init; } = 1.0;
    /// <summary>固定磅值行距（a:spcPts）；非空时优先于百分比行距。</summary>
    public double? LineSpacingExact { get; init; }
    /// <summary>段落默认字符样式（空段落行高与未显式指定字号的 run 兜底）。</summary>
    public TextStyle DefaultStyle { get; init; } = new();
    /// <summary>项目符号或自动编号文本（含尾随空格），空表示无项目符号。</summary>
    public string? BulletText { get; set; }
    public string? BulletFont { get; init; }
    public PdfColor? BulletColor { get; init; }
    public BulletNumbering? Numbering { get; init; }
    public List<TextInline> Inlines { get; } = new();
}

internal abstract record TextInline;

internal sealed record TextRun(string Text, TextStyle Style) : TextInline;

internal sealed record LineBreakInline : TextInline;

/// <summary>字符样式。LatinFont/EastAsianFont 为空时由 FontResolver 走默认字体回退。</summary>
internal sealed record TextStyle
{
    public string? LatinFont { get; init; }
    public string? EastAsianFont { get; init; }
    public double FontSize { get; init; } = 18;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public PdfColor Color { get; init; } = PdfColor.Black;
    /// <summary>基线偏移占字号的比例（a:baseline 千分比 / 100000）：正值为上标，负值为下标。</summary>
    public double BaselineFraction { get; init; }
    /// <summary>字符级超链接（a:rPr/a:hlinkClick），经协议白名单校验后的 URI。</summary>
    public string? Hyperlink { get; init; }
}

/// <summary>解析与布局共用的去重告警收集器：相同消息只记录一次。</summary>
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

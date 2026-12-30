using Transtopdf.Core;

namespace Transtopdf.Odf;

/// <summary>ODF 页面几何（单位：PDF point，原点左下；内部排版使用页顶向下）。</summary>
internal sealed record OdfPageLayout(double Width, double Height,
    double MarginLeft, double MarginRight, double MarginTop, double MarginBottom)
{
    public static OdfPageLayout A4 => new(595.28, 841.89, 72, 72, 72, 72);
    public static OdfPageLayout DefaultSlide => new(793.70, 595.28, 0, 0, 0, 0);
    public double ContentWidth => Math.Max(1, Width - MarginLeft - MarginRight);
    public double ContentHeight => Math.Max(1, Height - MarginTop - MarginBottom);
}

/// <summary>ODF 样式属性集合；未指定的数值字段为 null，由默认值或上层继承补齐。</summary>
internal sealed class OdfStyle
{
    public string? FontFamily { get; set; }
    public double? FontSize { get; set; }
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public PdfColor? Color { get; set; }
    public PdfColor? Background { get; set; }
    public PdfColor? BorderColor { get; set; }
    public double? BorderWidth { get; set; }
    public string? TextAlign { get; set; }
    public string? VerticalAlign { get; set; }
    public double? MarginLeft { get; set; }
    public double? MarginRight { get; set; }
    public double? MarginTop { get; set; }
    public double? MarginBottom { get; set; }
    public double? PaddingLeft { get; set; }
    public double? PaddingRight { get; set; }
    public double? PaddingTop { get; set; }
    public double? PaddingBottom { get; set; }
    public double? TextIndent { get; set; }
    public double? LineHeight { get; set; }
    /// <summary>LineHeight 为百分比倍数（如 150% → 1.5）时为 true，绝对长度（pt）时为 false。</summary>
    public bool LineHeightIsMultiple { get; set; }
    public double? ColumnWidth { get; set; }
    public double? RowHeight { get; set; }
    public bool WrapText { get; set; } = true;

    public OdfStyle Clone() => new()
    {
        FontFamily = FontFamily, FontSize = FontSize, Bold = Bold, Italic = Italic,
        Color = Color, Background = Background, BorderColor = BorderColor, BorderWidth = BorderWidth,
        TextAlign = TextAlign, VerticalAlign = VerticalAlign,
        MarginLeft = MarginLeft, MarginRight = MarginRight, MarginTop = MarginTop, MarginBottom = MarginBottom,
        PaddingLeft = PaddingLeft, PaddingRight = PaddingRight, PaddingTop = PaddingTop, PaddingBottom = PaddingBottom,
        TextIndent = TextIndent, LineHeight = LineHeight, LineHeightIsMultiple = LineHeightIsMultiple,
        ColumnWidth = ColumnWidth, RowHeight = RowHeight,
        WrapText = WrapText,
    };
}

/// <summary>行内文本片段：文本、样式与外部链接（已通过 LinkUriPolicy 校验）。</summary>
internal sealed record OdfRun(string Text, OdfStyle Style, string? LinkUri = null);

/// <summary>ODT / ODP 文本框中的段落。</summary>
internal sealed class OdfParagraph
{
    public List<OdfRun> Runs { get; } = new();
    public OdfStyle Style { get; set; } = new();
    /// <summary>标题大纲级别（1 起）；0 表示正文。</summary>
    public int OutlineLevel { get; set; }
    /// <summary>非空时作为列表项符号或编号前缀，悬挂缩进由 Style.MarginLeft/TextIndent 决定。</summary>
    public string? ListMarker { get; set; }
    /// <summary>页码字段（page-number / page-count）；非空时按当前页与总页数回填。</summary>
    public string? PageField { get; set; }
}

/// <summary>ODF 表格单元格（ODT text:table 与 ODS table:table 共用）。</summary>
internal sealed class OdfTableCell
{
    public List<OdfParagraph> Paragraphs { get; } = new();
    public OdfStyle Style { get; set; } = new();
    public int ColSpan { get; set; } = 1;
    public int RowSpan { get; set; } = 1;
    public bool Covered { get; set; }
}

internal sealed class OdfTableRow
{
    public List<OdfTableCell> Cells { get; } = new();
    public OdfStyle Style { get; set; } = new();
    public bool IsHeader { get; set; }
}

internal sealed class OdfTable
{
    public string Name { get; set; } = string.Empty;
    public List<double> ColumnWidths { get; } = new();
    public List<OdfTableRow> Rows { get; } = new();
    public int HeaderRowCount { get; set; }
    public string? PrintRange { get; set; }
}

/// <summary>ODF 帧：图片、文本框或几何形状（矩形/椭圆近似外接矩形）。</summary>
internal sealed class OdfFrame
{
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public OdfStyle Style { get; set; } = new();
    public PdfImageSource? Image { get; set; }
    public List<OdfParagraph> Paragraphs { get; } = new();
    public string ShapeKind { get; set; } = "text-box";
    public double? EndX { get; set; }
    public double? EndY { get; set; }
    public bool IsAbsolute { get; set; }
    public int ZIndex { get; set; }
}

/// <summary>页眉/页脚段落集合。</summary>
internal sealed class OdfHeaderFooter
{
    public List<OdfParagraph> Left { get; } = new();
    public List<OdfParagraph> Center { get; } = new();
    public List<OdfParagraph> Right { get; } = new();
    public bool HasContent => Left.Count > 0 || Center.Count > 0 || Right.Count > 0;
}

/// <summary>ODF 文档统一模型；按 mimetype 只填充对应的一种内容集合。</summary>
internal sealed class OdfDocument
{
    public string MimeType { get; init; } = string.Empty;
    public OdfPageLayout PageLayout { get; set; } = OdfPageLayout.A4;
    public OdfHeaderFooter Header { get; } = new();
    public OdfHeaderFooter Footer { get; } = new();
    public List<OdfParagraph> Paragraphs { get; } = new();
    public List<OdfTable> Tables { get; } = new();
    public List<OdfFrame> Frames { get; } = new();
    public List<OdfSlide> Slides { get; } = new();
    /// <summary>ODT 正文块按文档顺序保存，保证段落/表格/图片交错时的层序与位置正确。</summary>
    public List<OdfBodyBlock> Blocks { get; } = new();
    /// <summary>布局阶段收集的大纲条目，最终写入 PDF /Outlines。</summary>
    public List<PdfOutlineItem> Outlines { get; } = new();
}

internal sealed class OdfSlide
{
    public string Name { get; set; } = string.Empty;
    public bool Hidden { get; set; }
    public PdfColor? Background { get; set; }
    public PdfImageSource? BackgroundImage { get; set; }
    public List<OdfFrame> Frames { get; } = new();
}

internal abstract record OdfBodyBlock;
internal sealed record OdfParagraphBlock(OdfParagraph Paragraph) : OdfBodyBlock;
internal sealed record OdfTableBlock(OdfTable Table) : OdfBodyBlock;
internal sealed record OdfFrameBlock(OdfFrame Frame) : OdfBodyBlock;

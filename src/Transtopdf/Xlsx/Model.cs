using Transtopdf.Core;

namespace Transtopdf.Xlsx;

/// <summary>
/// XLSX 工作簿 IR（内部类型，不暴露到公开 API）。
/// 行列为 1 起；长度单位统一为 PDF point（1pt = 12700 EMU，1 英寸 = 72pt）。
/// </summary>
internal sealed class WorkbookModel
{
    public bool Date1904 { get; init; }
    public StyleTable Styles { get; init; } = new();
    public List<SheetModel> Sheets { get; } = new();
}

internal sealed class SheetModel
{
    public string Name { get; init; } = string.Empty;
    public int Index { get; init; }
    public double DefaultColWidth { get; init; } = 8.43;
    public double DefaultRowHeight { get; init; } = 15;
    public List<ColumnRange> Columns { get; } = new();
    public Dictionary<int, RowModel> Rows { get; } = new();
    public Dictionary<(int Row, int Col), CellModel> Cells { get; } = new();
    public List<MergedRange> Merges { get; } = new();
    public List<DrawingAnchorModel> Drawings { get; } = new();
    public List<ConditionalFormatRule> ConditionalFormats { get; } = new();
    public PageSetupModel PageSetup { get; } = new();
    public string? PrintArea { get; init; }
    public (int FirstRow, int LastRow)? PrintTitleRows { get; set; }
    public (int FirstCol, int LastCol)? PrintTitleCols { get; set; }
    public int MaxRow { get; set; }
    public int MaxCol { get; set; }
}

internal sealed record ColumnRange(int Min, int Max, double WidthChars, bool Hidden);

internal sealed class RowModel
{
    public int Index { get; init; }
    public double Height { get; init; } = 15;
    public bool Hidden { get; init; }
}

internal sealed class CellModel
{
    public int Row { get; init; }
    public int Col { get; init; }
    public string Text { get; init; } = string.Empty;
    public bool IsNumber { get; init; }
    public double NumberValue { get; init; }
    public int StyleIndex { get; init; }
}

internal sealed record MergedRange(int FirstRow, int LastRow, int FirstCol, int LastCol);

internal sealed class StyleTable
{
    public List<CellStyleModel> CellXfs { get; } = new();
    public Dictionary<int, string> CustomNumFmts { get; } = new();
    /// <summary>差异样式（dxfs），供条件格式覆盖填充/字体颜色。</summary>
    public List<DxfStyle> Dxfs { get; } = new();
}

/// <summary>条件格式差异样式：仅取填充色（dxf fill 用 bgColor）与字体颜色。</summary>
internal sealed record DxfStyle(PdfColor? Fill, PdfColor? FontColor);

internal sealed class CellStyleModel
{
    public int NumFmtId { get; init; }
    public string? NumFmtCode { get; init; }
    public FontStyle Font { get; init; } = new();
    public PdfColor? Fill { get; init; }
    public CellBorders Borders { get; init; } = CellBorders.Empty;
    public CellAlignment Alignment { get; init; } = new();
}

internal sealed record FontStyle(
    string? Family = null,
    double Size = 11,
    bool Bold = false,
    bool Italic = false,
    bool Underline = false,
    bool Strike = false,
    PdfColor? Color = null);

internal sealed record CellBorder(double Width, PdfColor Color);

internal sealed record CellBorders(CellBorder? Left, CellBorder? Right, CellBorder? Top, CellBorder? Bottom)
{
    public static CellBorders Empty { get; } = new(null, null, null, null);
}

internal sealed record CellAlignment(
    string? Horizontal = null,
    string? Vertical = null,
    bool WrapText = false,
    bool ShrinkToFit = false,
    int Indent = 0,
    int TextRotation = 0);

internal sealed record PageBreak(int Id, int Max, bool Manual);

internal enum DrawingAnchorKind
{
    /// <summary>起止单元格 + 偏移（xdr:twoCellAnchor）。</summary>
    TwoCell,
    /// <summary>起始单元格 + 偏移 + 固定尺寸（xdr:oneCellAnchor）。</summary>
    OneCell,
    /// <summary>相对工作表原点的绝对坐标 + 固定尺寸（xdr:absoluteAnchor）。</summary>
    Absolute,
}

/// <summary>
/// 工作表绘图对象（3.3 仅图片）。From/To 列行为 OOXML 的 0 起坐标，偏移与尺寸为 PDF point。
/// </summary>
internal sealed record DrawingAnchorModel(
    DrawingAnchorKind Kind,
    int FromCol, int FromRow, double FromColOffsetPt, double FromRowOffsetPt,
    int ToCol, int ToRow, double ToColOffsetPt, double ToRowOffsetPt,
    double PosXPt, double PosYPt, double WidthPt, double HeightPt,
    PdfImageSource Image, ImageCrop? Crop, string Name);

internal enum ConditionalFormatKind
{
    CellIs,
    ColorScale,
}

internal sealed record ColorScaleStop(string Type, double Value, PdfColor Color);

/// <summary>
/// 条件格式规则：Ranges 复用 MergedRange 表达矩形区域（行列 1 起闭区间）。
/// cellIs 的 Fill/FontColor 来自 dxf；colorScale 按 ColorScaleStops 逐格插值填充。
/// </summary>
internal sealed record ConditionalFormatRule(
    ConditionalFormatKind Kind,
    IReadOnlyList<MergedRange> Ranges,
    string? Operator,
    IReadOnlyList<string> Formulas,
    PdfColor? Fill,
    PdfColor? FontColor,
    IReadOnlyList<ColorScaleStop> ColorScaleStops);

/// <summary>页眉页脚（按 1 起页码选择奇偶/首页变体）。</summary>
internal sealed record HeaderFooterModel(
    string? OddHeader = null,
    string? OddFooter = null,
    string? EvenHeader = null,
    string? EvenFooter = null,
    string? FirstHeader = null,
    string? FirstFooter = null,
    bool DifferentOddEven = false,
    bool DifferentFirst = false)
{
    public string? HeaderFor(int pageNumber)
        => DifferentFirst && pageNumber == 1 ? FirstHeader
         : DifferentOddEven && pageNumber % 2 == 0 ? EvenHeader ?? OddHeader
         : OddHeader;

    public string? FooterFor(int pageNumber)
        => DifferentFirst && pageNumber == 1 ? FirstFooter
         : DifferentOddEven && pageNumber % 2 == 0 ? EvenFooter ?? OddFooter
         : OddFooter;
}

internal sealed class PageSetupModel
{
    public double PaperWidth { get; set; } = 595.28;
    public double PaperHeight { get; set; } = 841.89;
    public bool Landscape { get; set; }
    public double LeftMargin { get; set; } = 0.7 * 72;
    public double RightMargin { get; set; } = 0.7 * 72;
    public double TopMargin { get; set; } = 0.75 * 72;
    public double BottomMargin { get; set; } = 0.75 * 72;
    public double HeaderMargin { get; set; } = 0.3 * 72;
    public double FooterMargin { get; set; } = 0.3 * 72;
    /// <summary>缩放比例（1.0 = 100%）。</summary>
    public double Scale { get; set; } = 1.0;
    public bool FitToPage { get; set; }
    public int FitToWidth { get; set; } = 1;
    public int FitToHeight { get; set; } = 1;
    public bool PageOrderDownThenOver { get; set; } = true;
    public bool GridLines { get; set; }
    public bool Headings { get; set; }
    public bool HorizontalCentered { get; set; }
    public bool VerticalCentered { get; set; }
    public HeaderFooterModel HeaderFooter { get; set; } = new();
    public List<PageBreak> RowBreaks { get; } = new();
    public List<PageBreak> ColBreaks { get; } = new();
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

using System.Text;
using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 1.11 表格行跨页拆分测试。
/// 几何基于 RawDocx 默认 A4 纵向节：页边距 72pt，内容区 451.3 × 697.9pt（内容底 top 坐标 769.9）。
/// 单元内段落统一使用 w:line=240 exact（固定 12pt 行高），便于精确计算切分位置。
/// </summary>
[Collection("Pdfium")]
public sealed class TableRowSplitTests
{
    private readonly PdfiumFixture _pdfium;
    public TableRowSplitTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const double PageHeight = 841.9;
    private const double ContentLeft = 72;
    private const double ContentTop = 72;
    private const double ContentBottom = PageHeight - 72; // 769.9（top 坐标）
    private const double LineHeight = 12;
    private const double CellLeftMargin = 5.4;

    private const string TableBorders =
        "<w:tblBorders>" +
        "<w:top w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/>" +
        "<w:left w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/>" +
        "<w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/>" +
        "<w:right w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/>" +
        "<w:insideH w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"000000\"/>" +
        "<w:insideV w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"000000\"/>" +
        "</w:tblBorders>";

    private static string ExactRun(string text)
        => "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\" w:ascii=\"SimHei\" w:hAnsi=\"SimHei\"/>"
           + "<w:sz w:val=\"20\"/></w:rPr><w:t>" + text + "</w:t></w:r>";

    private static string Para(string text)
        => "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>"
           + ExactRun(text) + "</w:p>";

    private static string CellPara(string text)
        => Para(text);

    private static string Row(string cellsXml, string? trPrXml = null, string? tcPrXml = null)
        => "<w:tr>" + (trPrXml is null ? "" : "<w:trPr>" + trPrXml + "</w:trPr>") + cellsXml + "</w:tr>";

    private static string Cell(string blocksXml, string? tcPrXml = null)
        => "<w:tc>" + (tcPrXml is null ? "" : "<w:tcPr>" + tcPrXml + "</w:tcPr>") + blocksXml + "</w:tc>";

    private static string Table(string rowsXml, params int[] gridTwips)
    {
        var grid = new StringBuilder();
        int total = 0;
        foreach (int w in gridTwips)
        {
            grid.Append($"<w:gridCol w:w=\"{w}\"/>");
            total += w;
        }
        return "<w:tbl><w:tblPr><w:tblW w:w=\"" + total + "\" w:type=\"dxa\"/>" + TableBorders + "</w:tblPr>"
               + "<w:tblGrid>" + grid + "</w:tblGrid>" + rowsXml + "</w:tbl>";
    }

    private static string Filler(int count)
    {
        var sb = new StringBuilder();
        for (int i = 1; i <= count; i++) sb.Append(Para($"填充{i}"));
        return sb.ToString();
    }

    private static (IReadOnlyList<PdfPage> Pages, IReadOnlyList<string> Warnings) Layout(string body, string? sectionProps = null)
    {
        using var docx = RawDocx.Build(body, sectionPropsXml: sectionProps);
        var options = new ConversionOptions();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        using var fonts = new FontResolver(options);
        var engine = new Transtopdf.Docx.LayoutEngine(model, options, fonts);
        return (engine.Layout(), engine.Warnings);
    }

    private static List<DrawTextCommand> Texts(PdfPage page)
        => page.Commands.OfType<DrawTextCommand>().ToList();

    private static List<string> TextStrings(PdfPage page)
        => Texts(page).Select(t => t.Text).ToList();

    private static List<DrawLineCommand> HorizontalLines(PdfPage page)
        => page.Commands.OfType<DrawLineCommand>().Where(l => Math.Abs(l.Y2 - l.Y1) < 0.01).ToList();

    private static List<DrawLineCommand> VerticalLines(PdfPage page)
        => page.Commands.OfType<DrawLineCommand>().Where(l => Math.Abs(l.X2 - l.X1) < 0.01).ToList();

    [Fact]
    public void Convert_TallRowWithoutCantSplit_SplitsAcrossPagesAndKeepsAllText()
    {
        // 填充 48 行 × 12pt = 576pt，表格起点 top=648（无额外上间距），剩余 121.9pt → 可放 10 行（120pt）
        var sb = new StringBuilder(Filler(48));
        var cells = new StringBuilder();
        for (int i = 1; i <= 20; i++) cells.Append(CellPara($"行{i}"));
        sb.Append(Table(Row(Cell(cells.ToString())), 4000));

        var (pages, warnings) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);
        Assert.DoesNotContain(warnings, w => w.Contains("截断"));

        var page1 = TextStrings(pages[0]);
        var page2 = TextStrings(pages[1]);
        Assert.Contains("行1", page1);
        Assert.Contains("行10", page1);
        Assert.DoesNotContain("行11", page1);
        Assert.DoesNotContain("行1", page2);
        Assert.Contains("行11", page2);
        Assert.Contains("行20", page2);
        Assert.Equal(48 + 10, page1.Count);
        Assert.Equal(10, page2.Count);

        // 第二页首行回到页顶（续段不画上边框也不计入边框内缩：坐标差 = 648 + 0.5 - 72 = 576.5pt）
        double firstPage1 = Texts(pages[0]).Single(t => t.Text == "行1").BaselineY;
        double firstPage2 = Texts(pages[1]).Single(t => t.Text == "行11").BaselineY;
        Assert.Equal(firstPage1 + 576.5, firstPage2, 1);
        double lastPage1 = Texts(pages[0]).Single(t => t.Text == "行10").BaselineY;
        Assert.Equal(firstPage1 - 9 * LineHeight, lastPage1, 1);

        // 端到端：PDFium 抽取全文含首尾行
        using var docx = RawDocx.Build(sb.ToString());
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("行1", extracted);
        Assert.Contains("行20", extracted);
    }

    [Fact]
    public void Convert_TallRowWithCantSplit_MovesWholeRowToNextPage()
    {
        var sb = new StringBuilder(Filler(48));
        var cells = new StringBuilder();
        for (int i = 1; i <= 20; i++) cells.Append(CellPara($"行{i}"));
        sb.Append(Table(Row(Cell(cells.ToString()), trPrXml: "<w:cantSplit/>"), 4000));

        var (pages, warnings) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);
        var page1 = TextStrings(pages[0]);
        Assert.All(page1, t => Assert.DoesNotContain("行", t));
        var page2 = TextStrings(pages[1]);
        Assert.Equal(20, page2.Count);
        for (int i = 1; i <= 20; i++) Assert.Contains($"行{i}", page2);
        Assert.DoesNotContain(warnings, w => w.Contains("截断"));
    }

    [Fact]
    public void Convert_TallRowWithExactHeight_NotSplit()
    {
        var sb = new StringBuilder(Filler(48));
        var cells = new StringBuilder();
        for (int i = 1; i <= 20; i++) cells.Append(CellPara($"行{i}"));
        sb.Append(Table(Row(Cell(cells.ToString()),
            trPrXml: "<w:trHeight w:val=\"4800\" w:hRule=\"exact\"/>"), 4000));

        var (pages, _) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);
        Assert.All(TextStrings(pages[0]), t => Assert.DoesNotContain("行", t));
        var page2 = TextStrings(pages[1]);
        Assert.Equal(20, page2.Count);
        for (int i = 1; i <= 20; i++) Assert.Contains($"行{i}", page2);
    }

    [Fact]
    public void Convert_SplitRow_DrawsBordersAndShadingAcrossFragments()
    {
        var sb = new StringBuilder(Filler(48));
        var cells = new StringBuilder();
        for (int i = 1; i <= 20; i++) cells.Append(CellPara($"行{i}"));
        string shadedCell = Cell(cells.ToString(),
            tcPrXml: "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFF2CC\"/>");
        sb.Append(Table(Row(shadedCell), 4000));

        var (pages, _) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);

        // 片段高度：第 1 页 10 行 = 120pt（648..768），第 2 页 10 行 = 120pt + 末片行边框 0.5pt（72..192.5）
        // 第 1 页只画上边框（y = 841.9 - 648 = 193.9），不画分页处的下边框
        var h1 = HorizontalLines(pages[0]);
        var h2 = HorizontalLines(pages[1]);
        var topLine = Assert.Single(h1);
        Assert.Equal(PageHeight - 648, topLine.Y1, 1);
        // 第 2 页只画下边框（y = 841.9 - 192.5 = 649.4），续段不重复上边框
        var bottomLine = Assert.Single(h2);
        Assert.Equal(PageHeight - 192.5, bottomLine.Y1, 1);

        // 左右竖边框每段连续绘制，长度等于片段高度
        var v1 = VerticalLines(pages[0]);
        var v2 = VerticalLines(pages[1]);
        Assert.Equal(2, v1.Count);
        Assert.Equal(2, v2.Count);
        Assert.All(v1, l => Assert.Equal(120, Math.Abs(l.Y2 - l.Y1), 1));
        Assert.All(v2, l => Assert.Equal(120.5, Math.Abs(l.Y2 - l.Y1), 1));

        // 底纹在每段覆盖整段矩形
        var r1 = Assert.Single(pages[0].Commands.OfType<DrawRectangleCommand>());
        var r2 = Assert.Single(pages[1].Commands.OfType<DrawRectangleCommand>());
        Assert.Equal(120, r1.Height, 1);
        Assert.Equal(PageHeight - 768, r1.Y, 1);
        Assert.Equal(120.5, r2.Height, 1);
        Assert.Equal(PageHeight - 192.5, r2.Y, 1);
    }

    [Fact]
    public void Convert_SplitRowWithHeaderRow_RepeatsHeaderOnContinuationPage()
    {
        var sb = new StringBuilder(Filler(48));
        var dataCells = new StringBuilder();
        for (int i = 1; i <= 20; i++) dataCells.Append(CellPara($"行{i}"));
        string header = Row(Cell(CellPara("表头")), trPrXml: "<w:tblHeader/>");
        string data = Row(Cell(dataCells.ToString()));
        sb.Append(Table(header + data, 4000));

        var (pages, _) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);

        // 表头 12.5pt（含 0.5pt 行边框，648..660.5），数据行剩 109.4pt → 9 行（108pt），余下 11 行到第 2 页
        var page1Texts = Texts(pages[0]);
        var page1 = page1Texts.Select(t => t.Text).ToList();
        Assert.Equal(1, page1.Count(t => t == "表头"));
        Assert.Contains("行1", page1);
        Assert.Contains("行9", page1);
        Assert.DoesNotContain("行10", page1);

        var page2Texts = Texts(pages[1]);
        var page2 = page2Texts.Select(t => t.Text).ToList();
        Assert.Equal(1, page2.Count(t => t == "表头"));
        Assert.DoesNotContain("行1", page2);
        Assert.Contains("行10", page2);
        Assert.Contains("行20", page2);
        // 续页表头位于数据行之上 12pt（表头行高 12 + 边框 0.5，续段数据无上边框内缩 0.5）
        double headerY = page2Texts.Single(t => t.Text == "表头").BaselineY;
        double firstDataY = page2Texts.Single(t => t.Text == "行10").BaselineY;
        Assert.Equal(12, headerY - firstDataY, 1);
    }

    [Fact]
    public void Convert_SplitRowWithMultipleCells_KeepsIndependentCursors()
    {
        // 双列：左列 2 行短内容、右列 20 行；第 1 页右列排 10 行、左列 2 行全部排完，第 2 页仅右列续排
        var sb = new StringBuilder(Filler(48));
        string left = Cell(CellPara("行A1") + CellPara("行A2"), tcPrXml: "<w:gridSpan w:val=\"1\"/>");
        var rightBlocks = new StringBuilder();
        for (int i = 1; i <= 20; i++) rightBlocks.Append(CellPara($"行B{i}"));
        string row = Row(left + Cell(rightBlocks.ToString()));
        sb.Append(Table(row, 2000, 4000));

        var (pages, _) = Layout(sb.ToString());
        Assert.Equal(2, pages.Count);

        var page1 = Texts(pages[0]);
        var page1Texts = page1.Select(t => t.Text).ToList();
        Assert.Contains("行A1", page1Texts);
        Assert.Contains("行A2", page1Texts);
        Assert.Contains("行B1", page1Texts);
        Assert.Contains("行B10", page1Texts);
        Assert.DoesNotContain("行B11", page1Texts);

        var page2 = Texts(pages[1]);
        var page2Texts = page2.Select(t => t.Text).ToList();
        Assert.DoesNotContain("行A1", page2Texts);
        Assert.DoesNotContain("行A2", page2Texts);
        Assert.Contains("行B11", page2Texts);
        Assert.Contains("行B20", page2Texts);

        // 右列在两页的 X 坐标一致（列宽 = 451.3 × 2/3，内容左 + 单元格左边距）
        double expectedRightX = ContentLeft + 451.3 * 2 / 3 - 451.3 * 2 / 3 + 150.4333 + CellLeftMargin;
        double x1 = page1.Single(t => t.Text == "行B1").X;
        double x2 = page2.Single(t => t.Text == "行B11").X;
        Assert.Equal(x1, x2, 1);
        Assert.Equal(expectedRightX, x1, 1);
        Assert.Equal(ContentLeft + CellLeftMargin, page1.Single(t => t.Text == "行A1").X, 1);
    }

    [Fact]
    public void Convert_SplitRowInTwoColumns_ContinuesInNextColumn()
    {
        // 双栏节（栏距 36pt）：栏宽 = (451.3 - 36) / 2 = 207.65pt
        // 填充 40 行 × 12pt = 480pt → 表格起点 552，栏 0 剩余 217.9pt 可放 18 行，余 2 行切到同页栏 1
        const double columnWidth = (451.3 - 36) / 2;
        const double secondColumnLeft = ContentLeft + columnWidth + 36;
        var sb = new StringBuilder(Filler(40));
        var cells = new StringBuilder();
        for (int i = 1; i <= 20; i++) cells.Append(CellPara($"行{i}"));
        sb.Append(Table(Row(Cell(cells.ToString())), 4000));

        var (pages, _) = Layout(sb.ToString(), "<w:cols w:num=\"2\" w:space=\"720\"/>");
        var page = Assert.Single(pages);
        var texts = Texts(page);

        var col0 = texts.Where(t => t.Text.StartsWith("行", StringComparison.Ordinal)).ToList();
        Assert.Equal(20, col0.Count);
        for (int i = 1; i <= 18; i++)
        {
            var item = texts.Single(t => t.Text == $"行{i}");
            Assert.Equal(ContentLeft + CellLeftMargin, item.X, 1);
        }
        for (int i = 19; i <= 20; i++)
        {
            var item = texts.Single(t => t.Text == $"行{i}");
            Assert.Equal(secondColumnLeft + CellLeftMargin, item.X, 1);
        }
        // 栏 1 首行从栏顶开始（续段无上边框内缩，与正文首行基线一致）
        double col1First = texts.Single(t => t.Text == "行19").BaselineY;
        double fillerFirst = texts.Single(t => t.Text == "填充1").BaselineY;
        Assert.Equal(fillerFirst, col1First, 1);
    }

    [Fact]
    public void Convert_SplitRow_WithNestedTable_KeepsNestedTableWhole()
    {
        // 单元格内：5 段行 → 嵌套表格（2 行）→ 10 段行；嵌套表格不可拆，不能跨片段切开
        var sb = new StringBuilder(Filler(48));
        var cell = new StringBuilder();
        for (int i = 1; i <= 5; i++) cell.Append(CellPara($"前{i}"));
        cell.Append(Table(Row(Cell(CellPara("嵌1")) + Cell(CellPara("嵌2"))), 1000, 1000));
        for (int i = 1; i <= 10; i++) cell.Append(CellPara($"后{i}"));
        sb.Append(Table(Row(Cell(cell.ToString())), 4000));

        var (pages, warnings) = Layout(sb.ToString());
        Assert.DoesNotContain(warnings, w => w.Contains("截断"));
        var page1 = TextStrings(pages[0]);
        var page2 = TextStrings(pages[1]);
        // 第 1 页剩余 119.9pt：前 5 行 60pt + 嵌套表格 24pt = 84pt（余 35.9pt，放不下后续 12pt 行？可以放 2 行）
        // 嵌套表格两格在同一页同一水平线上，且嵌1/嵌2 与所在片段同页
        Assert.Contains("嵌1", page1);
        Assert.Contains("嵌2", page1);
        var nested1 = Texts(pages[0]).Single(t => t.Text == "嵌1");
        var nested2 = Texts(pages[0]).Single(t => t.Text == "嵌2");
        Assert.Equal(nested1.BaselineY, nested2.BaselineY, 1);
        Assert.True(nested2.X > nested1.X + 50);
        // 所有后段文本完整（不丢行）
        foreach (int i in new[] { 1, 10 })
            Assert.True(page1.Contains($"后{i}") || page2.Contains($"后{i}"));
        Assert.Contains("后10", page2);
    }
}

using System.Text;
using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 多栏排版（w:cols、w:br type="column"）与分页/分栏符切换的布局测试。
/// 几何基于 RawDocx 默认 A4 纵向节：页边距 72pt，内容区宽 451.3pt、高 697.9pt。
/// </summary>
[Collection("Pdfium")]
public sealed class ColumnLayoutTests
{
    private readonly PdfiumFixture _pdfium;
    public ColumnLayoutTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const double ContentLeft = 72;
    private const double ContentWidth = 451.3;
    private const double ContentBottomTopCoord = 841.9 - 72;
    /// <summary>每段固定 12pt 行高（w:line=240 exact），内容区高 697.9pt 时每栏可排 58 行。</summary>
    private const double LineHeight = 12;
    private const int LinesPerColumn = 58;
    /// <summary>两栏、栏间距 36pt（720 twips）时第二栏左边界。</summary>
    private const double TwoColumnSecondLeft = ContentLeft + (ContentWidth - 36) / 2 + 36;

    private static string Para(string text)
        => "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>" +
           "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr>" +
           $"<w:t>{text}</w:t></w:r></w:p>";

    private static readonly string BreakParagraph = "<w:p><w:r><w:br w:type=\"column\"/></w:r></w:p>";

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

    [Fact]
    public void Convert_TwoColumns_FlowsDownFirstColumnThenSecond()
    {
        var sb = new StringBuilder();
        for (int i = 1; i <= 80; i++) sb.Append(Para($"行{i}"));

        var (pages, _) = Layout(sb.ToString(), "<w:cols w:num=\"2\" w:space=\"720\"/>");
        var page = Assert.Single(pages);
        var texts = Texts(page);

        var column0 = texts.Where(t => t.X < TwoColumnSecondLeft - 10).ToList();
        var column1 = texts.Where(t => t.X >= TwoColumnSecondLeft - 10).ToList();
        Assert.Equal(LinesPerColumn, column0.Count);
        Assert.Equal(80 - LinesPerColumn, column1.Count);
        Assert.All(column0, t => Assert.Equal(ContentLeft, t.X, 1));
        Assert.All(column1, t => Assert.Equal(TwoColumnSecondLeft, t.X, 1));

        // 栏内自上而下（PDF 坐标系 Y 递减），第二栏从栏顶重新开始
        var firstOfColumn0 = texts.Single(t => t.Text == "行1");
        var lastOfColumn0 = texts.Single(t => t.Text == $"行{LinesPerColumn}");
        var firstOfColumn1 = texts.Single(t => t.Text == $"行{LinesPerColumn + 1}");
        Assert.True(firstOfColumn0.BaselineY > lastOfColumn0.BaselineY);
        Assert.True(firstOfColumn1.BaselineY > lastOfColumn0.BaselineY, "第二栏应从栏顶开始，高于第一栏最后一行。");
        Assert.Equal(firstOfColumn0.BaselineY, firstOfColumn1.BaselineY, 1);

        // 端到端：PDFium 可打开且全文可抽取
        using var docx = RawDocx.Build(sb.ToString(), sectionPropsXml: "<w:cols w:num=\"2\" w:space=\"720\"/>");
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("行1", extracted);
        Assert.Contains("行80", extracted);
    }

    [Fact]
    public void Convert_TwoColumns_BothColumnsFull_StartsNextPageInFirstColumn()
    {
        var sb = new StringBuilder();
        for (int i = 1; i <= 160; i++) sb.Append(Para($"段{i}"));

        var (pages, _) = Layout(sb.ToString(), "<w:cols w:num=\"2\" w:space=\"720\"/>");
        Assert.Equal(2, pages.Count);

        var page1 = Texts(pages[0]);
        var page2 = Texts(pages[1]);
        Assert.Equal(LinesPerColumn * 2, page1.Count);
        Assert.Equal(160 - LinesPerColumn * 2, page2.Count);
        Assert.All(page2, t => Assert.Equal(ContentLeft, t.X, 1));

        // 新页首行回到页顶：基线 = 页高 - (上边距 + 行内最大字号 × 0.82)；
        // 行内最大字号取段落默认字号 10.5pt（比 run 显式的 10pt 略大）
        var firstOnPage2 = page2.Single(t => t.Text == $"段{LinesPerColumn * 2 + 1}");
        Assert.Equal(841.9 - (72 + 10.5 * 0.82), firstOnPage2.BaselineY, 1);
    }

    [Fact]
    public void Convert_ThreeColumnsWithSeparator_DrawsVerticalRulesAndHonorsColumnBreak()
    {
        string body = Para("一栏文字") + BreakParagraph + Para("二栏文字") + BreakParagraph + Para("三栏文字");
        var (pages, _) = Layout(body, "<w:cols w:num=\"3\" w:space=\"720\" w:sep=\"1\"/>");
        var page = Assert.Single(pages);
        var texts = Texts(page);
        double columnWidth = (ContentWidth - 36 * 2) / 3;

        Assert.Equal(ContentLeft, texts.Single(t => t.Text == "一栏文字").X, 1);
        Assert.Equal(ContentLeft + columnWidth + 36, texts.Single(t => t.Text == "二栏文字").X, 1);
        Assert.Equal(ContentLeft + 2 * (columnWidth + 36), texts.Single(t => t.Text == "三栏文字").X, 1);

        // w:sep：两条竖向分隔线位于栏间距中线，贯通正文区高度
        var verticals = page.Commands.OfType<DrawLineCommand>()
            .Where(l => Math.Abs(l.X2 - l.X1) < 0.01).ToList();
        Assert.Equal(2, verticals.Count);
        Assert.Equal(ContentLeft + columnWidth + 18, verticals[0].X1, 1);
        Assert.Equal(ContentLeft + 2 * (columnWidth + 36) - 18, verticals[1].X1, 1);
        Assert.All(verticals, l =>
        {
            Assert.Equal(ContentBottomTopCoord, l.Y1, 1);
            Assert.Equal(72, l.Y2, 1);
        });

        // 未声明 sep 时不画竖向分隔线
        var (noSepPages, _) = Layout(body, "<w:cols w:num=\"3\" w:space=\"720\"/>");
        Assert.DoesNotContain(noSepPages[0].Commands.OfType<DrawLineCommand>(),
            l => Math.Abs(l.X2 - l.X1) < 0.01);
    }

    [Fact]
    public void Convert_ColumnBreakInsideParagraph_MovesFollowingTextToNextColumn()
    {
        const string body =
            "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr>" +
            "<w:t>栏末文字</w:t><w:br w:type=\"column\"/><w:t>新栏文字</w:t></w:r></w:p>";

        var (pages, _) = Layout(body, "<w:cols w:num=\"2\" w:space=\"720\"/>");
        var texts = Texts(Assert.Single(pages));
        var before = Assert.Single(texts, t => t.Text == "栏末文字");
        var after = Assert.Single(texts, t => t.Text == "新栏文字");
        Assert.Equal(ContentLeft, before.X, 1);
        Assert.Equal(TwoColumnSecondLeft, after.X, 1);
        Assert.Equal(before.BaselineY, after.BaselineY, 1);
    }

    [Fact]
    public void Convert_ColumnBreak_AtLastColumn_StartsNextPageInFirstColumn()
    {
        string body = Para("一页首栏") + BreakParagraph + Para("一页次栏") + BreakParagraph + Para("次页首栏");
        var (pages, _) = Layout(body, "<w:cols w:num=\"2\" w:space=\"720\"/>");
        Assert.Equal(2, pages.Count);

        var page1 = Texts(pages[0]);
        Assert.Equal(TwoColumnSecondLeft, page1.Single(t => t.Text == "一页次栏").X, 1);
        var page2 = Texts(pages[1]);
        var first = Assert.Single(page2);
        Assert.Equal("次页首栏", first.Text);
        Assert.Equal(ContentLeft, first.X, 1);
    }

    [Fact]
    public void Convert_PageBreakParagraphAndInlineBreak_StartNewPage()
    {
        // 独占一段的分页符此前不生效（只处理「后面还有行」的情形），此处回归
        string standalone = Para("第一页文字") +
            "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Para("第二页文字");
        var (pages, _) = Layout(standalone);
        Assert.Equal(2, pages.Count);
        Assert.Contains(Texts(pages[0]), t => t.Text == "第一页文字");
        Assert.DoesNotContain(Texts(pages[0]), t => t.Text == "第二页文字");
        Assert.Contains(Texts(pages[1]), t => t.Text == "第二页文字");

        // 段落内分页符之后仍有同行文字：后半段落在新页
        const string inline =
            "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr>" +
            "<w:t>页尾文字</w:t><w:br w:type=\"page\"/><w:t>次页文字</w:t></w:r></w:p>";
        var (inlinePages, _) = Layout(inline);
        Assert.Equal(2, inlinePages.Count);
        Assert.Contains(Texts(inlinePages[0]), t => t.Text == "页尾文字");
        var next = Assert.Single(Texts(inlinePages[1]), t => t.Text == "次页文字");
        Assert.Equal(ContentLeft, next.X, 1);
        Assert.True(next.BaselineY > 700, "分页后的文字应位于新页顶部。");
    }

    [Fact]
    public void Convert_SectionBreak_ColumnsApplyOnlyToTheirOwnSection()
    {
        var sb = new StringBuilder();
        sb.Append("<w:p><w:pPr><w:sectPr><w:cols w:num=\"1\"/></w:sectPr></w:pPr>" +
                  "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr>" +
                  "<w:t>单栏节文字</w:t></w:r></w:p>");
        for (int i = 1; i <= 70; i++) sb.Append(Para($"双栏{i}"));

        var (pages, _) = Layout(sb.ToString(), "<w:cols w:num=\"2\" w:space=\"720\"/>");
        Assert.Equal(2, pages.Count);

        var firstPageTexts = Texts(pages[0]);
        Assert.Equal("单栏节文字", Assert.Single(firstPageTexts).Text);

        var secondPageTexts = Texts(pages[1]);
        Assert.Equal(ContentLeft, secondPageTexts.Single(t => t.Text == "双栏1").X, 1);
        Assert.Equal(ContentLeft, secondPageTexts.Single(t => t.Text == $"双栏{LinesPerColumn}").X, 1);
        Assert.Equal(TwoColumnSecondLeft, secondPageTexts.Single(t => t.Text == $"双栏{LinesPerColumn + 1}").X, 1);
        Assert.Equal(TwoColumnSecondLeft, secondPageTexts.Single(t => t.Text == "双栏70").X, 1);
    }

    [Fact]
    public void Layout_UnequalColumnWidths_FallsBackToEqualColumnsWithWarning()
    {
        string body = Para("A栏") + BreakParagraph + Para("B栏");
        var (pages, warnings) = Layout(body,
            "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"4000\"/><w:col w:w=\"5000\"/></w:cols>");

        Assert.Contains(warnings, w => w.Contains("不等宽分栏"));
        var texts = Texts(Assert.Single(pages));
        Assert.Equal(ContentLeft, texts.Single(t => t.Text == "A栏").X, 1);
        Assert.Equal(TwoColumnSecondLeft, texts.Single(t => t.Text == "B栏").X, 1);
    }

    [Fact]
    public void Layout_TooManyColumns_ClampsToMinimumColumnWidthAndWarns()
    {
        var (pages, warnings) = Layout(Para("测试"), "<w:cols w:num=\"20\" w:space=\"720\" w:sep=\"1\"/>");

        // 栏宽不得小于 36pt：floor((451.3 + 36) / (36 + 36)) = 6 栏
        Assert.Contains(warnings, w => w.Contains("减少为 6 栏"));
        var verticals = pages[0].Commands.OfType<DrawLineCommand>()
            .Where(l => Math.Abs(l.X2 - l.X1) < 0.01).ToList();
        Assert.Equal(5, verticals.Count);
        double columnWidth = (ContentWidth - 36 * 5) / 6;
        for (int i = 0; i < 5; i++)
            Assert.Equal(ContentLeft + (i + 1) * columnWidth + i * 36 + 18, verticals[i].X1, 1);
    }
}

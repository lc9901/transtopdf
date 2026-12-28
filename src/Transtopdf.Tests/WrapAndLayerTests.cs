using System.Globalization;
using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 文字环绕（wp:wrapSquare / wp:wrapTopAndBottom / wp:wrapTight 近似 / VML mso-wrap-style）
/// 与浮动对象层序（behindDoc、relativeHeight）的布局测试。
/// 几何基于 RawDocx 默认 A4 纵向节：页边距 72pt，内容区 72..523.3（宽 451.3pt）、下边界 769.9pt；
/// 正文 10pt 等宽中文字符，行距固定 12pt（w:line=240 exact），每行可容纳 45 个字符。
/// </summary>
[Collection("Pdfium")]
public sealed class WrapAndLayerTests
{
    private readonly PdfiumFixture _pdfium;
    public WrapAndLayerTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const double PageHeight = 841.9;
    private const double ContentLeft = 72;
    private const double ContentWidth = 451.3;
    private const double ContentRight = ContentLeft + ContentWidth;
    private const double LineHeight = 12;
    /// <summary>行内基线距行顶的偏移（行内最大字号取段落默认 10.5pt：10.5 × 0.82）。</summary>
    private const double BaselineOffset = 10.5 * 0.82;

    private static string Repeat(char c, int count) => new string(c, count);

    private static string Para(string text)
        => "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
           "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr>" +
           $"<w:t>{text}</w:t></w:r></w:p>";

    private static string Emu(double pt) => (pt * 12700.0).ToString("F0", CultureInfo.InvariantCulture);

    /// <summary>构造 page 相对定位的浮动文本框（带填充色便于按颜色识别绘制指令）。</summary>
    private static string AnchorTextBox(double x, double y, double w, double h, string wrapXml,
        bool behindDoc = false, int relativeHeight = 1, string fill = "FFF2CC", string innerText = "框")
    {
        return
            "<w:r><w:drawing>" +
            $"<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{relativeHeight}\" " +
            $"behindDoc=\"{(behindDoc ? 1 : 0)}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/>" +
            $"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emu(x)}</wp:posOffset></wp:positionH>" +
            $"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emu(y)}</wp:posOffset></wp:positionV>" +
            $"<wp:extent cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/>" +
            wrapXml +
            "<wp:docPr id=\"1\" name=\"WrapBox\"/>" +
            "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
            "<wps:wsp><wps:cNvSpPr txBox=\"1\"/>" +
            $"<wps:spPr><a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill>" +
            "<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"4472C4\"/></a:solidFill></a:ln></wps:spPr>" +
            $"<wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"16\"/></w:rPr>" +
            $"<w:t>{innerText}</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
            "<wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/></wps:wsp>" +
            "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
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

    /// <summary>按字符过滤正文文本指令（文本框内文字字号不同但文本不同，用填充字符区分段落）。</summary>
    private static List<DrawTextCommand> LinesOf(PdfPage page, char c)
        => page.Commands.OfType<DrawTextCommand>().Where(t => t.Text.Length > 0 && t.Text.All(ch => ch == c)).ToList();

    [Fact]
    public void Convert_SquareWrapOnRight_ShrinksLinesBesideObjectAndRestoresBelow()
    {
        // 避让区 [380,480] × [72,132]：右侧环绕，文字行右边界收窄到 380pt（可用宽 308pt → 每行 30 字）
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(380, 72, 100, 60, "<wp:wrapSquare wrapText=\"bothSides\"/>") +
            "</w:p>" +
            Para(Repeat('二', 40)) +   // 行顶 84：两行 30 + 10
            Para(Repeat('三', 60)) +   // 行顶 108：两行 30 + 30（第二行 120..132 仍与避让区相交）
            Para(Repeat('四', 60));    // 行顶 132（避让区下边界）：恢复整栏宽，每行 45 字

        var (pages, _) = Layout(body);
        var page = Assert.Single(pages);

        var second = LinesOf(page, '二');
        Assert.Equal(new[] { 30, 10 }, second.Select(t => t.Text.Length).ToArray());
        Assert.All(second, t => Assert.Equal(ContentLeft, t.X, 1));

        var third = LinesOf(page, '三');
        Assert.Equal(new[] { 30, 30 }, third.Select(t => t.Text.Length).ToArray());
        Assert.All(third, t => Assert.Equal(ContentLeft, t.X, 1));

        var fourth = LinesOf(page, '四');
        Assert.Equal(new[] { 45, 15 }, fourth.Select(t => t.Text.Length).ToArray());
        Assert.All(fourth, t => Assert.Equal(ContentLeft, t.X, 1));
        // 恢复整栏宽的首行顶位于 132pt：基线 = 页高 - (132 + 10 × 0.82)
        Assert.Equal(PageHeight - (132 + BaselineOffset), fourth[0].BaselineY, 1);
        // 环绕期间每行右边界不超过避让区左沿（30 字 × 10pt = 300pt < 308pt）
        Assert.All(second.Concat(third), t => Assert.True(t.X + t.Text.Length * 10 <= 380 + 0.01));
    }

    [Fact]
    public void Convert_SquareWrapOnLeft_ShiftsLinesRightAndRestoresFullWidthBelow()
    {
        // 避让区 [72,172] × [72,132]：左侧环绕，文字行起点右移到 172pt（可用宽 351.3pt → 每行 35 字）
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(72, 72, 100, 60, "<wp:wrapSquare wrapText=\"bothSides\"/>") +
            "</w:p>" +
            Para(Repeat('甲', 40)) +   // 行顶 84：35 + 5
            Para(Repeat('乙', 42)) +   // 行顶 108：35 + 7（第二行 120..132 仍在避让区）
            Para(Repeat('丙', 45));    // 行顶 132：恢复整栏宽，单行 45 字

        var (pages, _) = Layout(body);
        var page = Assert.Single(pages);

        var first = LinesOf(page, '甲');
        Assert.Equal(new[] { 35, 5 }, first.Select(t => t.Text.Length).ToArray());
        Assert.All(first, t => Assert.Equal(172, t.X, 1));

        var second = LinesOf(page, '乙');
        Assert.Equal(new[] { 35, 7 }, second.Select(t => t.Text.Length).ToArray());
        Assert.All(second, t => Assert.Equal(172, t.X, 1));

        var third = Assert.Single(LinesOf(page, '丙'));
        Assert.Equal(45, third.Text.Length);
        Assert.Equal(ContentLeft, third.X, 1);
        Assert.Equal(PageHeight - (132 + BaselineOffset), third.BaselineY, 1);
    }

    [Fact]
    public void Convert_TopAndBottomWrap_PushesFollowingLinesBelowObject()
    {
        // 上下型环绕：对象占据 [72,132] 纵向带，后续正文整行下推到 132pt 之后
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(72, 72, 100, 60, "<wp:wrapTopAndBottom/>") +
            "</w:p>" +
            Para(Repeat('上', 45));

        var (pages, _) = Layout(body);
        var page = Assert.Single(pages);

        var anchor = Assert.Single(page.Commands.OfType<DrawTextCommand>(), t => t.Text == "锚");
        Assert.Equal(PageHeight - (72 + BaselineOffset), anchor.BaselineY, 1);

        var below = Assert.Single(LinesOf(page, '上'));
        Assert.Equal(ContentLeft, below.X, 1);
        // 整行下推到对象下边界 132pt：基线 = 页高 - (132 + 10 × 0.82)，且仍保持整栏宽单行
        Assert.Equal(PageHeight - (132 + BaselineOffset), below.BaselineY, 1);
        Assert.Equal(45, below.Text.Length);
    }

    [Fact]
    public void Convert_TightAndThroughWrap_ApproximatedAsSquareWithWarning()
    {
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(380, 72, 100, 60, "<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/><wp:lineTo x=\"0\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>") +
            "</w:p>" +
            Para(Repeat('紧', 40));

        var (pages, warnings) = Layout(body);
        Assert.Contains(warnings, w => w.Contains("紧密型/穿越型文字环绕已按矩形"));
        var lines = LinesOf(Assert.Single(pages), '紧');
        Assert.Equal(new[] { 30, 10 }, lines.Select(t => t.Text.Length).ToArray());
    }

    [Fact]
    public void Convert_VmlWrapStyleSquare_WrapsTextAroundTextBox()
    {
        const string body = """
            <w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact" w:after="0"/></w:pPr>
              <w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/><w:sz w:val="20"/></w:rPr><w:t>锚</w:t></w:r>
              <w:r><w:pict>
                <v:shape style="position:absolute;margin-left:380pt;margin-top:72pt;width:100pt;height:60pt;z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;mso-wrap-style:square">
                  <v:textbox inset="0,0,0,0"><w:txbxContent>
                    <w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/><w:sz w:val="16"/></w:rPr><w:t>框</w:t></w:r></w:p>
                  </w:txbxContent></v:textbox>
                </v:shape>
              </w:pict></w:r>
            </w:p>
            """;

        string filled = body + Para(Repeat('绕', 40));
        var (pages, _) = Layout(filled);
        var lines = LinesOf(Assert.Single(pages), '绕');
        Assert.Equal(new[] { 30, 10 }, lines.Select(t => t.Text.Length).ToArray());
        Assert.All(lines, t => Assert.Equal(ContentLeft, t.X, 1));
    }

    [Fact]
    public void Convert_BehindDocObject_DrawnBelowTextOthersAbove()
    {
        string body =
            Para("底层文字") +
            "<w:p>" + AnchorTextBox(72, 72, 200, 40, "<wp:wrapNone/>", behindDoc: true, relativeHeight: 1, fill: "FF0000") + "</w:p>" +
            "<w:p>" + AnchorTextBox(72, 200, 200, 40, "<wp:wrapNone/>", behindDoc: false, relativeHeight: 1, fill: "00FF00") + "</w:p>";

        var (pages, _) = Layout(body);
        var commands = Assert.Single(pages).Commands.ToList();
        var red = commands.FindIndex(c => c is DrawRectangleCommand r && r.Fill == new PdfColor(0xFF, 0, 0));
        var green = commands.FindIndex(c => c is DrawRectangleCommand r && r.Fill == new PdfColor(0, 0xFF, 0));
        var text = commands.FindIndex(c => c is DrawTextCommand t && t.Text == "底层文字");
        Assert.True(red >= 0 && green >= 0 && text >= 0);
        Assert.True(red < text, "behindDoc 对象应绘制在正文文字之前（文字下方）。");
        Assert.True(text < green, "非 behindDoc 对象应绘制在正文文字之后（文字上方）。");
    }

    [Fact]
    public void Convert_MultipleFloatingObjects_LayeredByRelativeHeightAscending()
    {
        // 文档顺序：红框 relativeHeight=5 在前，蓝框 relativeHeight=1 在后；层序按 relativeHeight 升序绘制，蓝在下、红在上
        string body =
            Para("正文") +
            "<w:p>" + AnchorTextBox(72, 200, 100, 60, "<wp:wrapNone/>", relativeHeight: 5, fill: "FF0000") + "</w:p>" +
            "<w:p>" + AnchorTextBox(100, 220, 100, 60, "<wp:wrapNone/>", relativeHeight: 1, fill: "0000FF") + "</w:p>";

        var (pages, _) = Layout(body);
        var commands = Assert.Single(pages).Commands.ToList();
        var red = commands.FindIndex(c => c is DrawRectangleCommand r && r.Fill == new PdfColor(0xFF, 0, 0));
        var blue = commands.FindIndex(c => c is DrawRectangleCommand r && r.Fill == new PdfColor(0, 0, 0xFF));
        Assert.True(red >= 0 && blue >= 0);
        Assert.True(blue < red, "relativeHeight 较小者先绘制，较大的压在更上层。");
    }

    [Fact]
    public void Convert_SquareWrapInColumn_OnlyWrapsLinesOfOverlappingColumn()
    {
        // 两栏（栏间距 36pt）：栏 0 为 72..279.65，栏 1 为 315.65..523.3。
        // 避让区 [72,172] × [72,112] 仅与栏 0 水平重叠：栏 0 文字被挤到对象右侧（起点 172pt、可用宽 107.65pt），
        // 栏 1 不受影响仍按整栏宽 207.65pt 排布。
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(72, 72, 100, 40, "<wp:wrapSquare wrapText=\"bothSides\"/>") +
            "</w:p>" +
            Para(Repeat('甲', 60)) +
            "<w:p><w:r><w:br w:type=\"column\"/></w:r></w:p>" +
            Para(Repeat('乙', 20));

        var (pages, _) = Layout(body, "<w:cols w:num=\"2\" w:space=\"720\"/>");
        var page = Assert.Single(pages);
        double col0Width = (ContentWidth - 36) / 2;
        double col1Left = ContentLeft + col0Width + 36;

        var col0 = LinesOf(page, '甲');
        Assert.Equal(10, col0[0].Text.Length); // 207.65 - 100 = 107.65pt 可用宽 → 10 字
        Assert.All(col0.Take(2), t => Assert.Equal(172, t.X, 1));

        var col1 = Assert.Single(LinesOf(page, '乙'));
        Assert.Equal(col1Left, col1.X, 1);
        Assert.Equal(20, col1.Text.Length); // 整栏宽 207.65pt：20 字一行装得下
    }

    [Fact]
    public void Convert_SquareWrapBlockingWholeColumn_PushesLinesAndPaginatesWithoutOverlap()
    {
        // 避让区 [72,512] × [700,760]：右侧仅剩 11.3pt（< 24pt 最小空档），整栏视为遮挡，行下推到 760pt 后分页
        string body =
            "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"exact\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"20\"/></w:rPr><w:t>锚</w:t></w:r>" +
            AnchorTextBox(72, 700, 440, 60, "<wp:wrapSquare wrapText=\"bothSides\"/>") +
            "</w:p>" +
            Para(Repeat('长', 4000));

        var (pages, _) = Layout(body);
        Assert.Equal(2, pages.Count);

        // 第 1 页的正文行不得落入避让区纵向带 [700,760]（对应基线区间内不应有指令）
        double bandTopBaseline = PageHeight - (760 + BaselineOffset);
        double bandBottomBaseline = PageHeight - (700 + BaselineOffset);
        var firstTexts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.NotEmpty(firstTexts);
        Assert.DoesNotContain(firstTexts, t => t.BaselineY > bandTopBaseline && t.BaselineY < bandBottomBaseline);
        // 行被推到 760pt 后超过正文下边界 769.9-12 → 换到第 2 页继续排
        Assert.Contains(pages[1].Commands.OfType<DrawTextCommand>(), t => t.Text.Length > 0 && t.Text.All(ch => ch == '长'));
    }
}

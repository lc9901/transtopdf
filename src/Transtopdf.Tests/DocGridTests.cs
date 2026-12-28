using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// w:docGrid 行网格吸附（1.9）的解析与布局测试。
/// 几何基于 RawDocx 默认 A4 纵向节：页边距 72pt，内容区 72..523.3（宽 451.3pt）、下边界 769.9pt；
/// 正文 10pt 等宽字符每行 45 字，auto 单倍行距（w:line=240 auto）自然行高 = 10 × 1.2 = 12pt，
/// 行内基线偏移取行内最大字号（缺省 10.5pt）× 0.82。
/// </summary>
[Collection("Pdfium")]
public sealed class DocGridTests
{
    private readonly PdfiumFixture _pdfium;
    public DocGridTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const double PageHeight = 841.9;
    private const double MarginTop = 72;
    private const double ContentLeft = 72;
    private const double BaselineOffset = 10.5 * 0.82;

    /// <summary>行网格：每格 18pt（linePitch=360 twips）。</summary>
    private const string Grid18 = "<w:docGrid w:type=\"lines\" w:linePitch=\"360\"/>";
    /// <summary>行网格：每格 15.6pt（linePitch=312 twips，中文 Word 常见值）。</summary>
    private const string Grid15_6 = "<w:docGrid w:type=\"lines\" w:linePitch=\"312\"/>";
    private const string AutoSingle = "<w:spacing w:line=\"240\" w:lineRule=\"auto\" w:after=\"0\"/>";

    private static string Repeat(char c, int n) => new(c, n);

    private static string Para(string text, string spacingXml = AutoSingle, string pPrExtra = "", int halfPoints = 20)
        => "<w:p><w:pPr>" + spacingXml + pPrExtra + "</w:pPr>" +
           "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/>" +
           $"<w:sz w:val=\"{halfPoints}\"/></w:rPr><w:t>{text}</w:t></w:r></w:p>";

    private static (IReadOnlyList<PdfPage> Pages, IReadOnlyList<string> Warnings, Transtopdf.Docx.DocumentModel Model)
        Layout(string body, string? sectionProps = null)
    {
        using var docx = RawDocx.Build(body, sectionPropsXml: sectionProps);
        var options = new ConversionOptions();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        using var fonts = new FontResolver(options);
        var engine = new Transtopdf.Docx.LayoutEngine(model, options, fonts);
        return (engine.Layout(), engine.Warnings, model);
    }

    private static List<DrawTextCommand> LinesOf(PdfPage page, char c)
        => page.Commands.OfType<DrawTextCommand>().Where(t => t.Text.Length > 0 && t.Text.All(ch => ch == c)).ToList();

    private static double BaselineOf(double topY) => PageHeight - (topY + BaselineOffset);

    [Fact]
    public void Convert_AutoSpacing_SnapsLineHeightUpToPitch()
    {
        // 自然行高 12pt，网格 18pt：每行吸附为一格 18pt，三段首行顶依次 72 / 90 / 108
        string body = Para("甲") + Para("乙") + Para("丙");
        var (pages, _, _) = Layout(body, Grid18);
        var page = Assert.Single(pages);

        Assert.Equal(BaselineOf(72), Assert.Single(LinesOf(page, '甲')).BaselineY, 2);
        Assert.Equal(BaselineOf(90), Assert.Single(LinesOf(page, '乙')).BaselineY, 2);
        Assert.Equal(BaselineOf(108), Assert.Single(LinesOf(page, '丙')).BaselineY, 2);
    }

    [Fact]
    public void Convert_ChineseWordGrid312_SnapsTo15Point6()
    {
        // 10pt 单倍自然行高 12pt < 15.6pt：两段首行顶 72 / 87.6
        string body = Para("甲") + Para("乙");
        var (pages, _, _) = Layout(body, Grid15_6);
        var page = Assert.Single(pages);

        Assert.Equal(BaselineOf(72), Assert.Single(LinesOf(page, '甲')).BaselineY, 2);
        Assert.Equal(BaselineOf(72 + 15.6), Assert.Single(LinesOf(page, '乙')).BaselineY, 2);
    }

    [Fact]
    public void Convert_FontTallerThanPitch_SpansMultipleGridLines()
    {
        // 18pt 字号自然行高 21.6pt > 18pt：跨 2 格共 36pt，后续段首行顶 108
        string body = Para("大", halfPoints: 36) + Para("小");
        var (pages, _, _) = Layout(body, Grid18);
        var page = Assert.Single(pages);

        var big = Assert.Single(LinesOf(page, '大'));
        Assert.Equal(PageHeight - (MarginTop + 18 * 0.82), big.BaselineY, 2);
        Assert.Equal(BaselineOf(72 + 36), Assert.Single(LinesOf(page, '小')).BaselineY, 2);
    }

    [Fact]
    public void Convert_ExactAndAtLeastLineSpacing_AreNotSnapped()
    {
        // exact 15pt：两行顶 72 / 87，不被网格 18 放大；后续 atLeast 20pt 段从 102 起，两行间距 20 不吸附到 36
        string body =
            Para(Repeat('甲', 50), "<w:spacing w:line=\"300\" w:lineRule=\"exact\" w:after=\"0\"/>") +
            Para(Repeat('乙', 50), "<w:spacing w:line=\"400\" w:lineRule=\"atLeast\" w:after=\"0\"/>");

        var (pages, _, _) = Layout(body, Grid18);
        var page = Assert.Single(pages);

        var a = LinesOf(page, '甲');
        Assert.Equal(2, a.Count);
        Assert.Equal(BaselineOf(72), a[0].BaselineY, 2);
        Assert.Equal(BaselineOf(87), a[1].BaselineY, 2);

        var b = LinesOf(page, '乙');
        Assert.Equal(2, b.Count);
        Assert.Equal(BaselineOf(102), b[0].BaselineY, 2);
        Assert.Equal(BaselineOf(122), b[1].BaselineY, 2);
    }

    [Fact]
    public void Convert_SnapToGridDisabled_KeepsNaturalLineHeight()
    {
        // snapToGrid=0 的段落：两行 12pt（顶 72 / 84），结束后下一段从 96 起步并恢复吸附
        string body =
            Para(Repeat('关', 50), pPrExtra: "<w:snapToGrid w:val=\"0\"/>") +
            Para("开");

        var (pages, _, _) = Layout(body, Grid18);
        var page = Assert.Single(pages);

        var off = LinesOf(page, '关');
        Assert.Equal(2, off.Count);
        Assert.Equal(BaselineOf(72), off[0].BaselineY, 2);
        Assert.Equal(BaselineOf(84), off[1].BaselineY, 2);
        Assert.Equal(BaselineOf(96), Assert.Single(LinesOf(page, '开')).BaselineY, 2);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("<w:docGrid w:type=\"default\" w:linePitch=\"360\"/>")]
    [InlineData("<w:docGrid w:linePitch=\"360\"/>")]
    [InlineData("<w:docGrid w:type=\"snapToChars\" w:linePitch=\"360\"/>")]
    public void Convert_NoLineGrid_KeepsNaturalLineHeight(string? sectionProps)
    {
        string body = Para("甲") + Para("乙");
        var (pages, _, _) = Layout(body, sectionProps);
        var page = Assert.Single(pages);

        Assert.Equal(BaselineOf(72), Assert.Single(LinesOf(page, '甲')).BaselineY, 2);
        Assert.Equal(BaselineOf(84), Assert.Single(LinesOf(page, '乙')).BaselineY, 2);
    }

    [Fact]
    public void Convert_LinesAndCharsGrid_SnapsLinesAndWarnsOnCharSpace()
    {
        string grid = "<w:docGrid w:type=\"linesAndChars\" w:linePitch=\"360\" w:charSpace=\"100\"/>";
        string body = Para("甲") + Para("乙");
        var (pages, warnings, model) = Layout(body, grid);

        var page = Assert.Single(pages);
        Assert.Equal(BaselineOf(72), Assert.Single(LinesOf(page, '甲')).BaselineY, 2);
        Assert.Equal(BaselineOf(90), Assert.Single(LinesOf(page, '乙')).BaselineY, 2);
        Assert.Contains(warnings, w => w.Contains("字符网格"));
        Assert.Equal(5, Assert.Single(model.Sections).DocGridCharSpace, 3);
    }

    [Fact]
    public void Convert_InlineTextBoxLine_NotSnappedToGrid()
    {
        // 行内文本框高 100pt：行高保持 100pt 不被向上取整到 108pt，后续段首行顶 172
        const string body = """
            <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/></w:pPr>
              <w:r><w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="2540000" cy="1270000"/>
                  <wp:docPr id="1" name="InlineBox"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                        <wps:txbx><w:txbxContent>
                          <w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/><w:sz w:val="20"/></w:rPr><w:t>框</w:t></w:r></w:p>
                        </w:txbxContent></wps:txbx>
                        <wps:bodyPr/>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing></w:r>
            </w:p>
            """;
        string full = body + Para("后");

        var (pages, _, _) = Layout(full, Grid18);
        var page = Assert.Single(pages);
        var after = Assert.Single(LinesOf(page, '后'));
        Assert.Equal(BaselineOf(72 + 100), after.BaselineY, 1);
    }

    [Fact]
    public void Convert_TableCells_NotAffectedByLineGrid()
    {
        // 对比「无网格 / 有网格」两版：表前段落高度 12 → 18（差 6pt），
        // 表格行高应保持不变，因此底部边框 Y 坐标之差应恰为 6pt（若单元格被吸附则为 12pt）
        const string table = """
            <w:tbl>
              <w:tblPr>
                <w:tblW w:w="4000" w:type="dxa"/>
                <w:tblBorders>
                  <w:top w:val="single" w:sz="4" w:color="000000"/>
                  <w:left w:val="single" w:sz="4" w:color="000000"/>
                  <w:bottom w:val="single" w:sz="4" w:color="000000"/>
                  <w:right w:val="single" w:sz="4" w:color="000000"/>
                  <w:insideH w:val="single" w:sz="4" w:color="000000"/>
                  <w:insideV w:val="single" w:sz="4" w:color="000000"/>
                </w:tblBorders>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>
                <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/></w:pPr>
                  <w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/><w:sz w:val="20"/></w:rPr><w:t>格</w:t></w:r></w:p>
              </w:tc></w:tr>
            </w:tbl>
            """;
        string body = Para("甲") + table;

        static double BottomBorderY(IReadOnlyList<PdfPage> pages)
        {
            var page = Assert.Single(pages);
            return page.Commands.OfType<DrawLineCommand>()
                .Where(l => Math.Abs(l.Y1 - l.Y2) < 0.001)
                .Min(l => l.Y1);
        }

        var (noGrid, _, _) = Layout(body);
        var (withGrid, _, _) = Layout(body, Grid18);
        double diff = BottomBorderY(noGrid) - BottomBorderY(withGrid);
        Assert.Equal(6, diff, 2);
        // 单元格内文字位置同样只随表格整体下移 6pt：两版行内相对行顶基线一致
        var noGridText = Assert.Single(LinesOf(Assert.Single(noGrid), '格'));
        var gridText = Assert.Single(LinesOf(Assert.Single(withGrid), '格'));
        Assert.Equal(6, noGridText.BaselineY - gridText.BaselineY, 2);
        Assert.True(gridText.X >= ContentLeft && gridText.X < ContentLeft + 20, "单元格文字应位于表格左边界内侧。");
    }

    [Fact]
    public void Parse_DocGridAndSnapToGrid_WriteSectionAndParagraphModel()
    {
        string body = Para("甲", pPrExtra: "<w:snapToGrid w:val=\"0\"/>") + Para("乙");
        var (_, _, model) = Layout(body, Grid15_6);
        var section = Assert.Single(model.Sections);
        Assert.Equal("lines", section.DocGridType);
        Assert.Equal(15.6, section.DocGridLinePitch, 3);
        Assert.True(section.HasLineGrid);

        var p1 = Assert.IsType<Transtopdf.Docx.ParagraphNode>(section.Blocks[0]);
        var p2 = Assert.IsType<Transtopdf.Docx.ParagraphNode>(section.Blocks[1]);
        Assert.False(p1.Properties.SnapToGrid);
        Assert.Null(p2.Properties.SnapToGrid);

        // 未声明 type 或未声明 linePitch 时 HasLineGrid 为 false
        var (_, _, noType) = Layout(Para("丙"), "<w:docGrid w:linePitch=\"312\"/>");
        Assert.False(Assert.Single(noType.Sections).HasLineGrid);
        var (_, _, noPitch) = Layout(Para("丁"), "<w:docGrid w:type=\"lines\"/>");
        Assert.False(Assert.Single(noPitch.Sections).HasLineGrid);
    }
}

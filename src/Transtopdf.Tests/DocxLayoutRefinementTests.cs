using Transtopdf.Core;
using Transtopdf.Docx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 真实样本「手工测试文档_03.docx」对照 WPS 的版式回归：
/// ① 文档行网格下「单倍行高」按行内实际文字的字体自然行高（hhea asc−desc+lineGap / upm）吸附——
///    华文仿宋 1.301（12pt 即 15.612pt，超过 15.6pt 网格间距，占 2 格 31.2pt）、黑体/宋体 1.141；
///    空段落与表格单元格用实际 run 字号，不能拿段落默认字号 12pt 去乘华文仿宋比例。
/// ② 表格单元格 w:vAlign（center/bottom）在行高或 vMerge 合并区总高内垂直定位内容。
/// ③ 段落显式 w:spacing@before/after="0" 必须覆盖样式继承的段前/段后距。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxLayoutRefinementTests
{
    private const double PageHeight = 841.9;
    private const string Grid15_6 = "<w:docGrid w:type=\"lines\" w:linePitch=\"312\"/>";

    /// <summary>Normal：华文仿宋 12pt、1.5 倍行距（与真实样本 Normal 样式同构）。</summary>
    private const string NormalHuawenFangsongStylesXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
        "<w:name w:val=\"Normal\"/>" +
        "<w:pPr><w:spacing w:line=\"360\" w:lineRule=\"auto\"/></w:pPr>" +
        "<w:rPr><w:rFonts w:eastAsia=\"华文仿宋\"/><w:sz w:val=\"24\"/></w:rPr>" +
        "</w:style>" +
        "</w:styles>";

    /// <summary>Normal 10.5pt 无段距行距（表格 vAlign 测试用，自然行高 12.6pt）。</summary>
    private const string PlainStylesXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
        "<w:name w:val=\"Normal\"/>" +
        "<w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"21\"/></w:rPr>" +
        "</w:style>" +
        "</w:styles>";

    private const string TableBorders =
        "<w:tblBorders>" +
        "<w:top w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "<w:left w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "<w:bottom w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "<w:right w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "<w:insideH w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "<w:insideV w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>" +
        "</w:tblBorders>";

    private static IReadOnlyList<PdfPage> Layout(string body, string? stylesXml = null,
        string? sectionPropsXml = null)
    {
        using var docx = RawDocx.Build(body, stylesXml: stylesXml, sectionPropsXml: sectionPropsXml);
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        return new LayoutEngine(model, options, fonts).Layout();
    }

    private static string RunParagraph(string text, string eastAsia, int halfPoints, string spacing)
        => "<w:p><w:pPr>" + spacing + "</w:pPr>" +
           "<w:r><w:rPr><w:rFonts w:eastAsia=\"" + eastAsia + "\"/><w:sz w:val=\"" + halfPoints + "\"/>" +
           "</w:rPr><w:t>" + text + "</w:t></w:r></w:p>";

    private static DrawTextCommand LineOf(PdfPage page, string text)
        => Assert.Single(page.Commands.OfType<DrawTextCommand>(), t => t.Text == text);

    /// <summary>取首行表格上下边框 y 坐标差（行高）。</summary>
    private static double RowHeight(PdfPage page)
    {
        var horizontals = page.Commands.OfType<DrawLineCommand>()
            .Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01 && Math.Abs(l.X2 - l.X1) > 5)
            .Select(l => l.Y1)
            .Distinct()
            .OrderBy(y => y)
            .ToList();
        Assert.True(horizontals.Count >= 2, "应能取到表格上下边框。");
        return horizontals[^1] - horizontals[0];
    }

    // ---------------- ① 字体自然行高与行网格 ----------------

    [Theory]
    [InlineData("华文仿宋", 24, 360, 31.2)] // 12pt × 1.301 = 15.612 > 15.6 → 2 格 31.2（WPS 附录实测）
    [InlineData("华文仿宋", 21, 360, 23.4)] // 10.5pt × 1.301 = 13.66 → 单倍 1 格 15.6，1.5 倍 23.4
    [InlineData("华文仿宋", 24, 240, 31.2)] // 12pt 单倍：2 格 31.2
    [InlineData("SimHei", 32, 360, 31.2)]   // 黑体 16pt × 1.141 = 18.26 → 2 格，1.5 倍 max(23.4, 31.2)
    [InlineData("SimHei", 24, 360, 23.4)]   // 黑体 12pt × 1.141 = 13.69 → 1 格，1.5 倍 23.4
    [InlineData("SimHei", 44, 240, 31.2)]   // 黑体 22pt 单倍：25.1 → 2 格 31.2（WPS 封面标题实测）
    [InlineData("SimSun", 32, 360, 31.2)]   // 宋体 16pt × 1.141 → 2 格 31.2
    public void Grid_LineHeight_UsesFontNaturalLineRatio(string eastAsia, int halfPoints, int line,
        double expectedHeight)
    {
        // 两段同样式同样字号：两段首行基线差即第一段行高
        string spacing = "<w:spacing w:line=\"" + line + "\" w:lineRule=\"auto\" w:after=\"0\"/>";
        string body = RunParagraph("甲", eastAsia, halfPoints, spacing) +
                      RunParagraph("乙", eastAsia, halfPoints, spacing);
        var page = Assert.Single(Layout(body, sectionPropsXml: Grid15_6));

        double height = LineOf(page, "甲").BaselineY - LineOf(page, "乙").BaselineY;
        Assert.Equal(expectedHeight, height, 1);
    }

    [Fact]
    public void Grid_EmptyParagraph_UsesFallbackOnePointTwoNotFontRatio()
    {
        // 甲（华文仿宋 12pt 1.5 倍）→ 31.2；空段（无文字 run，继承 Normal）→ 首行 23.4 而非 31.2
        string body =
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>" +
            "<w:p/>" +
            "<w:p><w:r><w:t>乙</w:t></w:r></w:p>";
        var page = Assert.Single(Layout(body, NormalHuawenFangsongStylesXml, Grid15_6));

        double gap = LineOf(page, "甲").BaselineY - LineOf(page, "乙").BaselineY;
        // 甲段行高 31.2（华文仿宋 12pt 占 2 格）+ 空段行高 23.4（1.5 × 15.6）
        Assert.Equal(31.2 + 23.4, gap, 1);
    }

    [Fact]
    public void Grid_TableCellWithSmallerRunFont_UsesActualRunFontSize()
    {
        // 单元格段落默认 run 继承 Normal 12pt 华文仿宋，但文字 run 为 10.5pt：
        // 行高 = max(1.5×15.6, 10.5×1.301 吸附 1 格) = 23.4，加 0.5pt 行边框厚度 = 23.9
        const string table =
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" + TableBorders + "</w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
            "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"华文仿宋\"/><w:sz w:val=\"21\"/></w:rPr>" +
            "<w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        var page = Assert.Single(Layout(table, NormalHuawenFangsongStylesXml, Grid15_6));

        Assert.Equal(23.4 + 0.5, RowHeight(page), 1);
    }

    // ---------------- ② 表格单元格垂直对齐 ----------------

    private static string VAlignTable(string? vAlign)
    {
        string tcPr = "<w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>" +
                      (vAlign is null ? "" : "<w:vAlign w:val=\"" + vAlign + "\"/>") + "</w:tcPr>";
        return "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" + TableBorders + "</w:tblPr>" +
               "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
               "<w:tr>" +
               "<w:tc>" + tcPr +
               "<w:p><w:r><w:t>甲</w:t></w:r></w:p><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc>" +
               "<w:tc>" + tcPr + "<w:p><w:r><w:t>丙</w:t></w:r></w:p></w:tc>" +
               "</w:tr></w:tbl>";
    }

    [Fact]
    public void TableCell_VerticalAlignTopCenterBottom()
    {
        // 左格两行撑高（2 × 12.6pt），右格单行：top 与左首行齐、center 位于两行中点、bottom 与左末行齐
        var topPage = Assert.Single(Layout(VAlignTable(null), PlainStylesXml));
        var centerPage = Assert.Single(Layout(VAlignTable("center"), PlainStylesXml));
        var bottomPage = Assert.Single(Layout(VAlignTable("bottom"), PlainStylesXml));

        double a = LineOf(topPage, "甲").BaselineY;
        double b = LineOf(topPage, "乙").BaselineY;
        Assert.True(a > b);

        Assert.Equal(a, LineOf(topPage, "丙").BaselineY, 1);
        Assert.Equal((a + b) / 2, LineOf(centerPage, "丙").BaselineY, 1);
        Assert.Equal(b, LineOf(bottomPage, "丙").BaselineY, 1);
    }

    [Fact]
    public void TableCell_VerticalAlignCenter_CentersInVMergeArea()
    {
        // 左列三行合并 + vAlign=center，右列三行各一行文字：合并格单行应落在合并区纵向中点（与第二行齐）
        string body =
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" + TableBorders + "</w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            "<w:tr>" +
            "<w:tc><w:tcPr><w:vMerge w:val=\"restart\"/><w:vAlign w:val=\"center\"/></w:tcPr>" +
            "<w:p><w:r><w:t>合并</w:t></w:r></w:p></w:tc>" +
            "<w:tc><w:p><w:r><w:t>一</w:t></w:r></w:p></w:tc>" +
            "</w:tr>" +
            "<w:tr>" +
            "<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>" +
            "<w:tc><w:p><w:r><w:t>二</w:t></w:r></w:p></w:tc>" +
            "</w:tr>" +
            "<w:tr>" +
            "<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>" +
            "<w:tc><w:p><w:r><w:t>三</w:t></w:r></w:p></w:tc>" +
            "</w:tr></w:tbl>";
        var page = Assert.Single(Layout(body, PlainStylesXml));

        double y2 = LineOf(page, "二").BaselineY;
        Assert.Equal(y2, LineOf(page, "合并").BaselineY, 1);
        Assert.True(LineOf(page, "一").BaselineY > y2 && y2 > LineOf(page, "三").BaselineY);
    }

    // ---------------- ③ 显式段距 0 覆盖样式 ----------------

    [Fact]
    public void Paragraph_ExplicitZeroSpacing_OverridesStyleSpacing()
    {
        const string stylesXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
            "<w:name w:val=\"Normal\"/>"
            + "<w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"21\"/></w:rPr>" +
            "</w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Spaced\">" +
            "<w:name w:val=\"Spaced\"/><w:basedOn w:val=\"Normal\"/>" +
            "<w:pPr><w:spacing w:before=\"600\" w:after=\"300\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
            "</w:style>" +
            "</w:styles>";
        string body =
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p>" +
            // 显式 0 覆盖 Spaced 的 before=30pt / after=15pt（零段距必须压在文首/文末与邻段之间）
            "<w:p><w:pPr><w:pStyle w:val=\"Spaced\"/><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" +
            "<w:r><w:t>乙</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Spaced\"/></w:pPr><w:r><w:t>丙</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>丁</w:t></w:r></w:p>";
        var page = Assert.Single(Layout(body, stylesXml));

        double dAB = LineOf(page, "甲").BaselineY - LineOf(page, "乙").BaselineY; // L + 0
        double dBC = LineOf(page, "乙").BaselineY - LineOf(page, "丙").BaselineY; // L + 0 + 30
        double dCD = LineOf(page, "丙").BaselineY - LineOf(page, "丁").BaselineY; // L + 15 + 0
        double line = dAB;
        Assert.Equal(line + 30, dBC, 1);
        Assert.Equal(line + 15, dCD, 1);
    }
}

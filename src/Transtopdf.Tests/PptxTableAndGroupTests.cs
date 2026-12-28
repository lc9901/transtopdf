using System.Text;
using Transtopdf.Core;
using Transtopdf.Pptx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 2.3a 测试：a:tbl 表格（列宽、行高自动增高、边框底纹、合并单元格）与
/// p:grpSp 组合坐标变换（chOff/chExt → off/ext）。
/// </summary>
[Collection("Pdfium")]
public sealed class PptxTableAndGroupTests
{
    private static long E(double pt) => (long)Math.Round(pt * 12700, MidpointRounding.AwayFromZero);

    private static string Xfrm(double x, double y, double w, double h)
        => $"<a:xfrm><a:off x=\"{E(x)}\" y=\"{E(y)}\"/><a:ext cx=\"{E(w)}\" cy=\"{E(h)}\"/></a:xfrm>";

    private static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";

    private static (PresentationModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(MemoryStream pptx)
    {
        pptx.Position = 0;
        var options = new ConversionOptions();
        var warnings = new WarningSink();
        var model = PptxParser.Parse(pptx, options, warnings);
        using var fonts = new FontResolver(options);
        var pages = new PptxLayoutEngine(model, fonts, warnings).Layout().ToList();
        return (model, pages, warnings);
    }

    private static string TableXml(string rowsXml, string colsXml = "", string tblPrExtra = "")
        => "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"2\" name=\"Table 1\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>" +
           $"<p:xfrm><a:off x=\"{E(10)}\" y=\"{E(10)}\"/><a:ext cx=\"{E(450)}\" cy=\"{E(90)}\"/></p:xfrm>" +
           "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">" +
           $"<a:tbl><a:tblPr firstRow=\"1\" bandRow=\"1\">{tblPrExtra}" +
           $"<a:lnL w=\"{E(1)}\">{Solid("8EA9DB")}</a:lnL><a:lnR w=\"{E(1)}\">{Solid("8EA9DB")}</a:lnR>" +
           $"<a:lnT w=\"{E(1)}\">{Solid("8EA9DB")}</a:lnT><a:lnB w=\"{E(1)}\">{Solid("8EA9DB")}</a:lnB>" +
           "</a:tblPr>" +
           $"<a:tblGrid>{colsXml}</a:tblGrid>{rowsXml}</a:tbl>" +
           "</a:graphicData></a:graphic></p:graphicFrame>";

    private static string Cell(string text, string tcPr = "", string attrs = "")
        => $"<a:tc{attrs}>{tcPr}<a:txBody><a:bodyPr/><a:lstStyle/>" +
           $"<a:p><a:r><a:rPr sz=\"1400\"><a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/></a:rPr><a:t>{text}</a:t></a:r></a:p>" +
           "</a:txBody></a:tc>";

    [Fact]
    public void Parse_Table_ReadsGridRowsBordersFillAndMergedSpans()
    {
        string cols = $"<a:gridCol w=\"{E(100)}\"/><a:gridCol w=\"{E(150)}\"/><a:gridCol w=\"{E(200)}\"/>";
        string rows =
            $"<a:tr h=\"{E(30)}\">" +
            Cell("表头一", "<a:tcPr>" + Solid("1F4E79") + "</a:tcPr>") +
            Cell("表头二", "<a:tcPr>" + Solid("1F4E79") + "</a:tcPr>", " gridSpan=\"2\"") +
            "<a:tc hMerge=\"1\"/>" +
            "</a:tr>" +
            $"<a:tr h=\"{E(40)}\">" +
            Cell("合并单元格", "", " gridSpan=\"3\"") +
            "<a:tc hMerge=\"1\"/><a:tc hMerge=\"1\"/>" +
            "</a:tr>";
        var (model, _, _) = ParseAndLayout(RawPptx.Build(TableXml(rows, cols)));

        var table = Assert.IsType<TableNode>(Assert.Single(model.Slides[0].Shapes));
        Assert.Equal("100,150,200", string.Join(",", table.Columns.Select(c => c.Width)));
        Assert.Equal("30,40", string.Join(",", table.Rows.Select(r => r.Height)));
        Assert.Equal(3, table.Rows[0].Cells.Count);
        Assert.Equal(2, table.Rows[0].Cells[1].ColumnSpan);
        Assert.True(table.Rows[0].Cells[2].IsMergedContinuation);
        Assert.Equal(3, table.Rows[1].Cells[0].ColumnSpan);
        Assert.Equal(new PdfColor(0x1F, 0x4E, 0x79),
            Assert.IsType<FillModel.SolidFill>(table.Rows[0].Cells[0].Fill).Color);
        Assert.Equal(1, table.Rows[0].Cells[0].Borders.Left!.Width);
    }

    [Fact]
    public void Layout_Table_DrawsFillBordersAndTextInPdfCoordinates()
    {
        string cols = $"<a:gridCol w=\"{E(100)}\"/><a:gridCol w=\"{E(120)}\"/>";
        string rows = $"<a:tr h=\"{E(30)}\">{Cell("标题", "<a:tcPr>" + Solid("1F4E79") + "</a:tcPr>")}{Cell("内容")}</a:tr>";
        var (_, pages, _) = ParseAndLayout(RawPptx.Build(TableXml(rows, cols)));

        var cmds = pages[0].Commands;
        var fill = Assert.Single(cmds.OfType<DrawRectangleCommand>().Where(r => r.Fill is not null));
        Assert.Equal(10, fill.X);
        Assert.Equal(540 - 40, fill.Y);
        Assert.Equal(100, fill.Width);
        Assert.Equal(30, fill.Height);
        Assert.True(cmds.OfType<DrawLineCommand>().Count() >= 4); // 上/左/下/右四边
        Assert.Contains(cmds.OfType<DrawTextCommand>(), t => t.Text.StartsWith("标题"));
    }

    [Fact]
    public void Layout_TableAutoGrowsRowWhenTextExceedsSpecifiedHeight()
    {
        string cols = $"<a:gridCol w=\"{E(80)}\"/>";
        string longPara =
            "<a:p><a:r><a:rPr sz=\"1800\"><a:ea typeface=\"SimHei\"/></a:rPr><a:t>第一行很长很长的表格内容需要自动换行并撑高行高</a:t></a:r></a:p>";
        string tallCell = "<a:tc><a:tcPr/><a:txBody><a:bodyPr/><a:lstStyle/>" + longPara + "</a:txBody></a:tc>";
        string shortCell = Cell("A");
        string compact = TableXml(
            $"<a:tr h=\"{E(10)}\">{shortCell}</a:tr><a:tr h=\"{E(20)}\">{shortCell}</a:tr>", cols);
        string expanded = TableXml(
            $"<a:tr h=\"{E(10)}\">{tallCell}</a:tr><a:tr h=\"{E(20)}\">{shortCell}</a:tr>", cols);

        var (_, compactPages, _) = ParseAndLayout(RawPptx.Build(compact));
        var (_, expandedPages, _) = ParseAndLayout(RawPptx.Build(expanded));

        double CompactSecondRowTop() => compactPages[0].Commands.OfType<DrawTextCommand>()
            .Single(t => t.Text == "A" && t.BaselineY < 500).BaselineY;
        double ExpandedSecondRowTop() => expandedPages[0].Commands.OfType<DrawTextCommand>()
            .Single(t => t.Text == "A" && t.BaselineY < 500).BaselineY;
        Assert.True(ExpandedSecondRowTop() < CompactSecondRowTop() - 20,
            "首行文本超高时第二行应被下推（PDF y 更小）。");
    }

    [Fact]
    public void Layout_GroupMapsChildCoordinatesFromChOffChExt()
    {
        // chOff=(0,0), chExt=(100,50) → off=(100,50), ext=(200,100)，缩放 2 倍
        string child = "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Child\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
                       $"<p:spPr>{Xfrm(10, 10, 30, 20)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{Solid("FF0000")}</p:spPr></p:sp>";
        string group =
            "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"2\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
            "<p:grpSpPr><a:xfrm>" +
            $"<a:off x=\"{E(100)}\" y=\"{E(50)}\"/><a:ext cx=\"{E(200)}\" cy=\"{E(100)}\"/>" +
            $"<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{E(100)}\" cy=\"{E(50)}\"/>" +
            "</a:xfrm></p:grpSpPr>" + child + "</p:grpSp>";
        var (model, pages, _) = ParseAndLayout(RawPptx.Build(group));

        var grp = Assert.IsType<GroupNode>(Assert.Single(model.Slides[0].Shapes));
        Assert.Single(grp.Children);
        var rect = Assert.Single(pages[0].Commands.OfType<DrawRectangleCommand>());
        Assert.Equal(120, rect.X);
        Assert.Equal(540 - (70 + 40), rect.Y);
        Assert.Equal(60, rect.Width);
        Assert.Equal(40, rect.Height);
    }

    [Fact]
    public void Convert_TableAndGroup_ExtractsTextWithPdfium()
    {
        string childText =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"GroupText\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(10, 10, 200, 40)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz=\"1800\"><a:ea typeface=\"SimHei\"/></a:rPr>" +
            "<a:t>组内文字</a:t></a:r></a:p></p:txBody></p:sp>";
        string group =
            "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"2\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
            "<p:grpSpPr><a:xfrm>" +
            $"<a:off x=\"{E(20)}\" y=\"{E(20)}\"/><a:ext cx=\"{E(220)}\" cy=\"{E(50)}\"/>" +
            $"<a:chOff x=\"{E(10)}\" y=\"{E(10)}\"/><a:chExt cx=\"{E(220)}\" cy=\"{E(50)}\"/>" +
            "</a:xfrm></p:grpSpPr>" + childText + "</p:grpSp>";
        string table = TableXml(
            $"<a:tr h=\"{E(30)}\">{Cell("表头 A")}{Cell("表头 B")}</a:tr>" +
            $"<a:tr h=\"{E(30)}\">{Cell("值 1")}{Cell("值 2")}</a:tr>",
            $"<a:gridCol w=\"{E(120)}\"/><a:gridCol w=\"{E(120)}\"/>");

        using var pptx = RawPptx.Build(group + table);
        using var pdf = new MemoryStream();
        PptxConverter.Convert(pptx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        // PDFium 抽取顺序按字体/文本块分组，不保证与绘制顺序一致，逐项断言关键字
        Assert.True(text.Contains("组内文字"), text);
        Assert.True(text.Contains("表头"), text);
        Assert.True(text.Contains("值 1"), text);
        Assert.True(text.Contains("值 2"), text);
    }
}

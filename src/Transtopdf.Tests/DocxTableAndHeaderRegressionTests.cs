using Transtopdf.Core;
using Transtopdf.Docx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 真实样本暴露的 DOCX 回归：单元格局部边框回落、vMerge 纵向合并、跨节页眉继承与中文字体别名回退。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxTableAndHeaderRegressionTests
{
    private const string TableBorders =
        "<w:tblBorders>" +
        "<w:top w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "<w:left w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "<w:bottom w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "<w:right w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "<w:insideH w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "<w:insideV w:val=\"single\" w:sz=\"8\" w:color=\"auto\"/>" +
        "</w:tblBorders>";

    private const string HeaderNs =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static (IReadOnlyList<PdfPage> Pages, DocumentModel Model, FontResolver Fonts) Layout(
        string bodyXml, string? headerXml = null, string? fontTableXml = null)
    {
        using var docx = RawDocx.Build(bodyXml, headerXml: headerXml, fontTableXml: fontTableXml);
        docx.Position = 0;
        var options = new ConversionOptions();
        var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        fonts.RegisterAliases(model.FontAliases);
        var pages = new LayoutEngine(model, options, fonts).Layout();
        return (pages, model, fonts);
    }

    private static string Paragraph(string text)
        => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    [Fact]
    public void TableCell_OnlyTopBorderDeclared_OtherEdgesFallBackToTableBorders()
    {
        string body =
            "<w:tbl><w:tblPr>" + TableBorders + "</w:tblPr>" +
            "<w:tr>" +
            "<w:tc><w:tcPr><w:tcBorders><w:top w:val=\"single\" w:sz=\"16\" w:color=\"auto\"/></w:tcBorders></w:tcPr>" +
            Paragraph("甲") + "</w:tc>" +
            "<w:tc>" + Paragraph("乙") + "</w:tc>" +
            "</w:tr></w:tbl>";
        var (pages, _, fonts) = Layout(body);
        using (fonts)
        {
            var lines = pages[0].Commands.OfType<DrawLineCommand>().ToList();
            // 2pt 显式上边框，其余三边须回落表级 1pt 边框
            Assert.Contains(lines, l => Math.Abs(l.Y1 - l.Y2) < 0.01 && Math.Abs(l.StrokeWidth - 2.0) < 0.01);
            Assert.Contains(lines, l => Math.Abs(l.X1 - l.X2) < 0.01 && Math.Abs(l.StrokeWidth - 1.0) < 0.01);
            double topY = lines.Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01).Max(l => l.Y1);
            double bottomY = lines.Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01).Min(l => l.Y1);
            Assert.Contains(lines, l => Math.Abs(l.Y1 - topY) < 0.01 && Math.Abs(l.StrokeWidth - 2.0) < 0.01);
            Assert.Contains(lines, l => Math.Abs(l.Y1 - bottomY) < 0.01 && Math.Abs(l.StrokeWidth - 1.0) < 0.01);
            Assert.Equal(2, lines.Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01).Select(l => l.Y1).Distinct().Count());
        }
    }

    [Fact]
    public void TableCell_ExplicitNoneBorder_CancelsTableBorder()
    {
        string body =
            "<w:tbl><w:tblPr>" + TableBorders + "</w:tblPr>" +
            "<w:tr>" +
            "<w:tc><w:tcPr><w:tcBorders><w:bottom w:val=\"none\"/></w:tcBorders></w:tcPr>" +
            Paragraph("左") + "</w:tc>" +
            "<w:tc>" + Paragraph("右") + "</w:tc>" +
            "</w:tr></w:tbl>";
        var (pages, _, fonts) = Layout(body);
        using (fonts)
        {
            var horizontals = pages[0].Commands.OfType<DrawLineCommand>()
                .Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01).ToList();
            double bottomY = horizontals.Min(l => l.Y1);
            // 左格显式 none 取消底边；右格仍有表级底边
            Assert.DoesNotContain(horizontals,
                l => Math.Abs(l.Y1 - bottomY) < 0.01 && l.X2 < 300);
            Assert.Contains(horizontals,
                l => Math.Abs(l.Y1 - bottomY) < 0.01 && l.X1 > 200);
        }
    }

    [Fact]
    public void VMerge_ThreeRows_DrawsNoInternalHorizontalLines()
    {
        string body =
            "<w:tbl><w:tblPr>" + TableBorders + "</w:tblPr>" +
            "<w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + Paragraph("合并") + "</w:tc>" +
            "<w:tc>" + Paragraph("第一行") + "</w:tc></w:tr>" +
            "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr></w:tc>" +
            "<w:tc>" + Paragraph("第二行") + "</w:tc></w:tr>" +
            "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr></w:tc>" +
            "<w:tc>" + Paragraph("第三行") + "</w:tc></w:tr>" +
            "</w:tbl>";
        var (pages, _, fonts) = Layout(body);
        using (fonts)
        {
            var lines = pages[0].Commands.OfType<DrawLineCommand>().ToList();
            var horizontalYs = lines.Where(l => Math.Abs(l.Y1 - l.Y2) < 0.01)
                .Select(l => l.Y1).Distinct().OrderBy(y => y).ToList();
            // 顶、两处行间（仅右列）、底，共 4 条不同高度的水平线，合并列内部无横线
            Assert.Equal(4, horizontalYs.Count);
            foreach (double y in horizontalYs.Skip(1).Take(2))
                Assert.DoesNotContain(lines,
                    l => Math.Abs(l.Y1 - l.Y2) < 0.01 && Math.Abs(l.Y1 - y) < 0.01 && l.X1 < 200);

            double topY = horizontalYs[^1];
            double bottomY = horizontalYs[0];
            Assert.Contains(lines, l => Math.Abs(l.Y1 - l.Y2) < 0.01
                && Math.Abs(l.Y1 - topY) < 0.01 && l.X1 < 200);  // 合并区顶边
            Assert.Contains(lines, l => Math.Abs(l.Y1 - l.Y2) < 0.01
                && Math.Abs(l.Y1 - bottomY) < 0.01 && l.X1 < 200); // 合并区底边
            // 合并列左侧竖线按行分段绘制，但必须连续覆盖整个合并区高度
            var leftSegments = lines.Where(l => Math.Abs(l.X1 - 72) < 0.01 && Math.Abs(l.X2 - 72) < 0.01)
                .Select(l => (Low: Math.Min(l.Y1, l.Y2), High: Math.Max(l.Y1, l.Y2)))
                .OrderBy(s => s.Low).ToList();
            Assert.Equal(bottomY, leftSegments[0].Low, 2);
            Assert.Equal(topY, leftSegments[^1].High, 2);
            for (int i = 1; i < leftSegments.Count; i++)
                Assert.Equal(leftSegments[i - 1].High, leftSegments[i].Low, 2);
            Assert.Equal(1, pages[0].Commands.OfType<DrawTextCommand>()
                .Count(c => c.Text.Contains("合并", StringComparison.Ordinal)));
        }
    }

    [Fact]
    public void Header_MissingReference_InheritsFromPreviousSection()
    {
        string body =
            Paragraph("第一节正文") +
            "<w:p><w:pPr><w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/></w:sectPr></w:pPr></w:p>" +
            Paragraph("第二节正文");
        string header =
            $"<w:hdr {HeaderNs}><w:p><w:r><w:t>报告编号页眉</w:t></w:r></w:p></w:hdr>";
        using var docx = RawDocx.Build(body, headerXml: header);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        var pages = PdfiumHelper.ExtractTextByPage(pdf.ToArray());
        Assert.Equal(2, pages.Count);
        Assert.Contains("报告编号页眉", PdfiumHelper.RemoveWhitespace(pages[0]));
        Assert.Contains("报告编号页眉", PdfiumHelper.RemoveWhitespace(pages[1]));
    }

    [Fact]
    public void FontResolver_StFangsong_FallsBackToFangSong()
    {
        using var fonts = new FontResolver(new ConversionOptions());
        FontSource requested = fonts.Resolve("华文仿宋");
        FontSource fangSong = fonts.Resolve("仿宋");
        FontSource simHei = fonts.Resolve("黑体");
        Assert.Equal(fangSong.Data, requested.Data);
        Assert.NotEqual(simHei.Data, requested.Data);
    }

    [Fact]
    public void FontTableAltName_ProvidesPerDocumentFallbackAlias()
    {
        string fontTable =
            $"<w:fonts {HeaderNs}><w:font w:name=" + "\"文档专用别名\"><w:altName w:val=\"仿宋\"/></w:font></w:fonts>";
        string body = "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"文档专用别名\" w:eastAsia=\"文档专用别名\"/>" +
            "</w:rPr><w:t>别名回退测试</w:t></w:r></w:p>";
        var (_, model, fonts) = Layout(body, fontTableXml: fontTable);
        using (fonts)
        {
            Assert.Equal("仿宋", model.FontAliases["文档专用别名"]);
            Assert.Equal(fonts.Resolve("仿宋").Data, fonts.Resolve("文档专用别名").Data);
        }
    }
}

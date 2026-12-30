using Transtopdf.Core;
using Transtopdf.Docx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 段落边框（w:pBdr）回归测试：页眉横线等段落边框需按「段宽 + space/线宽」绘制为线段。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxParagraphBorderTests
{
    private static List<DrawCommand> Layout(string bodyXml)
    {
        using var docx = RawDocx.Build(bodyXml);
        docx.Position = 0;
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        var pages = new LayoutEngine(model, options, fonts).Layout();
        return pages.SelectMany(p => p.Commands).ToList();
    }

    [Fact]
    public void ParagraphBottomBorder_DrawsLineSpanningTextWidthBelowText()
    {
        var cmds = Layout(
            "<w:p><w:pPr><w:pBdr><w:bottom w:val=\"single\" w:color=\"auto\" w:sz=\"4\" w:space=\"1\"/>" +
            "</w:pBdr></w:pPr><w:r><w:t>页眉样式横线</w:t></w:r></w:p>");
        var line = Assert.Single(cmds.OfType<DrawLineCommand>());
        Assert.Equal(0.5, line.StrokeWidth, 3); // sz=4 → 4/8 pt
        Assert.Equal(PdfColor.Black, line.Color);
        Assert.Equal(72.0, line.X1, 2);         // 默认页边距 1440 twips = 72pt
        Assert.Equal(595.3 - 72.0, line.X2, 1); // 版心右边界
        Assert.Equal(line.Y1, line.Y2, 3);      // 水平线

        var text = Assert.Single(cmds.OfType<DrawTextCommand>());
        Assert.True(line.Y1 < text.BaselineY,
            $"底边框线 y={line.Y1} 应在文字基线 y={text.BaselineY} 下方（PDF 左下原点坐标系）。");
    }

    [Fact]
    public void ParagraphTopBorder_DrawsColoredLineAboveText()
    {
        var cmds = Layout(
            "<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:color=\"FF0000\" w:sz=\"8\" w:space=\"2\"/>" +
            "</w:pBdr></w:pPr><w:r><w:t>上边框</w:t></w:r></w:p>");
        var line = Assert.Single(cmds.OfType<DrawLineCommand>());
        Assert.Equal(1.0, line.StrokeWidth, 3); // sz=8 → 1pt
        Assert.Equal(new PdfColor(255, 0, 0), line.Color);
        var text = Assert.Single(cmds.OfType<DrawTextCommand>());
        Assert.True(line.Y1 > text.BaselineY, "上边框线应位于文字基线上方。");
    }

    [Fact]
    public void ParagraphBorder_NoneValue_DrawsNoLine()
    {
        var cmds = Layout(
            "<w:p><w:pPr><w:pBdr><w:bottom w:val=\"none\"/></w:pBdr></w:pPr>" +
            "<w:r><w:t>无边框</w:t></w:r></w:p>");
        Assert.Empty(cmds.OfType<DrawLineCommand>());
    }
}

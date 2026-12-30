using Transtopdf.Core;
using Transtopdf.Docx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// DOCX 行距覆盖回归：段落显式 w:spacing@line="240"（单倍）必须覆盖 Normal 样式的 1.5 倍行距。
/// 回归背景：表格单元格显式单倍行距被样式 1.5 倍覆盖后行高膨胀（15.6pt → 23.4pt），
/// 真实样本因此多出空白页（节尾空段落被挤出）与整表跨页（扩展表最后一行溢出）。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxLineSpacingOverrideTests
{
    /// <summary>Normal 样式显式 1.5 倍行距（line=360/240），模拟中文 Word 文档的常见默认段样。</summary>
    private const string Normal15StylesXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
        "<w:name w:val=\"Normal\"/>" +
        "<w:pPr><w:spacing w:line=\"360\" w:lineRule=\"auto\"/></w:pPr>" +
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

    private const string DocGridProps = "<w:docGrid w:type=\"lines\" w:linePitch=\"312\"/>";

    private static IReadOnlyList<PdfPage> Layout(string body, string? sectionPropsXml = null)
    {
        using var docx = RawDocx.Build(body, stylesXml: Normal15StylesXml,
            sectionPropsXml: sectionPropsXml);
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        return new LayoutEngine(model, options, fonts).Layout();
    }

    private static string CellParagraph(string text, string? spacingXml)
        => "<w:p>" + (spacingXml is null ? "" : "<w:pPr>" + spacingXml + "</w:pPr>") +
           "<w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static string SingleRowTable(string cellParagraph)
        => "<w:tbl><w:tblPr>" + TableBorders + "</w:tblPr>" +
           "<w:tr><w:tc>" + cellParagraph + "</w:tc></w:tr></w:tbl>";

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

    [Fact]
    public void TableCell_ExplicitSingleSpacing_OverridesNormalOnePointFive()
    {
        // linePitch = 312 twips = 15.6pt；单倍行高应吸附到 1 格 15.6pt，加上 0.5pt 行边框厚度
        var pages = Layout(SingleRowTable(
            CellParagraph("甲", "<w:spacing w:line=\"240\" w:lineRule=\"auto\"/>")), DocGridProps);
        Assert.Equal(15.6 + 0.5, RowHeight(pages[0]), 1);
    }

    [Fact]
    public void TableCell_NoExplicitSpacing_InheritsNormalOnePointFive()
    {
        // 未声明行距时仍继承 Normal 的 1.5 倍：1.5 × 15.6 = 23.4，加上 0.5pt 行边框厚度
        var pages = Layout(SingleRowTable(CellParagraph("甲", null)), DocGridProps);
        Assert.Equal(23.4 + 0.5, RowHeight(pages[0]), 1);
    }

    [Fact]
    public void SectionEndEmptyParagraph_AfterFitTable_DoesNotCreateBlankPage()
    {
        // 41 行单倍行距表格 = 41 × 16.1 = 660.1pt，加表格后 4pt 与节尾空段落 23.4pt 仍在一页内；
        // 若单倍行距被样式 1.5 倍覆盖，表格会跨页并把节尾空段落挤成空白页。
        var rows = string.Concat(Enumerable.Repeat(
            "<w:tr><w:tc>" +
            CellParagraph("甲", "<w:spacing w:line=\"240\" w:lineRule=\"auto\"/>") +
            "</w:tc></w:tr>", 41));
        string body =
            "<w:tbl><w:tblPr>" + TableBorders + "</w:tblPr>" + rows + "</w:tbl>" +
            "<w:p><w:pPr><w:sectPr>" +
            "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" " +
            "w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
            DocGridProps +
            "</w:sectPr></w:pPr></w:p>" +
            "<w:p><w:r><w:t>第二节</w:t></w:r></w:p>";

        var pages = Layout(body, DocGridProps);
        Assert.Equal(2, pages.Count);
        Assert.Contains(pages[0].Commands.OfType<DrawTextCommand>(), c => c.Text.Contains("甲"));
        Assert.DoesNotContain(pages[0].Commands.OfType<DrawTextCommand>(), c => c.Text.Contains("第二节"));
        Assert.Contains(pages[1].Commands.OfType<DrawTextCommand>(), c => c.Text.Contains("第二节"));
    }
}

using System.Text;
using Transtopdf.Core;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class OdsConverterTests
{
    private readonly ITestOutputHelper _output;
    public OdsConverterTests(ITestOutputHelper output) => _output = output;

    private static byte[] Convert(string spreadsheetXml, string? stylesXml = null)
    {
        using var ods = RawOdf.Build("application/vnd.oasis.opendocument.spreadsheet",
            RawOdf.WrapContent(spreadsheetXml), stylesXml);
        using var pdf = new MemoryStream();
        OdsConverter.Convert(ods, pdf);
        return pdf.ToArray();
    }

    [Fact]
    public void Ods_RepeatedCellsAndValueTypes_RenderFormattedText()
    {
        const string sheet =
            "<office:spreadsheet><table:table table:name=\"Sheet1\">" +
            "<table:table-column table:number-columns-repeated=\"4\"/>" +
            "<table:table-row><table:table-cell><text:p>名称</text:p></table:table-cell>" +
            "<table:table-cell><text:p>金额</text:p></table:table-cell>" +
            "<table:table-cell><text:p>占比</text:p></table:table-cell>" +
            "<table:table-cell><text:p>日期</text:p></table:table-cell></table:table-row>" +
            "<table:table-row><table:table-cell><text:p>项目A</text:p></table:table-cell>" +
            "<table:table-cell office:value-type=\"float\" office:value=\"1234.5\"/>" +
            "<table:table-cell office:value-type=\"percentage\" office:value=\"0.256\"/>" +
            "<table:table-cell office:value-type=\"date\" office:date-value=\"2026-12-30\"/></table:table-row>" +
            "<table:table-row table:number-rows-repeated=\"2\">" +
            "<table:table-cell table:number-columns-repeated=\"4\"><text:p>重复行</text:p></table:table-cell>" +
            "</table:table-row></table:table></office:spreadsheet>";
        byte[] bytes = Convert(sheet);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
        Assert.Contains("项目A", text);
        Assert.Contains("1234.5", text);
        Assert.Contains("25.6%", text);
        Assert.Contains("2026-12-30", text);
        // 2 行 × 4 列重复单元格 = 8 个「重复行」
        Assert.Equal(8, text.Split("重复行", StringSplitOptions.None).Length - 1);
        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        Assert.True(fontRaw > 0 && fontRaw < 300_000, $"字体流应子集化，实际 {fontRaw} B");
    }

    [Fact]
    public void Ods_MergedCellsAndStyles_Render()
    {
        const string sheet =
            "<office:spreadsheet><table:table table:name=\"Merged\">" +
            "<table:table-column table:number-columns-repeated=\"3\"/>" +
            "<table:table-row>" +
            "<table:table-cell table:number-columns-spanned=\"2\" table:style-name=\"ce1\">" +
            "<text:p>合并标题</text:p></table:table-cell>" +
            "<table:covered-table-cell/>" +
            "<table:table-cell><text:p>右列</text:p></table:table-cell>" +
            "</table:table-row><table:table-row>" +
            "<table:table-cell><text:p>甲</text:p></table:table-cell>" +
            "<table:table-cell><text:p>乙</text:p></table:table-cell>" +
            "<table:table-cell><text:p>丙</text:p></table:table-cell></table:table-row>" +
            "</table:table></office:spreadsheet>";
        const string auto =
            "<style:style style:name=\"ce1\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:background-color=\"#DDEEFF\" fo:border=\"0.5pt solid #3366AA\"/>" +
            "<style:text-properties fo:font-weight=\"bold\"/></style:style>";
        byte[] bytes = Convert(sheet, RawOdf.WrapStyles(automaticStyles: RawOdf.A4PageLayout + auto));
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("合并标题", text);
        Assert.Contains("右列", text);
        Assert.DoesNotContain("合并标题合并标题", text);
        _output.WriteLine($"ODS 合并单元格：{bytes.Length} B");
    }

    [Fact]
    public void Ods_PrintRangeAndHiddenSheet_AreRespected()
    {
        const string sheet =
            "<office:spreadsheet>" +
            "<table:table table:name=\"Hidden\" table:print=\"false\">" +
            "<table:table-row><table:table-cell><text:p>不应出现</text:p></table:table-cell></table:table-row>" +
            "</table:table>" +
            "<table:table table:name=\"Visible\" table:print-ranges=\"$Visible.$A$1:$B$2\">" +
            "<table:table-row><table:table-cell><text:p>保留1</text:p></table:table-cell></table:table-row>" +
            "<table:table-row><table:table-cell><text:p>保留2</text:p></table:table-cell></table:table-row>" +
            "<table:table-row><table:table-cell><text:p>裁掉3</text:p></table:table-cell></table:table-row>" +
            "</table:table></office:spreadsheet>";
        byte[] bytes = Convert(sheet);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("保留1", text);
        Assert.Contains("保留2", text);
        Assert.DoesNotContain("不应出现", text);
        Assert.DoesNotContain("裁掉3", text);
    }

    [Fact]
    public void Ods_RepeatsHeaderRowsAcrossPages()
    {
        var sb = new StringBuilder("<office:spreadsheet><table:table table:name=\"Data\" table:header-rows=\"repeat\">" +
                                   "<table:table-column table:number-columns-repeated=\"2\"/>" +
                                   "<table:table-header-rows><table:table-row>" +
                                   "<table:table-cell><text:p>序号</text:p></table:table-cell>" +
                                   "<table:table-cell><text:p>描述</text:p></table:table-cell></table:table-row>" +
                                   "</table:table-header-rows>");
        for (int i = 1; i <= 70; i++)
            sb.Append($"<table:table-row><table:table-cell><text:p>{i}</text:p></table:table-cell>" +
                      $"<table:table-cell><text:p>明细行 {i}</text:p></table:table-cell></table:table-row>");
        sb.Append("</table:table></office:spreadsheet>");
        byte[] bytes = Convert(sb.ToString());
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.True(pages >= 2, $"70 行应跨页，实际 {pages} 页");
        Assert.True(text.Split("序号", StringSplitOptions.None).Length - 1 >= 2, "续页应重复表头");
    }

    [Fact]
    public void Ods_WrongMimeType_ThrowsConversionException()
    {
        using var ods = RawOdf.Build("application/vnd.oasis.opendocument.text",
            RawOdf.WrapContent("<office:spreadsheet/>"));
        using var pdf = new MemoryStream();
        Assert.Throws<ConversionException>(() => OdsConverter.Convert(ods, pdf));
    }

    [Fact]
    public async Task Ods_FileAndAsyncOverloadsWork()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-ods-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            string odsPath = Path.Combine(dir, "in.ods");
            string pdf1 = Path.Combine(dir, "out1.pdf");
            string pdf2 = Path.Combine(dir, "out2.pdf");
            const string sheet = "<office:spreadsheet><table:table table:name=\"S\">" +
                                 "<table:table-row><table:table-cell><text:p>文件重载</text:p>" +
                                 "</table:table-cell></table:table-row></table:table></office:spreadsheet>";
            using (var ms = RawOdf.Build("application/vnd.oasis.opendocument.spreadsheet", RawOdf.WrapContent(sheet)))
            using (var fs = File.Create(odsPath))
                ms.CopyTo(fs);
            OdsConverter.Convert(odsPath, pdf1);
            await using (var input = File.OpenRead(odsPath))
            await using (var output = File.Create(pdf2))
                await OdsConverter.ConvertAsync(input, output);
            Assert.Contains("文件重载",
                PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(await File.ReadAllBytesAsync(pdf1), out _)));
            Assert.StartsWith("%PDF-", Encoding.Latin1.GetString(await File.ReadAllBytesAsync(pdf2)));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}

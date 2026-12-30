using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;
using Transtopdf.Tabular;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class CsvConverterTests
{
    private readonly ITestOutputHelper _output;
    public CsvConverterTests(ITestOutputHelper output) => _output = output;

    private static byte[] ConvertCsv(string content, ConversionOptions? options = null)
    {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(content));
        using var pdf = new MemoryStream();
        CsvConverter.Convert(input, pdf, options);
        return pdf.ToArray();
    }

    private static byte[] ConvertTsv(string content, ConversionOptions? options = null)
    {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(content));
        using var pdf = new MemoryStream();
        TsvConverter.Convert(input, pdf, options);
        return pdf.ToArray();
    }

    [Fact]
    public void Csv_Rfc4180_QuotesCommaNewlineAndEscapedQuotes()
    {
        const string csv = "姓名,备注,数值\r\n" +
                           "张三,\"含逗号,与\"\"引号\"\"\",100\r\n" +
                           "李四,\"第一行\n第二行\",200\r\n";
        byte[] bytes = ConvertCsv(csv);
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages);
        Assert.Equal(1, pages);
        string compact = PdfiumHelper.RemoveWhitespace(text);
        Assert.Contains("姓名", compact);
        Assert.Contains("张三", compact);
        Assert.Contains("含逗号,与\"引号\"", compact);
        Assert.Contains("第一行", compact);
        Assert.Contains("第二行", compact);
        Assert.Contains("200", compact);
        _output.WriteLine($"CSV RFC4180: {pages} 页, {bytes.Length} B");
    }

    [Fact]
    public void Tsv_DoesNotTreatQuotesAsDelimiters()
    {
        const string tsv = "标题A\t标题B\n\"带引号\"\t第二列\n";
        byte[] bytes = ConvertTsv(tsv);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
        Assert.Contains("标题A", text);
        Assert.Contains("\"带引号\"", text);
        Assert.Contains("第二列", text);
    }

    [Fact]
    public void Csv_ParseText_KeepsEmptyFieldsAndDropsTrailingBlankLine()
    {
        var warnings = new WarningSink();
        var doc = TabularParser.ParseText("a,,c\n,,\n", ',', "UTF-8", warnings);
        Assert.Equal(2, doc.Rows.Count);
        Assert.Equal(3, doc.Rows[0].Cells.Count);
        Assert.Equal(string.Empty, doc.Rows[0].Cells[1].Text);
        Assert.All(doc.Rows[1].Cells, c => Assert.Equal(string.Empty, c.Text));
    }

    [Fact]
    public void Csv_EmptyInput_OutputsOneBlankPage()
    {
        byte[] bytes = ConvertCsv(string.Empty);
        Assert.Equal(string.Empty, PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
        Assert.True(PdfiumHelper.ExtractFontStreamLengths(bytes).Sum() < 200_000);
    }

    [Fact]
    public void Csv_Gb18030AndBom_DetectedCorrectly()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        byte[] gb = Encoding.GetEncoding("GB18030").GetBytes("列1,列2\n中文,内容\n");
        var warnings = new WarningSink();
        var doc = TabularParser.Parse(new MemoryStream(gb), ',', warnings);
        Assert.Equal("GB18030", doc.EncodingName);
        Assert.Equal("中文", doc.Rows[1].Cells[0].Text);

        byte[] bom = Encoding.UTF8.GetPreamble().Concat(Encoding.UTF8.GetBytes("A,B\n1,2")).ToArray();
        var doc2 = TabularParser.Parse(new MemoryStream(bom), ',', new WarningSink());
        Assert.Equal("A", doc2.Rows[0].Cells[0].Text);
        Assert.Equal("2", doc2.Rows[1].Cells[1].Text);
    }

    [Fact]
    public void Csv_RepeatsHeaderOnEveryPage()
    {
        var sb = new StringBuilder("编号,内容\n");
        for (int i = 1; i <= 80; i++) sb.Append($"{i},第{i}条记录内容\n");
        byte[] bytes = ConvertCsv(sb.ToString());
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages);
        Assert.True(pages >= 2, $"80 行应跨页，实际 {pages} 页");
        int headerCount = PdfiumHelper.RemoveWhitespace(text).Split("编号", StringSplitOptions.None).Length - 1;
        Assert.True(headerCount >= 2, $"续页应重复表头，实际出现 {headerCount} 次");
        Assert.Contains("第80条记录内容", PdfiumHelper.RemoveWhitespace(text));
    }

    [Fact]
    public void Csv_LongTokenWrapsWithoutOverflowingPage()
    {
        string url = "https://example.com/" + new string('a', 600);
        byte[] bytes = ConvertCsv("链接,说明\n" + url + ",长链接自动拆行\n");
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Contains("https://example.com/", text);
        Assert.Contains(new string('a', 60), text);
        var sizes = PdfiumHelper.RenderPagesRgb(bytes, 72);
        Assert.Equal((int)TabularLayoutEngine.PageWidth, sizes[0].Width);
    }

    [Fact]
    public async Task Converters_FileAndAsyncOverloadsWork()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-csv-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            string csv = Path.Combine(dir, "in.csv");
            string pdf1 = Path.Combine(dir, "out1.pdf");
            string pdf2 = Path.Combine(dir, "out2.pdf");
            await File.WriteAllTextAsync(csv, "A,B\n1,2\n", Encoding.UTF8);
            CsvConverter.Convert(csv, pdf1);
            using (var tsvInput = "A\tB\n1\t2\n".ToUtf8Stream())
            using (var tsvOutput = File.Create(pdf2))
                await TsvConverter.ConvertAsync(tsvInput, tsvOutput);
            Assert.StartsWith("%PDF-", Encoding.Latin1.GetString(await File.ReadAllBytesAsync(pdf1)));
            Assert.StartsWith("%PDF-", Encoding.Latin1.GetString(await File.ReadAllBytesAsync(pdf2)));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Csv_ExceedingColumnLimit_ThrowsConversionException()
    {
        string line = string.Join(",", Enumerable.Repeat("x", TabularParser.MaxColumns + 1));
        Assert.Throws<ConversionException>(() => ConvertCsv(line));
    }

    [Fact]
    public void Csv_EmbeddedFontSubsetIsSmall()
    {
        var chars = new StringBuilder("标题,内容\n");
        for (int i = 0; i < 120; i++) chars.Append($"项目{i},这是中文测试内容第{i}行\n");
        byte[] bytes = ConvertCsv(chars.ToString());
        int raw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        Assert.True(raw > 0, "应嵌入子集字体");
        Assert.True(raw < 300_000, $"字体流总量应远小于整字体，实际 {raw} B");
    }
}

internal static class TestStreamExtensions
{
    public static MemoryStream ToUtf8Stream(this string text) => new(Encoding.UTF8.GetBytes(text));
}

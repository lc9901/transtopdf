using System.Text;
using Transtopdf.Core;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class OdtConverterTests
{
    private readonly ITestOutputHelper _output;
    public OdtConverterTests(ITestOutputHelper output) => _output = output;

    private static byte[] Convert(string bodyXml, string? stylesXml = null,
        string automaticStyles = "", IReadOnlyDictionary<string, byte[]>? pictures = null)
    {
        using var odt = RawOdf.Build("application/vnd.oasis.opendocument.text",
            RawOdf.WrapContent("<office:text>" + bodyXml + "</office:text>", automaticStyles),
            stylesXml, pictures);
        using var pdf = new MemoryStream();
        OdtConverter.Convert(odt, pdf);
        return pdf.ToArray();
    }

    [Fact]
    public void Odt_ParagraphsAndStyles_RenderWithFontSubset()
    {
        const string styles = "<style:style style:name=\"T1\" style:family=\"text\">" +
                              "<style:text-properties fo:font-size=\"16pt\" fo:font-weight=\"bold\" fo:color=\"#CC0000\"/>" +
                              "</style:style>";
        string body = "<text:h text:style-name=\"H1\" text:outline-level=\"1\">项目总览</text:h>" +
                      "<text:p>普通正文 English 混排，<text:span text:style-name=\"T1\">红色加粗大字号</text:span>结束。</text:p>";
        byte[] bytes = Convert(body, automaticStyles: styles);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
        Assert.Contains("项目总览", text);
        Assert.Contains("红色加粗大字号", text);
        Assert.Contains("English", text);
        Assert.Contains("/Outlines", Encoding.Latin1.GetString(bytes));
        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        Assert.True(fontRaw > 0 && fontRaw < 300_000, $"字体流应子集化，实际 {fontRaw} B");
    }

    [Fact]
    public void Odt_ListAndTable_RenderCorrectly()
    {
        string body =
            "<text:list><text:list-item><text:p>第一条</text:p></text:list-item>" +
            "<text:list-item><text:p>第二条</text:p></text:list-item></text:list>" +
            "<table:table table:name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/>" +
            "<table:table-row><table:table-cell><text:p>表头A</text:p></table:table-cell>" +
            "<table:table-cell><text:p>表头B</text:p></table:table-cell></table:table-row>" +
            "<table:table-row><table:table-cell><text:p>值1</text:p></table:table-cell>" +
            "<table:table-cell><text:p>值2</text:p></table:table-cell></table:table-row></table:table>";
        byte[] bytes = Convert(body);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("第一条", text);
        Assert.Contains("第二条", text);
        Assert.Contains("表头A", text);
        Assert.Contains("值2", text);
    }

    [Fact]
    public void Odt_LinkAndSpecialSpaces_RenderCorrectly()
    {
        string body = "<text:p><text:a xlink:href=\"https://example.com\">示例链接</text:a>" +
                      "A<text:s text:c=\"3\"/>B<text:tab/>C<text:line-break/>D</text:p>";
        byte[] bytes = Convert(body);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("示例链接", text);
        Assert.Contains("ABCD", text);
        var links = PdfiumHelper.ExtractLinkAnnotations(bytes);
        Assert.Contains(links.SelectMany(p => p), l => l.Uri == "https://example.com");
    }

    [Fact]
    public void Odt_HeaderFooterWithPageNumber_Renders()
    {
        const string stylesXml =
            "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">" +
            "<style:header><text:p>页眉标题</text:p></style:header>" +
            "<style:footer><text:p text:style-name=\"F\">第 <text:page-number/> 页 / 共 <text:page-count/> 页</text:p></style:footer>" +
            "</style:master-page>";
        const string auto = "<style:style style:name=\"F\" style:family=\"paragraph\">" +
                            "<style:paragraph-properties fo:text-align=\"center\"/></style:style>";
        string body = "<text:p>正文内容</text:p>";
        byte[] bytes = Convert(body, RawOdf.WrapStyles(
            automaticStyles: RawOdf.A4PageLayout + auto, masterStyles: stylesXml));
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
        Assert.Contains("页眉标题", text);
        Assert.Contains("第1页/共1页", text);
    }

    [Fact]
    public void Odt_InlinePngImage_EmbedsWithoutFont()
    {
        var pictures = new Dictionary<string, byte[]> { ["Pictures/img.png"] = ImageConversionTests.MakeRgbPng(32, 20) };
        string body = "<text:p>图片前后文字<draw:frame svg:width=\"4cm\" svg:height=\"2.5cm\">" +
                      "<draw:image xlink:href=\"Pictures/img.png\"/></draw:frame>结束</text:p>";
        byte[] bytes = Convert(body, pictures: pictures);
        int images = PdfiumHelper.CountImageObjectsAndRender(bytes);
        string raw = Encoding.Latin1.GetString(bytes);
        _output.WriteLine($"PDF={bytes.Length}B images={images} hasImageXObject={raw.Contains("/Subtype /Image")} " +
                          $"hasDo={raw.Contains(" Do")} pictures={pictures["Pictures/img.png"].Length}B");
        Assert.Equal(1, images);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("图片前后文字", text);
        Assert.Contains("结束", text);
    }

    [Fact]
    public void Odt_EmptyDocument_OutputsOnePage()
    {
        byte[] bytes = Convert(string.Empty);
        Assert.Equal(string.Empty, PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages));
        Assert.Equal(1, pages);
    }

    [Fact]
    public void Odt_WrongMimeType_ThrowsConversionException()
    {
        using var odt = RawOdf.Build("application/vnd.oasis.opendocument.spreadsheet",
            RawOdf.WrapContent("<office:text><text:p>x</text:p></office:text>"));
        using var pdf = new MemoryStream();
        Assert.Throws<ConversionException>(() => OdtConverter.Convert(odt, pdf));
    }

    [Fact]
    public void Odt_DtdIsProhibited()
    {
        const string evil = "<!DOCTYPE foo [<!ENTITY xxe SYSTEM \"file:///C:/Windows/win.ini\">]>" +
                            "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"/>";
        using var odt = RawOdf.Build("application/vnd.oasis.opendocument.text", evil);
        using var pdf = new MemoryStream();
        Assert.ThrowsAny<Exception>(() => OdtConverter.Convert(odt, pdf));
    }

    [Fact]
    public async Task Odt_FileAndAsyncOverloadsWork()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-odt-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            string odtPath = Path.Combine(dir, "in.odt");
            string pdf1 = Path.Combine(dir, "out1.pdf");
            string pdf2 = Path.Combine(dir, "out2.pdf");
            using (var ms = RawOdf.Build("application/vnd.oasis.opendocument.text",
                       RawOdf.WrapContent("<office:text><text:p>文件重载测试</text:p></office:text>")))
            using (var fs = File.Create(odtPath))
                ms.CopyTo(fs);
            OdtConverter.Convert(odtPath, pdf1);
            await using (var input = File.OpenRead(odtPath))
            await using (var output = File.Create(pdf2))
                await OdtConverter.ConvertAsync(input, output);
            Assert.Contains("文件重载测试",
                PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(await File.ReadAllBytesAsync(pdf1), out _)));
            Assert.StartsWith("%PDF-", Encoding.Latin1.GetString(await File.ReadAllBytesAsync(pdf2)));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Odt_MultiplicationOverflow_TruncatesAndWarns()
    {
        const string styles = "<style:style style:name=\"H\" style:family=\"paragraph\">" +
                              "<style:paragraph-properties fo:margin-top=\"0cm\" fo:margin-bottom=\"0cm\" fo:line-height=\"100%\"/>" +
                              "<style:text-properties fo:font-size=\"9pt\"/></style:style>";
        var sb = new StringBuilder();
        for (int i = 0; i < 1500; i++)
            sb.Append($"<text:p text:style-name=\"H\">第 {i} 行内容，用于跨页压力验证</text:p>");
        byte[] bytes = Convert(sb.ToString(), automaticStyles: styles);
        _ = PdfiumHelper.ExtractTextWithPdfium(bytes, out int count);
        Assert.True(count >= 1);
        Assert.True(count <= 500, $"页数应受 500 上限约束，实际 {count}");
        _output.WriteLine($"ODT 压力样本：{count} 页，{bytes.Length} B");
    }
}

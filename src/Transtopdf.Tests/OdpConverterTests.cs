using System.Text;
using Transtopdf.Core;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class OdpConverterTests
{
    private readonly ITestOutputHelper _output;
    public OdpConverterTests(ITestOutputHelper output) => _output = output;

    private static byte[] Convert(string presentationXml, string? stylesXml = null,
        IReadOnlyDictionary<string, byte[]>? pictures = null)
    {
        using var odp = RawOdf.Build("application/vnd.oasis.opendocument.presentation",
            RawOdf.WrapContent(presentationXml), stylesXml, pictures);
        using var pdf = new MemoryStream();
        OdpConverter.Convert(odp, pdf);
        return pdf.ToArray();
    }

    [Fact]
    public void Odp_TwoSlides_CustomPageSizeAndText()
    {
        const string styles = "<style:page-layout style:name=\"pm1\">" +
                              "<style:page-layout-properties fo:page-width=\"28cm\" fo:page-height=\"21cm\"/>" +
                              "</style:page-layout>" +
                              "<style:style style:name=\"dp1\" style:family=\"drawing-page\">" +
                              "<style:drawing-page-properties draw:fill=\"solid\" draw:fill-color=\"#F5F8FF\"/></style:style>" +
                              "<style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\" draw:style-name=\"dp1\"/>";
        const string body =
            "<office:presentation>" +
            "<draw:page draw:name=\"slide1\"><draw:frame svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"20cm\" svg:height=\"3cm\">" +
            "<draw:text-box><text:p>第一页标题</text:p></draw:text-box></draw:frame></draw:page>" +
            "<draw:page draw:name=\"slide2\"><draw:frame svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"20cm\" svg:height=\"3cm\">" +
            "<draw:text-box><text:p>第二页内容 English</text:p></draw:text-box></draw:frame></draw:page>" +
            "</office:presentation>";
        byte[] bytes = Convert(body, RawOdf.WrapStyles(automaticStyles: styles));
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages);
        Assert.Equal(2, pages);
        var sizes = PdfiumHelper.RenderPagesRgb(bytes, 72);
        Assert.Equal((int)Math.Round(Odf.OdfPageLayout.DefaultSlide.Width), sizes[0].Width);
        Assert.Equal((int)Math.Round(Odf.OdfPageLayout.DefaultSlide.Height), sizes[0].Height);
        Assert.Contains("第一页标题", PdfiumHelper.RemoveWhitespace(text));
        Assert.Contains("第二页内容", PdfiumHelper.RemoveWhitespace(text));
        _output.WriteLine($"ODP 两页：{bytes.Length} B，页面 {sizes[0].Width}x{sizes[0].Height}");
    }

    [Fact]
    public void Odp_ImageAndShapeAndHiddenSlide()
    {
        var pictures = new Dictionary<string, byte[]> { ["Pictures/p.png"] = ImageConversionTests.MakeRgbPng(40, 24) };
        const string body =
            "<office:presentation>" +
            "<draw:page draw:name=\"s1\">" +
            "<draw:rect svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"10cm\" svg:height=\"2cm\" draw:style-name=\"gr1\">" +
            "<text:p>矩形内的文字</text:p></draw:rect>" +
            "<draw:frame svg:x=\"2cm\" svg:y=\"5cm\" svg:width=\"8cm\" svg:height=\"4cm\">" +
            "<draw:image xlink:href=\"Pictures/p.png\"/></draw:frame>" +
            "</draw:page>" +
            "<draw:page draw:name=\"hidden\" presentation:visibility=\"hidden\">" +
            "<draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"8cm\" svg:height=\"2cm\">" +
            "<draw:text-box><text:p>隐藏内容</text:p></draw:text-box></draw:frame></draw:page>" +
            "</office:presentation>";
        const string auto = "<style:style style:name=\"gr1\" style:family=\"graphic\">" +
                            "<style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#DDEEFF\" " +
                            "svg:stroke-color=\"#335577\" svg:stroke-width=\"0.5pt\"/></style:style>";
        byte[] bytes = Convert(body, RawOdf.WrapStyles(automaticStyles: auto), pictures);
        _ = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pages);
        Assert.Equal(1, pages);
        string text = PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(bytes, out _));
        Assert.Contains("矩形内的文字", text);
        Assert.DoesNotContain("隐藏内容", text);
        Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(bytes));
    }

    [Fact]
    public void Odp_Hyperlink_WritesLinkAnnotation()
    {
        const string body =
            "<office:presentation><draw:page draw:name=\"s1\">" +
            "<draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"15cm\" svg:height=\"2cm\">" +
            "<draw:text-box><text:p><text:a xlink:href=\"https://example.com\">参考站点</text:a></text:p>" +
            "</draw:text-box></draw:frame></draw:page></office:presentation>";
        byte[] bytes = Convert(body);
        var links = PdfiumHelper.ExtractLinkAnnotations(bytes);
        Assert.Contains(links.SelectMany(p => p), l => l.Uri == "https://example.com");
    }

    [Fact]
    public void Odp_DrawingPageAndGraphicStyles_AreResolved()
    {
        using var stream = VisualSamples.BuildOdp("O3");
        var warnings = new Transtopdf.PlainText.WarningSink();
        var pkg = Transtopdf.Odf.OdfPackage.Open(stream, Transtopdf.Odf.OdfPipeline.MimePresentation,
            new ConversionOptions(), warnings);
        var doc = Transtopdf.Odf.OdpParser.Parse(pkg);
        Assert.Equal(new PdfColor(244, 247, 252), doc.Slides[0].Background);
        Assert.Equal(new PdfColor(31, 56, 100), doc.Slides[0].Frames[0].Style.Background);
        Assert.Equal(new PdfColor(255, 255, 255), doc.Slides[0].Frames[1].Style.Background);
    }

    [Fact]
    public void Odp_WrongMimeType_ThrowsConversionException()
    {
        using var odp = RawOdf.Build("application/vnd.oasis.opendocument.text",
            RawOdf.WrapContent("<office:presentation/>"));
        using var pdf = new MemoryStream();
        Assert.Throws<ConversionException>(() => OdpConverter.Convert(odp, pdf));
    }

    [Fact]
    public async Task Odp_FileAndAsyncOverloadsWork()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-odp-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            string odpPath = Path.Combine(dir, "in.odp");
            string pdf1 = Path.Combine(dir, "out1.pdf");
            string pdf2 = Path.Combine(dir, "out2.pdf");
            const string body =
                "<office:presentation><draw:page draw:name=\"s1\">" +
                "<draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"10cm\" svg:height=\"2cm\">" +
                "<draw:text-box><text:p>演示文件重载</text:p></draw:text-box></draw:frame></draw:page></office:presentation>";
            using (var ms = RawOdf.Build("application/vnd.oasis.opendocument.presentation", RawOdf.WrapContent(body)))
            using (var fs = File.Create(odpPath))
                ms.CopyTo(fs);
            OdpConverter.Convert(odpPath, pdf1);
            await using (var input = File.OpenRead(odpPath))
            await using (var output = File.Create(pdf2))
                await OdpConverter.ConvertAsync(input, output);
            Assert.Contains("演示文件重载",
                PdfiumHelper.RemoveWhitespace(PdfiumHelper.ExtractTextWithPdfium(await File.ReadAllBytesAsync(pdf1), out _)));
            Assert.StartsWith("%PDF-", Encoding.Latin1.GetString(await File.ReadAllBytesAsync(pdf2)));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}

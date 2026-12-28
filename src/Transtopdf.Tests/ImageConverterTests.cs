using Transtopdf.Core;
using Transtopdf.Image;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 5 图片（JPEG/PNG）转 PDF 测试：A4 自适应页面与等比缩放居中、多图合并页序、
/// PDFium 可打开并渲染、不支持的格式按 ImageFallback 策略处理、页数上限与异步/路径重载。
/// </summary>
[Collection("Pdfium")]
public sealed class ImageConverterTests
{
    private static List<PdfPage> Layout(params byte[][] images)
        => ImageLayoutEngine.Layout(images, new ConversionOptions(), new WarningSink()).ToList();

    [Fact]
    public void Layout_LandscapePng_UsesLandscapeA4AndFitsToPage()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(16, 10);
        PdfPage page = Assert.Single(Layout(png));

        Assert.Equal(ImageLayoutEngine.A4Height, page.Width, 2);
        Assert.Equal(ImageLayoutEngine.A4Width, page.Height, 2);

        var image = Assert.Single(page.Commands.OfType<DrawImageCommand>());
        Assert.Equal(PdfImageFormat.Png, image.Image.Format);
        Assert.Equal(16, image.Image.PixelWidth);
        Assert.Equal(10, image.Image.PixelHeight);
        // 等比贴合页宽：宽=页宽，高按比例，垂直居中
        Assert.Equal(841.89, image.Width, 2);
        Assert.Equal(841.89 * 10 / 16, image.Height, 2);
        Assert.Equal(0, image.X, 2);
        Assert.Equal((595.28 - image.Height) / 2, image.Y, 2);
    }

    [Fact]
    public void Layout_PortraitPng_UsesPortraitA4AndCentersHorizontally()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(12, 20);
        PdfPage page = Assert.Single(Layout(png));

        Assert.Equal(ImageLayoutEngine.A4Width, page.Width, 2);
        Assert.Equal(ImageLayoutEngine.A4Height, page.Height, 2);

        var image = Assert.Single(page.Commands.OfType<DrawImageCommand>());
        Assert.Equal(ImageLayoutEngine.A4Height, image.Height, 2);
        Assert.Equal(841.89 * 12 / 20, image.Width, 2);
        Assert.Equal((595.28 - image.Width) / 2, image.X, 2);
        Assert.Equal(0, image.Y, 2);
    }

    [Fact]
    public void Convert_MultipleImages_MergedIntoOnePdfInOrderAndPdfiumRenders()
    {
        byte[] png1 = ImageConversionTests.MakeRgbPng(16, 10);
        byte[] jpeg = ImageConversionTests.MakeMinimalJpeg();
        byte[] png2 = ImageConversionTests.MakeRgbPng(12, 20);

        using var pdf = new MemoryStream();
        ImageConverter.Convert(new[] { png1, jpeg, png2 }, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(3, pageCount);
        Assert.Equal(string.Empty, text.Trim());
        Assert.Equal(3, PdfiumHelper.CountImageObjectsAndRender(bytes));
    }

    [Fact]
    public void Convert_SingleStream_AndAsync_ProduceReadablePdf()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(16, 10);
        using (var input = new MemoryStream(png))
        using (var pdf = new MemoryStream())
        {
            ImageConverter.Convert(input, pdf);
            PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
            Assert.Equal(1, pageCount);
        }

        using (var input = new MemoryStream(png))
        using (var pdf = new MemoryStream())
        {
            ImageConverter.ConvertAsync(input, pdf).GetAwaiter().GetResult();
            Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(pdf.ToArray()));
        }
    }

    [Fact]
    public void Convert_PathOverloads_MergeFilesAndCleanUp()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-img-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            string pngPath = Path.Combine(dir, "a.png");
            string jpgPath = Path.Combine(dir, "b.jpg");
            File.WriteAllBytes(pngPath, ImageConversionTests.MakeRgbPng(16, 10));
            File.WriteAllBytes(jpgPath, ImageConversionTests.MakeMinimalJpeg());

            string singleOut = Path.Combine(dir, "single.pdf");
            ImageConverter.Convert(pngPath, singleOut);
            byte[] single = File.ReadAllBytes(singleOut);
            PdfiumHelper.ExtractTextWithPdfium(single, out int singlePages);
            Assert.Equal(1, singlePages);

            string mergedOut = Path.Combine(dir, "merged.pdf");
            ImageConverter.Convert(new[] { pngPath, jpgPath }, mergedOut);
            byte[] merged = File.ReadAllBytes(mergedOut);
            PdfiumHelper.ExtractTextWithPdfium(merged, out int mergedPages);
            Assert.Equal(2, mergedPages);
            Assert.Equal(2, PdfiumHelper.CountImageObjectsAndRender(merged));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Layout_UnsupportedFormat_SkippedWithWarning_AndThrowPolicyThrows()
    {
        // 非 JPEG/PNG 字节（BMP 头）
        byte[] bmp = { 0x42, 0x4D, 0x36, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 };
        byte[] png = ImageConversionTests.MakeRgbPng(8, 8);

        var warnings = new WarningSink();
        var pages = ImageLayoutEngine.Layout(new[] { bmp, png }, new ConversionOptions(), warnings);
        PdfPage page = Assert.Single(pages);
        Assert.Equal(8, page.Commands.OfType<DrawImageCommand>().Single().Image.PixelWidth);
        Assert.Contains(warnings.Items, w => w.Contains("第 1 张") && w.Contains("JPEG"));

        // 全部不可用：不输出空白 PDF，直接抛 ConversionException
        Assert.Throws<ConversionException>(() =>
            ImageLayoutEngine.Layout(new[] { bmp }, new ConversionOptions(), new WarningSink()));

        // Throw 策略：立即抛异常
        var throwOptions = new ConversionOptions { ImageFallback = ImageFallbackPolicy.Throw };
        Assert.Throws<ConversionException>(() =>
            ImageLayoutEngine.Layout(new[] { png, bmp }, throwOptions, new WarningSink()));
    }

    [Fact]
    public void Layout_PageCap_TruncatesWithWarning()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(4, 4);
        var images = new List<byte[]>();
        for (int i = 0; i < ImageLayoutEngine.MaxPages + 5; i++) images.Add(png);

        var warnings = new WarningSink();
        var pages = ImageLayoutEngine.Layout(images, new ConversionOptions(), warnings);
        Assert.Equal(ImageLayoutEngine.MaxPages, pages.Count);
        Assert.Contains(warnings.Items, w => w.Contains("500 页上限"));
    }

    [Fact]
    public void Input_OverSizeLimit_ThrowsConversionException()
    {
        // 上限 +1 字节的流（用重复的零字节模拟超大图片输入）
        using var huge = new MemoryStream(new byte[ImageInput.MaxImageBytes + 1]);
        Assert.Throws<ConversionException>(() => ImageInput.Read(huge));
    }
}

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class ImageCropTests
{
    private readonly PdfiumFixture _pdfium;
    public ImageCropTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void PdfWriter_CropLeftHalf_RendersOnlyRightHalf()
    {
        byte[] png = MakeLeftRedRightBluePng();
        var source = PdfImageSource.TryCreate(png)!;
        Assert.NotNull(source);

        // 不裁剪：左半为红、右半为蓝
        byte[] plain = PdfWriter.Write(new[]
        {
            new PdfPage(100, 100, new DrawCommand[]
            {
                new DrawImageCommand(0, 0, 100, 100, source),
            }),
        });
        var plainPage = PdfiumHelper.RenderPagesRgb(plain, 72)[0];
        var leftPlain = PixelAt(plainPage, 25, 50);
        var rightPlain = PixelAt(plainPage, 75, 50);
        Assert.True(leftPlain.R > 180 && leftPlain.B < 80, $"未裁剪左侧应偏红，实际 {leftPlain}。");
        Assert.True(rightPlain.B > 180 && rightPlain.R < 80, $"未裁剪右侧应偏蓝，实际 {rightPlain}。");

        // 裁掉左侧 50%：整幅只剩蓝色
        byte[] cropped = PdfWriter.Write(new[]
        {
            new PdfPage(100, 100, new DrawCommand[]
            {
                new DrawImageCommand(0, 0, 100, 100, source, new ImageCrop(0.5, 0, 0, 0)),
            }),
        });
        var croppedPage = PdfiumHelper.RenderPagesRgb(cropped, 72)[0];
        var leftCropped = PixelAt(croppedPage, 25, 50);
        var rightCropped = PixelAt(croppedPage, 75, 50);
        Assert.True(leftCropped.B > 180 && leftCropped.R < 80, $"裁剪后左侧应变为蓝色，实际 {leftCropped}。");
        Assert.True(rightCropped.B > 180 && rightCropped.R < 80, $"裁剪后右侧应保持蓝色，实际 {rightCropped}。");
    }

    [Fact]
    public void PdfWriter_CropTopHalf_KeepsBottomHalf()
    {
        // 上半绿色、下半白色；裁掉顶部 50% 后只应看到白色
        byte[] rgb = new byte[4 * 4 * 3];
        for (int y = 0; y < 4; y++)
        for (int x = 0; x < 4; x++)
        {
            int i = (y * 4 + x) * 3;
            bool top = y < 2;
            rgb[i] = (byte)(top ? 0 : 255);
            rgb[i + 1] = 255;
            rgb[i + 2] = (byte)(top ? 0 : 255);
        }
        var source = PdfImageSource.TryCreate(TestPng.EncodeRgb(4, 4, rgb))!;
        byte[] pdf = PdfWriter.Write(new[]
        {
            new PdfPage(100, 100, new DrawCommand[]
            {
                new DrawImageCommand(0, 0, 100, 100, source, new ImageCrop(0, 0.5, 0, 0)),
            }),
        });
        var page = PdfiumHelper.RenderPagesRgb(pdf, 72)[0];
        var center = PixelAt(page, 50, 50);
        Assert.True(center.R > 180 && center.G > 180 && center.B > 180, $"裁剪后应只显示下半白色区域，实际 {center}。");
    }

    [Fact]
    public void Convert_DrawingSrcRect_CropsInlineImage()
    {
        byte[] png = MakeLeftRedRightBluePng();
        using var docx = BuildDocxWithCroppedImage(png, leftCrop: 50000);

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        var pages = PdfiumHelper.RenderPagesRgb(bytes, 72);
        Assert.Single(pages);
        var page = pages[0];

        // 图片位于内容区左上角：x=72..172、y(top-down)=72..172；裁掉左半后整个图片区域应为蓝色
        var leftSample = PixelAt(page, 72 + 25, 72 + 50);
        var rightSample = PixelAt(page, 72 + 75, 72 + 50);
        Assert.True(leftSample.B > 180 && leftSample.R < 80, $"裁剪后图片左半应显示蓝色，实际 {leftSample}。");
        Assert.True(rightSample.B > 180 && rightSample.R < 80, $"裁剪后图片右半应保持蓝色，实际 {rightSample}。");

        // 裁剪通过裁剪路径实现：内容流压缩后无法直接检索，这里以像素结果为准，仅确认图像对象存在
        string raw = System.Text.Encoding.Latin1.GetString(bytes);
        Assert.Contains("/Subtype /Image", raw);
    }

    private static byte[] MakeLeftRedRightBluePng()
    {
        byte[] rgb = new byte[4 * 4 * 3];
        for (int y = 0; y < 4; y++)
        for (int x = 0; x < 4; x++)
        {
            int i = (y * 4 + x) * 3;
            bool left = x < 2;
            rgb[i] = (byte)(left ? 255 : 0);
            rgb[i + 1] = 0;
            rgb[i + 2] = (byte)(left ? 0 : 255);
        }
        return TestPng.EncodeRgb(4, 4, rgb);
    }

    private static (int R, int G, int B) PixelAt(PdfiumHelper.RenderedPage page, int x, int y)
    {
        int i = (y * page.Width + x) * 3;
        return (page.Rgb[i], page.Rgb[i + 1], page.Rgb[i + 2]);
    }

    private static MemoryStream BuildDocxWithCroppedImage(byte[] png, int leftCrop)
    {
        var stream = new MemoryStream();
        var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var main = package.AddMainDocumentPart();
        main.Document = new Document();
        var body = main.Document.AppendChild(new Body())!;

        var imagePart = main.AddImagePart(ImagePartType.Png);
        imagePart.FeedData(new MemoryStream(png));
        string rId = main.GetIdOfPart(imagePart);

        long cx = 100 * 12700;
        long cy = 100 * 12700;
        var srcRect = new A.SourceRectangle();
        if (leftCrop > 0)
            srcRect.SetAttribute(new OpenXmlAttribute("l", string.Empty, leftCrop.ToString()));

        var picture = new Pic.Picture(
            new Pic.NonVisualPictureProperties(
                new Pic.NonVisualDrawingProperties { Id = 1U, Name = "CroppedPicture" },
                new Pic.NonVisualPictureDrawingProperties()),
            new Pic.BlipFill(
                new A.Blip { Embed = rId },
                srcRect,
                new A.Stretch(new A.FillRectangle())),
            new Pic.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = 0, Y = 0 },
                    new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        var inline = new Wp.Inline(
            new Wp.Extent { Cx = cx, Cy = cy },
            new Wp.EffectExtent(),
            new Wp.DocProperties { Id = 1U, Name = "CroppedPicture" },
            new Wp.NonVisualGraphicFrameDrawingProperties(),
            new A.Graphic(new A.GraphicData(picture)
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }));

        body.AppendChild(new Paragraph(new Run(new Drawing(inline))));
        body.AppendChild(new SectionProperties(
            new PageSize { Width = 11906, Height = 16838 },
            new PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 }));
        main.Document.Save();
        package.Dispose();
        stream.Position = 0;
        return stream;
    }
}

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Transtopdf.Core;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Transtopdf.Tests;

/// <summary>wp:anchor 浮动定位与 VML 单位换算几何测试。</summary>
[Collection("Pdfium")]
public sealed class FloatingObjectTests
{
    private readonly PdfiumFixture _pdfium;
    public FloatingObjectTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void Convert_AnchoredImage_PositionsAbsolutelyAndDoesNotOccupyFlow()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(4, 4);
        using var docx = BuildDocx((main, body) =>
        {
            var part = main.AddImagePart(ImagePartType.Png);
            part.FeedData(new MemoryStream(png));
            string rId = main.GetIdOfPart(part);

            var paragraph = new Paragraph();
            paragraph.AppendChild(new Run(new Text("前文")));
            paragraph.AppendChild(new Run(new Drawing(BuildAnchoredPicture(rId, 72, 48, 72, 108))));
            paragraph.AppendChild(new Run(new Text("后文")));
            body.AppendChild(paragraph);
        });

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();
        Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(bytes));
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("前文", text);
        Assert.Contains("后文", text);

        // 命令级断言：图片按锚点 (72,108) 绝对定位；正文流不因图片插入空隙，前后文合并为一个文本指令
        using var docx2 = BuildDocx((main, body) =>
        {
            var part = main.AddImagePart(ImagePartType.Png);
            part.FeedData(new MemoryStream(png));
            string rId = main.GetIdOfPart(part);
            var paragraph = new Paragraph();
            paragraph.AppendChild(new Run(new Text("前文")));
            paragraph.AppendChild(new Run(new Drawing(BuildAnchoredPicture(rId, 72, 48, 72, 108))));
            paragraph.AppendChild(new Run(new Text("后文")));
            body.AppendChild(paragraph);
        });
        var page = LayoutSinglePage(docx2);
        var image = Assert.Single(page.Commands.OfType<DrawImageCommand>());
        Assert.Equal(72, image.X, 2);
        Assert.Equal(841.9 - (108 + 48), image.Y, 2);
        Assert.Equal(72, image.Width, 2);
        Assert.Equal(48, image.Height, 2);

        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var before = Assert.Single(texts, t => t.Text == "前文");
        var after = Assert.Single(texts, t => t.Text == "后文");
        Assert.Equal(72, before.X, 2);
        // 浮动图片不占正文流：后文紧跟在前文之后（约 2 个汉字宽 21pt），而不是被 72pt 图片挤到右侧
        Assert.InRange(after.X - before.X, 15, 30);
    }

    [Fact]
    public void Convert_VmlImageWithPtUnits_HonorsStyleWidthAndHeight()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(4, 4);
        using var docx = BuildDocx((main, body) =>
        {
            var part = main.AddImagePart(ImagePartType.Png);
            part.FeedData(new MemoryStream(png));
            string rId = main.GetIdOfPart(part);
            var imagedata = new DocumentFormat.OpenXml.Vml.ImageData();
            imagedata.SetAttribute(new OpenXmlAttribute(
                "r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", rId));
            var shape = new DocumentFormat.OpenXml.Vml.Shape(imagedata)
            {
                Style = "width:72pt;height:48pt",
            };
            body.AppendChild(new Paragraph(new Run(new Picture(shape))));
        });

        var page = LayoutSinglePage(docx);
        var image = Assert.Single(page.Commands.OfType<DrawImageCommand>());
        Assert.Equal(72, image.Width, 2);
        Assert.Equal(48, image.Height, 2);
    }

    private static MemoryStream BuildDocx(Action<MainDocumentPart, Body> populate)
    {
        var stream = new MemoryStream();
        var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var main = package.AddMainDocumentPart();
        main.Document = new Document();
        var body = main.Document.AppendChild(new Body())!;
        populate(main, body);
        body.AppendChild(new SectionProperties(
            new PageSize { Width = 11906, Height = 16838 },
            new PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 }));
        main.Document.Save();
        package.Dispose();
        stream.Position = 0;
        return stream;
    }

    private static PdfPage LayoutSinglePage(MemoryStream docx)
    {
        var options = new ConversionOptions();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        using var fonts = new FontResolver(options);
        var pages = new Transtopdf.Docx.LayoutEngine(model, options, fonts).Layout();
        return Assert.Single(pages);
    }

    private static Wp.Anchor BuildAnchoredPicture(string rId, long widthPt, long heightPt, double xPt, double yPt)
    {
        long cx = widthPt * 12700;
        long cy = heightPt * 12700;
        var picture = new Pic.Picture(
            new Pic.NonVisualPictureProperties(
                new Pic.NonVisualDrawingProperties { Id = 1U, Name = "FloatingPicture" },
                new Pic.NonVisualPictureDrawingProperties()),
            new Pic.BlipFill(
                new A.Blip { Embed = rId },
                new A.Stretch(new A.FillRectangle())),
            new Pic.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = 0, Y = 0 },
                    new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList())
                { Preset = A.ShapeTypeValues.Rectangle }));

        return new Wp.Anchor(
            new Wp.SimplePosition { X = 0L, Y = 0L },
            new Wp.HorizontalPosition(new Wp.PositionOffset((xPt * 12700).ToString("F0", System.Globalization.CultureInfo.InvariantCulture)))
            { RelativeFrom = Wp.HorizontalRelativePositionValues.Page },
            new Wp.VerticalPosition(new Wp.PositionOffset((yPt * 12700).ToString("F0", System.Globalization.CultureInfo.InvariantCulture)))
            { RelativeFrom = Wp.VerticalRelativePositionValues.Page },
            new Wp.Extent { Cx = cx, Cy = cy },
            new Wp.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
            new Wp.WrapNone(),
            new Wp.DocProperties { Id = 1U, Name = "FloatingPicture" },
            new Wp.NonVisualGraphicFrameDrawingProperties(),
            new A.Graphic(new A.GraphicData(picture)
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0U,
            DistanceFromBottom = 0U,
            DistanceFromLeft = 0U,
            DistanceFromRight = 0U,
            SimplePos = false,
            RelativeHeight = 1U,
            BehindDoc = false,
            Locked = false,
            LayoutInCell = true,
            AllowOverlap = true,
        };
    }
}

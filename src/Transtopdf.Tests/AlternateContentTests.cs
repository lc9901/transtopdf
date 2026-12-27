using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class AlternateContentTests
{
    private readonly PdfiumFixture _pdfium;
    public AlternateContentTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void Convert_RunLevelAlternateContent_RendersChoiceDrawingOnlyOnce()
    {
        // 典型 Word 输出：w:r 内 mc:AlternateContent，Choice 为 DrawingML，Fallback 为 VML 同一图片
        byte[] choicePng = ImageConversionTests.MakeRgbPng(4, 4);
        byte[] fallbackPng = ImageConversionTests.MakeRgbPng(6, 6);
        using var docx = BuildDocx((main, body) =>
        {
            var paragraph = new Paragraph();
            paragraph.AppendChild(new Run(new Text("正文开始")));

            string choiceRid = AddImage(main, choicePng);
            string fallbackRid = AddImage(main, fallbackPng);

            var run = new Run();
            run.AppendChild(new AlternateContent(
                new AlternateContentChoice(
                    BuildDrawing(choiceRid, 72, 48)) { Requires = "wps" },
                new AlternateContentFallback(
                    BuildVmlPicture(fallbackRid, 100, 60))));
            paragraph.AppendChild(run);
            paragraph.AppendChild(new Run(new Text("正文结束")));
            body.AppendChild(paragraph);
        });

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("正文开始", text);
        Assert.Contains("正文结束", text);

        Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(bytes));
        string raw = Encoding.Latin1.GetString(bytes);
        Assert.Contains("/Width 4 ", raw);  // Choice 图片被嵌入
        Assert.DoesNotContain("/Width 6 ", raw); // Fallback 图片不得重复渲染
    }

    [Fact]
    public void Convert_ParagraphLevelAlternateContent_DoesNotDuplicateText()
    {
        byte[] png = ImageConversionTests.MakeRgbPng(4, 4);
        using var docx = BuildDocx((main, body) =>
        {
            string rid = AddImage(main, png);
            var paragraph = new Paragraph();
            paragraph.AppendChild(new AlternateContent(
                new AlternateContentChoice(
                    new Run(new Text("选择分支")),
                    new Run(BuildDrawing(rid, 48, 48))) { Requires = "wps" },
                new AlternateContentFallback(
                    new Run(new Text("回退分支")),
                    new Run(BuildVmlPicture(rid, 48, 48)))));
            body.AppendChild(paragraph);
        });

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out _);
        Assert.Contains("选择分支", text);
        Assert.DoesNotContain("回退分支", text);
        Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(bytes));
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

    private static string AddImage(MainDocumentPart main, byte[] png)
    {
        var part = main.AddImagePart(ImagePartType.Png);
        part.FeedData(new MemoryStream(png));
        return main.GetIdOfPart(part);
    }

    private static Drawing BuildDrawing(string rId, long widthPt, long heightPt)
    {
        long cx = widthPt * 12700;
        long cy = heightPt * 12700;
        var picture = new Pic.Picture(
            new Pic.NonVisualPictureProperties(
                new Pic.NonVisualDrawingProperties { Id = 1U, Name = "ChoicePicture" },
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
        var inline = new Wp.Inline(
            new Wp.Extent { Cx = cx, Cy = cy },
            new Wp.EffectExtent(),
            new Wp.DocProperties { Id = 1U, Name = "ChoicePicture" },
            new Wp.NonVisualGraphicFrameDrawingProperties(),
            new A.Graphic(new A.GraphicData(picture)
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }));
        return new Drawing(inline);
    }

    private static Picture BuildVmlPicture(string rId, long widthPt, long heightPt)
    {
        var imagedata = new DocumentFormat.OpenXml.Vml.ImageData();
        imagedata.SetAttribute(new OpenXmlAttribute(
            "r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", rId));
        var shape = new DocumentFormat.OpenXml.Vml.Shape(imagedata)
        {
            Style = $"width:{widthPt}pt;height:{heightPt}pt",
        };
        return new Picture(shape);
    }
}

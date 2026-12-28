using System.Text;
using Transtopdf.Core;
using Transtopdf.Pptx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 2.1 PPTX 解析与基础渲染测试：sldSz、幻灯片顺序与隐藏页、纯色/图片背景、
/// 矩形与文本框、对齐/垂直锚点/换行、图片裁剪、连接符、主题色近似与不支持对象降级策略。
/// </summary>
[Collection("Pdfium")]
public sealed class PptxConverterTests
{
    private const long EmuPerPoint = 12700;

    private static long E(double pt) => (long)Math.Round(pt * EmuPerPoint, MidpointRounding.AwayFromZero);

    private static string Xfrm(double x, double y, double w, double h, double rot = 0, bool flipH = false, bool flipV = false)
    {
        string extra = (Math.Abs(rot) > 1e-9 ? $" rot=\"{Math.Round(rot * 60000)}\"" : string.Empty)
                     + (flipH ? " flipH=\"1\"" : string.Empty)
                     + (flipV ? " flipV=\"1\"" : string.Empty);
        return $"<a:xfrm{extra}><a:off x=\"{E(x)}\" y=\"{E(y)}\"/><a:ext cx=\"{E(w)}\" cy=\"{E(h)}\"/></a:xfrm>";
    }

    private static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";

    private static string Line(double widthPt, string hex) => $"<a:ln w=\"{E(widthPt)}\">{Solid(hex)}</a:ln>";

    private static string Para(string runs, string pPrChildren = "", string algn = "")
        => $"<a:p>{(pPrChildren.Length > 0 || algn.Length > 0 ? $"<a:pPr{(algn.Length > 0 ? $" algn=\"{algn}\"" : "")}>{pPrChildren}</a:pPr>" : string.Empty)}{runs}</a:p>";

    private static string Run(string text, string rPrAttrs = "", string rPrChildren = "")
    {
        string rPr = rPrAttrs.Length > 0 || rPrChildren.Length > 0 ? $"<a:rPr{rPrAttrs}>{rPrChildren}</a:rPr>" : string.Empty;
        return $"<a:r>{rPr}<a:t>{text}</a:t></a:r>";
    }

    private static string RectShape(int id, double x, double y, double w, double h,
        string spPrExtra = "", string? paragraphs = null, string bodyPr = "<a:bodyPr/>")
        => $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Rect{id}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
           $"<p:spPr>{Xfrm(x, y, w, h)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{spPrExtra}</p:spPr>" +
           (paragraphs is null ? string.Empty : $"<p:txBody>{bodyPr}<a:lstStyle/>{paragraphs}</p:txBody>") +
           "</p:sp>";

    private static (PresentationModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(MemoryStream pptx)
    {
        pptx.Position = 0;
        var options = new ConversionOptions();
        var warnings = new WarningSink();
        var model = PptxParser.Parse(pptx, options, warnings);
        using var fonts = new FontResolver(options);
        var layout = new PptxLayoutEngine(model, fonts, warnings);
        var pages = layout.Layout().ToList();
        return (model, pages, warnings);
    }

    private static byte[] SolidPng(int width, int height, byte r, byte g, byte b)
    {
        byte[] rgb = new byte[width * height * 3];
        for (int i = 0; i < rgb.Length; i += 3)
        {
            rgb[i] = r;
            rgb[i + 1] = g;
            rgb[i + 2] = b;
        }
        return TestPng.EncodeRgb(width, height, rgb);
    }

    [Fact]
    public void Convert_TwoSlides_ProducesPagesAndExtractsText()
    {
        string slide1 = RectShape(2, 40, 40, 600, 120,
            paragraphs: Para(Run("第一张幻灯片 Hello PPTX", " sz=\"2800\" b=\"1\"",
                Solid("1F4E79") + "<a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/>")));
        string slide2 = RectShape(2, 40, 40, 600, 120,
            paragraphs: Para(Run("Second slide 内容", " sz=\"2400\"",
                "<a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/>")));

        using var pptx = RawPptx.Build(new[] { new RawPptx.RawSlide(slide1), new RawPptx.RawSlide(slide2) });
        using var pdf = new MemoryStream();
        PptxConverter.Convert(pptx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(2, pageCount);
        string compact = PdfiumHelper.RemoveWhitespace(text);
        Assert.Contains("第一张幻灯片HelloPPTX", compact);
        Assert.Contains("Secondslide内容", compact);

        var pages = PdfiumHelper.RenderPagesRgb(bytes, 72);
        Assert.Equal(2, pages.Count);
        Assert.Equal(720, pages[0].Width);
        Assert.Equal(540, pages[0].Height);
        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        Assert.True(fontRaw > 0, "PDF 应嵌入字体流");
        Assert.True(bytes.Length < 200_000, $"两页简单 PPTX 的 PDF 体积应保持较小，实际 {bytes.Length}B");
    }

    [Fact]
    public void Parse_SlideSizeOrderAndHiddenSlides()
    {
        string slideA = RectShape(2, 10, 10, 200, 60, paragraphs: Para(Run("A", " sz=\"2000\"")));
        string slideB = RectShape(2, 10, 10, 200, 60, paragraphs: Para(Run("隐藏页", " sz=\"2000\"")));
        string slideC = RectShape(2, 10, 10, 200, 60, paragraphs: Para(Run("C", " sz=\"2000\"")));

        using var pptx = RawPptx.Build(new[]
        {
            new RawPptx.RawSlide(slideA),
            new RawPptx.RawSlide(slideB, Hidden: true),
            new RawPptx.RawSlide(slideC),
        }, widthPt: 540, heightPt: 720);

        var (model, pages, warnings) = ParseAndLayout(pptx);
        Assert.Equal(540, model.Width, 3);
        Assert.Equal(720, model.Height, 3);
        Assert.Equal(2, model.Slides.Count);
        Assert.Equal(2, pages.Count);
        Assert.Equal(540, pages[0].Width, 3);
        Assert.Equal(720, pages[0].Height, 3);
        Assert.Contains(warnings.Items, w => w.Contains("隐藏幻灯片"));

        string text0 = string.Concat(pages[0].Commands.OfType<DrawTextCommand>().Select(c => c.Text));
        string text1 = string.Concat(pages[1].Commands.OfType<DrawTextCommand>().Select(c => c.Text));
        Assert.Contains("A", text0);
        Assert.DoesNotContain("隐藏页", text0);
        Assert.Contains("C", text1);
    }

    [Fact]
    public void Layout_TextAlignmentCenterAndRight_ShiftLineHorizontally()
    {
        string xml =
            RectShape(2, 100, 50, 300, 80,
                paragraphs: Para(Run("Center", " sz=\"2000\""), algn: "ctr")) +
            RectShape(3, 100, 150, 300, 80,
                paragraphs: Para(Run("Right", " sz=\"2000\""), algn: "r"));

        using var pptx = RawPptx.Build(xml);
        var (_, pages, _) = ParseAndLayout(pptx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(2, texts.Count);

        DrawTextCommand center = texts[0];
        DrawTextCommand right = texts[1];
        // 左边界 100 + 默认左边距 7.2 = 107.2；居中与右对齐都应右移
        Assert.True(center.X > 130, $"居中文本应右移，实际 X={center.X:F2}");
        Assert.True(right.X > 300, $"右对齐文本应明显靠右，实际 X={right.X:F2}");
        Assert.True(right.X > center.X + 50, $"右对齐应比居中更靠右：right={right.X:F2}, center={center.X:F2}");
    }

    [Fact]
    public void Layout_VerticalAnchorBottom_MovesBaselineDown()
    {
        string xml =
            RectShape(2, 100, 100, 300, 120,
                paragraphs: Para(Run("AnchorTop", " sz=\"2000\""))) +
            RectShape(3, 100, 250, 300, 120, bodyPr: "<a:bodyPr anchor=\"b\"/>",
                paragraphs: Para(Run("AnchorBottom", " sz=\"2000\"")));

        using var pptx = RawPptx.Build(xml);
        var (_, pages, _) = ParseAndLayout(pptx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(2, texts.Count);

        // 行高 20*1.2=24pt，基线距行顶 20*0.82=16.4pt，上内边距 3.6pt
        // 顶对齐：540 - (100 + 3.6 + 16.4) = 420；底对齐：540 - (250 + 3.6 + 120 - 3.6 - 3.6 - 24 + 16.4) ≈ 181.2
        Assert.Equal(420.0, texts[0].BaselineY, 1);
        Assert.Equal(181.2, texts[1].BaselineY, 1);
    }

    [Fact]
    public void Layout_NarrowTextBox_WrapsTextAndWrapNoneKeepsSingleLine()
    {
        const string longText = "这是一段用于验证文本框自动换行的中文测试内容需要在窄框内排成多行";
        string wrapping = RectShape(2, 50, 50, 100, 200,
            paragraphs: Para(Run(longText, " sz=\"2000\"", "<a:ea typeface=\"SimHei\"/>")));
        string noWrap = RectShape(2, 50, 300, 100, 200, bodyPr: "<a:bodyPr wrap=\"none\"/>",
            paragraphs: Para(Run(longText, " sz=\"2000\"", "<a:ea typeface=\"SimHei\"/>")));

        using var pptx = RawPptx.Build(wrapping + noWrap);
        var (_, pages, _) = ParseAndLayout(pptx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();

        int wrapLines = texts.Where(t => t.BaselineY > 300)
            .Select(t => Math.Round(t.BaselineY, 2)).Distinct().Count();
        int noWrapLines = texts.Where(t => t.BaselineY <= 300)
            .Select(t => Math.Round(t.BaselineY, 2)).Distinct().Count();

        Assert.True(wrapLines >= 3, $"约 33 个汉字在 100pt 宽框内应折成多行，实际 {wrapLines} 行");
        Assert.Equal(1, noWrapLines);

        // 拼接全部行文本应还原原文（换行不丢字）
        string wrappedText = string.Concat(texts.Where(t => t.BaselineY > 300).Select(t => t.Text));
        Assert.Equal(longText, wrappedText);
    }

    [Fact]
    public void Layout_RectangleWithFillAndLine_EmitsFillThenStrokeInPdfCoordinates()
    {
        string xml = RectShape(2, 100, 50, 200, 100, spPrExtra: Solid("FF0000") + Line(2, "0000FF"));

        using var pptx = RawPptx.Build(xml);
        var (_, pages, _) = ParseAndLayout(pptx);
        var rects = pages[0].Commands.OfType<DrawRectangleCommand>().ToList();
        Assert.Equal(2, rects.Count);

        DrawRectangleCommand fill = rects[0];
        Assert.Equal(new PdfColor(255, 0, 0), fill.Fill);
        Assert.Null(fill.Stroke);
        Assert.Equal(100, fill.X, 3);
        Assert.Equal(540 - 150, fill.Y, 3);
        Assert.Equal(200, fill.Width, 3);
        Assert.Equal(100, fill.Height, 3);

        DrawRectangleCommand stroke = rects[1];
        Assert.Null(stroke.Fill);
        Assert.Equal(new PdfColor(0, 0, 255), stroke.Stroke);
        Assert.Equal(2, stroke.StrokeWidth, 3);
    }

    [Fact]
    public void Parse_SchemeColor_UsesDefaultThemeApproximationWithWarning()
    {
        string xml = RectShape(2, 10, 10, 100, 50,
            spPrExtra: "<a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill>");

        using var pptx = RawPptx.Build(xml);
        var (_, pages, warnings) = ParseAndLayout(pptx);
        var rect = pages[0].Commands.OfType<DrawRectangleCommand>().Single();
        Assert.Equal(new PdfColor(0x44, 0x72, 0xC4), rect.Fill);
        Assert.Contains(warnings.Items, w => w.Contains("主题颜色"));
    }

    [Fact]
    public void Parse_EllipseGeometry_FallsBackToBoundingRectangleWithWarning()
    {
        string xml =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Oval\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(20, 30, 80, 40)}<a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom>{Solid("00FF00")}</p:spPr>" +
            "</p:sp>";

        using var pptx = RawPptx.Build(xml);
        var (_, pages, warnings) = ParseAndLayout(pptx);
        var rect = pages[0].Commands.OfType<DrawRectangleCommand>().Single();
        Assert.Equal(new PdfColor(0, 255, 0), rect.Fill);
        Assert.Equal(20, rect.X, 3);
        Assert.Equal(540 - 70, rect.Y, 3);
        Assert.Equal(80, rect.Width, 3);
        Assert.Equal(40, rect.Height, 3);
        Assert.Contains(warnings.Items, w => w.Contains("预设几何 ellipse"));
    }

    [Fact]
    public void Convert_Picture_EmbedsPngAppliesCropAndRenders()
    {
        byte[] png = SolidPng(2, 2, 0, 255, 0);
        string picXml =
            "<p:pic><p:nvPicPr><p:cNvPr id=\"2\" name=\"Pic\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>" +
            "<p:blipFill><a:blip r:embed=\"rId1\"/><a:srcRect l=\"10000\" r=\"10000\"/>" +
            "<a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
            $"<p:spPr>{Xfrm(100, 100, 80, 60)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "</p:pic>";

        using (var pptx = RawPptx.Build(picXml, pngBytes: png))
        {
            var (_, pages, _) = ParseAndLayout(pptx);
            var img = pages[0].Commands.OfType<DrawImageCommand>().Single();
            Assert.Equal(100, img.X, 3);
            Assert.Equal(540 - 160, img.Y, 3);
            Assert.Equal(80, img.Width, 3);
            Assert.Equal(60, img.Height, 3);
            Assert.NotNull(img.Crop);
            Assert.Equal(0.1, img.Crop!.Value.Left, 4);
            Assert.Equal(0.1, img.Crop!.Value.Right, 4);
        }

        using var pptx2 = RawPptx.Build(picXml, pngBytes: png);
        using var pdf = new MemoryStream();
        PptxConverter.Convert(pptx2, pdf);
        var rendered = PdfiumHelper.RenderPagesRgb(pdf.ToArray(), 72);
        Assert.Single(rendered);

        // 72 DPI 下 1pt = 1px：图片中心 (140, 130)
        var page = rendered[0];
        int offset = (130 * page.Width + 140) * 3;
        Assert.Equal(0, page.Rgb[offset]);
        Assert.True(page.Rgb[offset + 1] > 200, $"图片中心应为绿色，实际 G={page.Rgb[offset + 1]}");
        Assert.Equal(0, page.Rgb[offset + 2]);
    }

    [Fact]
    public void Convert_SolidAndImageBackground_RendersCorrectCornerPixels()
    {
        string solidBg = $"<p:bg><p:bgPr>{Solid("FFF2CC")}</p:bgPr></p:bg>";
        string imageBg = "<p:bg><p:bgPr><a:blipFill><a:blip r:embed=\"rId1\"/>" +
                         "<a:stretch><a:fillRect/></a:stretch></a:blipFill></p:bgPr></p:bg>";
        byte[] png = SolidPng(2, 2, 0, 255, 0);

        using var pptx = RawPptx.Build(new[]
        {
            new RawPptx.RawSlide(string.Empty, BackgroundXml: solidBg),
            new RawPptx.RawSlide(string.Empty, BackgroundXml: imageBg),
        }, pngBytes: png);
        using var pdf = new MemoryStream();
        PptxConverter.Convert(pptx, pdf);
        var pages = PdfiumHelper.RenderPagesRgb(pdf.ToArray(), 72);
        Assert.Equal(2, pages.Count);

        var page1 = pages[0];
        int o1 = (5 * page1.Width + 5) * 3;
        Assert.Equal(0xFF, page1.Rgb[o1]);
        Assert.Equal(0xF2, page1.Rgb[o1 + 1]);
        Assert.Equal(0xCC, page1.Rgb[o1 + 2]);

        var page2 = pages[1];
        int o2 = (5 * page2.Width + 5) * 3;
        Assert.Equal(0, page2.Rgb[o2]);
        Assert.True(page2.Rgb[o2 + 1] > 200, "背景图片应为绿色");
        Assert.Equal(0, page2.Rgb[o2 + 2]);
    }

    [Fact]
    public void Layout_ConnectorWithFlip_DrawsReversedDiagonalLine()
    {
        string xml =
            "<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=\"2\" name=\"Line\"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>" +
            $"<p:spPr>{Xfrm(100, 100, 100, 50, flipH: true)}{Line(1.5, "FF0000")}</p:spPr></p:cxnSp>";

        using var pptx = RawPptx.Build(xml);
        var (_, pages, _) = ParseAndLayout(pptx);
        var line = pages[0].Commands.OfType<DrawLineCommand>().Single();
        Assert.Equal(200, line.X1, 3);
        Assert.Equal(540 - 100, line.Y1, 3);
        Assert.Equal(100, line.X2, 3);
        Assert.Equal(540 - 150, line.Y2, 3);
        Assert.Equal(new PdfColor(255, 0, 0), line.Color);
        Assert.Equal(1.5, line.StrokeWidth, 3);
    }

    private const string ChartFrameXml =
        "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"5\" name=\"Chart 1\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>" +
        "<p:xfrm><a:off x=\"1270000\" y=\"1016000\"/><a:ext cx=\"2540000\" cy=\"1524000\"/></p:xfrm>" +
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
        "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId9\"/>" +
        "</a:graphicData></a:graphic></p:graphicFrame>";

    [Fact]
    public void Parse_UnsupportedGraphicFrame_FollowsImageFallbackPolicy()
    {
        // 默认：占位框 + 告警
        using (var pptx = RawPptx.Build(ChartFrameXml))
        {
            var (_, pages, warnings) = ParseAndLayout(pptx);
            var box = pages[0].Commands.OfType<DrawRectangleCommand>().Single();
            Assert.Equal(100, box.X, 3);
            Assert.Equal(540 - 200, box.Y, 3);
            Assert.Equal(200, box.Width, 3);
            Assert.Equal(120, box.Height, 3);
            Assert.Contains(warnings.Items, w => w.Contains("chart"));
        }

        // 跳过：无绘制指令且不抛错
        using (var pptx = RawPptx.Build(ChartFrameXml))
        {
            pptx.Position = 0;
            var options = new ConversionOptions { ImageFallback = ImageFallbackPolicy.SkipWithWarning };
            var warnings = new WarningSink();
            var model = PptxParser.Parse(pptx, options, warnings);
            Assert.Empty(model.Slides[0].Shapes);
            Assert.Contains(warnings.Items, w => w.Contains("已跳过暂不支持的对象：chart"));
        }

        // 抛出：ConversionException
        using (var pptx = RawPptx.Build(ChartFrameXml))
        {
            var ex = Assert.Throws<ConversionException>(() =>
                PptxConverter.Convert(pptx, new MemoryStream(),
                    new ConversionOptions { ImageFallback = ImageFallbackPolicy.Throw }));
            Assert.Contains("chart", ex.Message);
        }
    }

    [Fact]
    public void Convert_InvalidPackage_ThrowsConversionException()
    {
        using var bad = new MemoryStream(Encoding.UTF8.GetBytes("not a pptx package"));
        var ex = Assert.Throws<ConversionException>(() => PptxConverter.Convert(bad, new MemoryStream()));
        Assert.Contains("PPTX", ex.Message);
    }

    [Fact]
    public void Convert_PresentationWithoutSlides_ThrowsConversionException()
    {
        using var pptx = RawPptx.Build(Array.Empty<RawPptx.RawSlide>());
        var ex = Assert.Throws<ConversionException>(() => PptxConverter.Convert(pptx, new MemoryStream()));
        Assert.Contains("幻灯片", ex.Message);
    }
}

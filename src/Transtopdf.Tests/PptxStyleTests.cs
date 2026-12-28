using System.Text;
using Transtopdf.Core;
using Transtopdf.Pptx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 2.2 测试：主题色/主题字体、clrMap 与颜色变换、母版/版式占位符继承、
/// 背景继承、项目符号与自动编号、normAutofit、百分比段距、主题样式引用与超链接。
/// </summary>
[Collection("Pdfium")]
public sealed class PptxStyleTests
{
    private const long EmuPerPoint = 12700;

    private static long E(double pt) => (long)Math.Round(pt * EmuPerPoint, MidpointRounding.AwayFromZero);

    private static string Xfrm(double x, double y, double w, double h)
        => $"<a:xfrm><a:off x=\"{E(x)}\" y=\"{E(y)}\"/><a:ext cx=\"{E(w)}\" cy=\"{E(h)}\"/></a:xfrm>";

    private static (PresentationModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(MemoryStream pptx)
    {
        pptx.Position = 0;
        var options = new ConversionOptions();
        var warnings = new WarningSink();
        var model = PptxParser.Parse(pptx, options, warnings);
        using var fonts = new FontResolver(options);
        var pages = new PptxLayoutEngine(model, fonts, warnings).Layout().ToList();
        return (model, pages, warnings);
    }

    private static string Theme(string accent1 = "4472C4", string accent2 = "ED7D31",
        string? fontScheme = null, string? fmtScheme = null)
    {
        string clr = "<a:clrScheme name=\"Custom\">" +
                     "<a:dk1><a:srgbClr val=\"000000\"/></a:dk1>" +
                     "<a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>" +
                     "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2>" +
                     "<a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>" +
                     $"<a:accent1><a:srgbClr val=\"{accent1}\"/></a:accent1>" +
                     $"<a:accent2><a:srgbClr val=\"{accent2}\"/></a:accent2>" +
                     "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3>" +
                     "<a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>" +
                     "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5>" +
                     "<a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>" +
                     "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink>" +
                     "<a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>" +
                     "</a:clrScheme>";
        string fonts = fontScheme ??
            "<a:fontScheme name=\"Custom\">" +
            "<a:majorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/><a:cs typeface=\"\"/></a:majorFont>" +
            "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"SimSun\"/><a:cs typeface=\"\"/></a:minorFont>" +
            "</a:fontScheme>";
        string fmt = fmtScheme ??
            "<a:fmtScheme name=\"Custom\">" +
            "<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>" +
            "<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>" +
            "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill></a:bgFillStyleLst>" +
            "</a:fmtScheme>";
        return clr + fonts + fmt;
    }

    private static string Shape(string spPrExtra, string? paragraphs = null, string bodyPr = "<a:bodyPr/>")
        => "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Box\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
           $"<p:spPr>{Xfrm(40, 40, 600, 100)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{spPrExtra}</p:spPr>" +
           (paragraphs is null ? string.Empty : $"<p:txBody>{bodyPr}<a:lstStyle/>{paragraphs}</p:txBody>") +
           "</p:sp>";

    private static string Run(string text, string rPr = "")
        => $"<a:r>{rPr}<a:t>{text}</a:t></a:r>";

    [Fact]
    public void Theme_CustomAccentColor_ReplacesDefaultApproximation()
    {
        string shape = Shape("<a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill>");
        var (_, _, warnings) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme("C0504D"))));

        Assert.DoesNotContain(warnings.Items, w => w.Contains("内置 Office 默认主题"));
    }

    [Fact]
    public void SchemeColor_TintAndShade_AppliedToResolvedColor()
    {
        string shapes =
            Shape("<a:solidFill><a:schemeClr val=\"accent1\"><a:tint val=\"50000\"/></a:schemeClr></a:solidFill>") +
            Shape("<a:solidFill><a:schemeClr val=\"accent1\"><a:shade val=\"50000\"/></a:schemeClr></a:solidFill>");
        var (model, _, _) = ParseAndLayout(RawPptx.Build(shapes, options: new RawPackageOptions(ThemeXml: Theme("FF0000"))));

        var first = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        var second = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[1]);
        Assert.Equal(new PdfColor(255, 128, 128), Assert.IsType<FillModel.SolidFill>(first.Fill).Color);
        Assert.Equal(new PdfColor(128, 0, 0), Assert.IsType<FillModel.SolidFill>(second.Fill).Color);
    }

    [Fact]
    public void ColorMap_MasterAndSlideOverride_RedirectSchemeSlots()
    {
        string master = "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>" +
                        "<p:clrMap bg1=\"lt1\" tx1=\"lt1\" bg2=\"lt2\" tx2=\"dk2\" " +
                        "accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" " +
                        "accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>" +
                        "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" +
                        "<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>";
        string shapes =
            Shape("<a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill>") +
            Shape("<a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill>");
        string ovr = "<p:clrMapOvr><a:overrideClrMapping bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" " +
                     "accent1=\"accent2\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" " +
                     "accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/></p:clrMapOvr>";
        var (model, _, _) = ParseAndLayout(RawPptx.Build(shapes,
            options: new RawPackageOptions(ThemeXml: Theme("4472C4", "ED7D31"), MasterXml: master, SlideColorMapOvrXml: ovr)));

        var first = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        var second = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[1]);
        Assert.Equal(new PdfColor(0, 0, 0), Assert.IsType<FillModel.SolidFill>(first.Fill).Color);
        Assert.Equal(new PdfColor(237, 125, 49), Assert.IsType<FillModel.SolidFill>(second.Fill).Color);
    }

    [Fact]
    public void ThemeFonts_MajorAndMinor_ResolvedFromFontScheme()
    {
        string body = "<a:p>" + Run("字体", "<a:rPr sz=\"2000\"><a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mn-ea\"/></a:rPr>") + "</a:p>";
        string shape = Shape("<a:noFill/>", body);
        var (model, _, warnings) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme())));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        var run = Assert.IsType<TextRun>(auto.Text!.Paragraphs[0].Inlines[0]);
        Assert.Equal("Arial", run.Style.LatinFont);
        Assert.Equal("SimSun", run.Style.EastAsianFont);
        Assert.DoesNotContain(warnings.Items, w => w.Contains("主题字体引用"));
    }

    [Fact]
    public void Placeholder_InheritsGeometryBodyPrAndMasterTitleStyle()
    {
        string master =
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>" +
            "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" " +
            "accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" " +
            "accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>" +
            "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" +
            "<p:txStyles><p:titleStyle><a:lvl1pPr algn=\"ctr\">" +
            "<a:defRPr sz=\"3200\"><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></a:defRPr>" +
            "</a:lvl1pPr></p:titleStyle><p:bodyStyle/><p:otherStyle/></p:txStyles>";
        string layout =
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>" +
            "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title Placeholder\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\" idx=\"0\"/></p:nvPr></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(100, 50, 400, 60)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr anchor=\"ctr\"/><a:lstStyle/></p:txBody></p:sp></p:spTree></p:cSld>";
        string slide =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title 1\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr>" +
            "<p:txBody><a:p>" + Run("继承的标题") + "</a:p></p:txBody></p:sp>";

        var (model, pages, _) = ParseAndLayout(RawPptx.Build(slide,
            options: new RawPackageOptions(ThemeXml: Theme("123456"), MasterXml: master, LayoutXml: layout)));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        Assert.Equal(100, auto.X);
        Assert.Equal(50, auto.Y);
        Assert.Equal(400, auto.Width);
        Assert.Equal(60, auto.Height);
        Assert.Equal(TextAnchor.Middle, auto.Text!.Anchor);
        Assert.Equal(TextAlign.Center, auto.Text.Paragraphs[0].Align);
        var run = Assert.IsType<TextRun>(auto.Text.Paragraphs[0].Inlines[0]);
        Assert.Equal(32, run.Style.FontSize);
        Assert.Equal(new PdfColor(0x12, 0x34, 0x56), run.Style.Color);
        var text = Assert.IsType<DrawTextCommand>(pages[0].Commands.Single(c => c is DrawTextCommand));
        Assert.Equal(32, text.FontSize);
        Assert.True(text.X > 100); // 居中后相对占位符左边缘右移
    }

    [Fact]
    public void Background_InheritsFromMasterAndResolvesBgRefStyle()
    {
        string masterBg = "<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill></p:bgPr></p:bg>" +
                          "<p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>";
        var (model, _, _) = ParseAndLayout(RawPptx.Build("<p:sp/>",
            options: new RawPackageOptions(ThemeXml: Theme(), MasterXml: masterBg)));
        Assert.Equal(new PdfColor(255, 255, 255), model.Slides[0].Background!.SolidColor);
    }

    [Fact]
    public void Background_BgRefUsesThemeFillStyleAndColorTransform()
    {
        string fmt =
            "<a:fmtScheme name=\"Custom\">" +
            "<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>" +
            "<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>" +
            "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>" +
            "</a:fmtScheme>";
        string bg = "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"accent1\"><a:shade val=\"50000\"/></a:schemeClr></p:bgRef></p:bg>";
        var (model, _, _) = ParseAndLayout(RawPptx.Build("<p:sp/>", backgroundXml: bg,
            options: new RawPackageOptions(ThemeXml: Theme("FF0000", fmtScheme: fmt))));
        Assert.Equal(new PdfColor(128, 0, 0), model.Slides[0].Background!.SolidColor);
    }

    [Fact]
    public void Bullets_CharAndAutoNum_GeneratePrefixesAndHangingIndent()
    {
        string p1 = "<a:p><a:pPr marL=\"342900\" indent=\"-342900\"><a:buChar char=\"•\"/></a:pPr>" +
                    Run("第一项", "<a:rPr sz=\"1800\"/>") + "</a:p>";
        string p2 = "<a:p><a:pPr marL=\"342900\" indent=\"-342900\"><a:buAutoNum type=\"arabicPeriod\"/></a:pPr>" +
                    Run("编号一", "<a:rPr sz=\"1800\"/>") + "</a:p>";
        string p3 = "<a:p><a:pPr marL=\"342900\" indent=\"-342900\"><a:buAutoNum type=\"arabicPeriod\"/></a:pPr>" +
                    Run("编号二", "<a:rPr sz=\"1800\"/>") + "</a:p>";
        string p4 = "<a:p><a:pPr marL=\"342900\"><a:buNone/></a:pPr>" + Run("无符号", "<a:rPr sz=\"1800\"/>") + "</a:p>";
        string shape = Shape("<a:noFill/>", p1 + p2 + p3 + p4);
        var (model, _, _) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme())));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        var ps = auto.Text!.Paragraphs;
        Assert.Equal("• ", ps[0].BulletText);
        Assert.Equal("1. ", ps[1].BulletText);
        Assert.Equal("2. ", ps[2].BulletText);
        Assert.Null(ps[3].BulletText);
    }

    [Fact]
    public void BulletLevel_InheritsFromMasterBodyStyleLvl2()
    {
        string master =
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld>" +
            "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" " +
            "accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" " +
            "accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>" +
            "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" +
            "<p:txStyles><p:titleStyle/><p:bodyStyle>" +
            "<a:lvl1pPr marL=\"342900\" indent=\"-342900\"><a:buChar char=\"•\"/></a:lvl1pPr>" +
            "<a:lvl2pPr marL=\"685800\" indent=\"-342900\"><a:buChar char=\"–\"/></a:lvl2pPr>" +
            "</p:bodyStyle><p:otherStyle/></p:txStyles>";
        string layout =
            "<p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>" +
            "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Body\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(40, 100, 400, 200)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody></p:sp></p:spTree></p:cSld>";
        string slide =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Body 1\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr>" +
            "<p:txBody><a:p>" + Run("一级") + "</a:p>" +
            "<a:p><a:pPr lvl=\"1\"/>" + Run("二级") + "</a:p></p:txBody></p:sp>";
        var (model, _, _) = ParseAndLayout(RawPptx.Build(slide,
            options: new RawPackageOptions(ThemeXml: Theme(), MasterXml: master, LayoutXml: layout)));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        Assert.Equal("• ", auto.Text!.Paragraphs[0].BulletText);
        Assert.Equal("– ", auto.Text.Paragraphs[1].BulletText);
        Assert.Equal(54, auto.Text.Paragraphs[1].MarginLeft);
        Assert.Equal(-27, auto.Text.Paragraphs[1].Indent);
    }

    [Fact]
    public void NormAutofit_FontScale_ScalesRunFontSize()
    {
        string body = "<a:p>" + Run("缩小文字", "<a:rPr sz=\"2800\"/>") + "</a:p>";
        string shape = Shape("<a:noFill/>", body, "<a:bodyPr><a:normAutofit fontScale=\"50000\"/></a:bodyPr>");
        var (_, pages, _) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme())));

        var text = Assert.IsType<DrawTextCommand>(pages[0].Commands.Single(c => c is DrawTextCommand));
        Assert.Equal(14, text.FontSize);
    }

    [Fact]
    public void SpaceBeforePercent_UsesParagraphFontSize()
    {
        string p1 = "<a:p><a:pPr><a:spcBef><a:spcPct val=\"100000\"/></a:spcBef></a:pPr>" +
                    Run("第一行", "<a:rPr sz=\"2000\"/>") + "</a:p>";
        string p2 = "<a:p>" + Run("第二行", "<a:rPr sz=\"2000\"/>") + "</a:p>";
        string shape = Shape("<a:noFill/>", p1 + p2);
        var (model, _, _) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme())));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        Assert.Equal(20, auto.Text!.Paragraphs[0].SpaceBefore);
    }

    [Fact]
    public void ShapeStyleFillRef_UsesThemeFillStyleWithReferenceColor()
    {
        string shape = Shape(string.Empty).Replace("</p:sp>",
            "<p:style><a:lnRef idx=\"0\"/><a:fillRef idx=\"1\"><a:schemeClr val=\"accent2\"/></a:fillRef>" +
            "<a:effectRef idx=\"0\"/><a:fontRef idx=\"minor\"/></p:style></p:sp>");
        var (model, _, _) = ParseAndLayout(RawPptx.Build(shape, options: new RawPackageOptions(ThemeXml: Theme())));

        var auto = Assert.IsType<AutoShapeNode>(model.Slides[0].Shapes[0]);
        Assert.Equal(new PdfColor(237, 125, 49), Assert.IsType<FillModel.SolidFill>(auto.Fill).Color);
    }

    [Fact]
    public void Hyperlink_ExternalUri_WritesAnnotationAndRejectsFileProtocol()
    {
        string rels =
            "<Relationship Id=\"rId10\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
            "Target=\"https://example.com\" TargetMode=\"External\"/>" +
            "<Relationship Id=\"rId11\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
            "Target=\"file:///C:/secret.txt\" TargetMode=\"External\"/>";
        string body = "<a:p>" +
            Run("合法链接", "<a:rPr sz=\"1800\"><a:hlinkClick r:id=\"rId10\"/></a:rPr>") +
            Run("非法链接", "<a:rPr sz=\"1800\"><a:hlinkClick r:id=\"rId11\"/></a:rPr>") +
            "</a:p>";
        string shape = Shape("<a:noFill/>", body);
        var (_, pages, _) = ParseAndLayout(RawPptx.Build(shape,
            options: new RawPackageOptions(ThemeXml: Theme(), ExtraSlideRels: rels)));

        Assert.NotNull(pages[0].Annotations);
        var link = Assert.Single(pages[0].Annotations!);
        Assert.Equal("https://example.com", link.Uri);
    }
}

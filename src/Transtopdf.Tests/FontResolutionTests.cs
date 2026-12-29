using Transtopdf.Core;
using Transtopdf.Docx;
using Transtopdf.Pdf;
using Transtopdf.Pptx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 字体解析与脚本回退回归测试：多词家族名、粗/斜体变体、TTC face 精确匹配、
/// CJK 回退、DOCX 中西文字体分离与主题字体、空字形组子集化。
/// 依赖本机 Windows 字体（simhei.ttf / simsun.ttc / arial.ttf / times.ttf / msyh.ttc）。
/// </summary>
public sealed class FontResolutionTests
{
    private static string PsName(FontSource font)
        => TrueTypeFont.Parse(font.Data, font.FaceIndex, requireCmap: false).PostScriptName;

    private static bool IsCjk(char c) => c >= 0x2E80 && c <= 0x9FFF || c >= 0xF900 && c <= 0xFAFF ||
        c >= 0xFE30 && c <= 0xFE4F || c >= 0xFF00 && c <= 0xFFEF;

    private static List<DrawTextCommand> LayoutDocx(MemoryStream docx)
    {
        docx.Position = 0;
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        var pages = new LayoutEngine(model, options, fonts).Layout();
        return pages.SelectMany(p => p.Commands).OfType<DrawTextCommand>().ToList();
    }

    [Fact]
    public void Resolve_MultiWordFamily_MatchesKnownFont()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        Assert.Equal("ArialMT", PsName(resolver.Resolve("Arial")));
        Assert.Equal("TimesNewRomanPSMT", PsName(resolver.Resolve("Times New Roman")));
        Assert.Equal("CourierNewPSMT", PsName(resolver.Resolve("Courier New")));
        Assert.Equal("MicrosoftYaHei", PsName(resolver.Resolve("Microsoft YaHei")));
        Assert.Equal("Consolas", PsName(resolver.Resolve("Consolas")));
    }

    [Fact]
    public void Resolve_BoldItalicVariants_PickVariantFiles()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        Assert.Equal("Arial-BoldMT", PsName(resolver.Resolve("Arial", bold: true)));
        Assert.Equal("Arial-ItalicMT", PsName(resolver.Resolve("Arial", italic: true)));
        Assert.Equal("Arial-BoldItalicMT", PsName(resolver.Resolve("Arial", bold: true, italic: true)));
        Assert.Equal("MicrosoftYaHei-Bold", PsName(resolver.Resolve("微软雅黑", bold: true)));
    }

    [Fact]
    public void Resolve_BoldSimSun_DoesNotSelectSimSunExtB()
    {
        // 旧实现按文件名包含 "b." 挑粗体候选，会把 simsunb.ttf（SimSun-ExtB，无常用汉字）错当宋体粗体
        using var resolver = new FontResolver(new ConversionOptions());
        FontSource bold = resolver.Resolve("宋体", bold: true);
        Assert.Equal("SimSun", PsName(bold));
        var glyphs = resolver.Shape("加粗文字", bold);
        Assert.All(glyphs, g => Assert.NotEqual(0, g.GlyphId));
    }

    [Fact]
    public void Resolve_TtcFaces_SelectedByPostScriptName()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        FontSource simSun = resolver.Resolve("SimSun");
        FontSource nSimSun = resolver.Resolve("NSimSun");
        Assert.Equal("SimSun", PsName(simSun));
        Assert.Equal("NSimSun", PsName(nSimSun));
        Assert.NotEqual(simSun.FaceIndex, nSimSun.FaceIndex);
    }

    [Fact]
    public void ResolveForScript_LatinFontWithChinese_FallsBackToCjkFont()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        FontSource latin = resolver.ResolveForScript("Arial", false, false, eastAsian: false);
        Assert.Equal("ArialMT", PsName(latin));
        Assert.False(resolver.SupportsCjk(latin));

        FontSource cjk = resolver.ResolveForScript("Arial", false, false, eastAsian: true);
        Assert.True(resolver.SupportsCjk(cjk));
        Assert.NotEqual("ArialMT", PsName(cjk));
    }

    [Fact]
    public void Docx_RFontsAsciiAndEastAsia_UseSeparateFontsPerScript()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:eastAsia=\"宋体\"/></w:rPr>" +
            "<w:t>Hello中文</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);

        DrawTextCommand latin = Assert.Single(texts, t => t.Text.Contains("Hello"));
        DrawTextCommand chinese = Assert.Single(texts, t => t.Text.Contains("中文"));
        Assert.Equal("ArialMT", PsName(latin.Font));
        Assert.Equal("SimSun", PsName(chinese.Font));
    }

    [Fact]
    public void Docx_LatinOnlyFontWithChinese_FallsBackWithoutNotdefGlyphs()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/></w:rPr>" +
            "<w:t>Hello中文</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);

        DrawTextCommand chinese = Assert.Single(texts, t => t.Text.Contains("中文"));
        Assert.True(chinese.Glyphs.All(g => g.GlyphId != 0), "中文不应落到 .notdef（GID 0）。");
        Assert.NotEqual("ArialMT", PsName(chinese.Font));
    }

    [Fact]
    public void Docx_BoldSimSunSubset_ConvertsToPdf()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"宋体\"/><w:b/></w:rPr>" +
            "<w:t>加粗文字</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        Assert.Equal("SimSun", PsName(Assert.Single(texts).Font));

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        Assert.True(pdf.Length > 1000, "输出 PDF 过小，转换可能失败。");
    }

    [Fact]
    public void Docx_ThemeFonts_ResolveMinorFontsForChineseAndLatin()
    {
        const string stylesXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr>" +
            "<w:rFonts w:asciiTheme=\"minorHAnsi\" w:eastAsiaTheme=\"minorEastAsia\" w:hAnsiTheme=\"minorHAnsi\"/>" +
            "</w:rPr></w:rPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
            "</w:styles>";
        const string themeXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office\">" +
            "<a:themeElements><a:fontScheme name=\"Office\">" +
            "<a:majorFont><a:latin typeface=\"Cambria\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>" +
            "<a:font script=\"Hans\" typeface=\"黑体\"/></a:majorFont>" +
            "<a:minorFont><a:latin typeface=\"Times New Roman\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>" +
            "<a:font script=\"Hans\" typeface=\"宋体\"/></a:minorFont>" +
            "</a:fontScheme></a:themeElements></a:theme>";

        using var docx = RawDocx.Build(
            "<w:p><w:r><w:t>你好World</w:t></w:r></w:p>",
            stylesXml: stylesXml, themeXml: themeXml);
        var texts = LayoutDocx(docx);

        DrawTextCommand chinese = Assert.Single(texts, t => t.Text.Contains("你好"));
        DrawTextCommand latin = Assert.Single(texts, t => t.Text.Contains("World"));
        Assert.Equal("SimSun", PsName(chinese.Font));
        Assert.Equal("TimesNewRomanPSMT", PsName(latin.Font));
    }

    [Fact]
    public void Docx_BoldStyleOverrideFalse_UsesRegularFont()
    {
        const string stylesXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
            "<w:name w:val=\"Normal\"/><w:rPr><w:rFonts w:ascii=\"Arial\"/><w:b/></w:rPr></w:style>" +
            "</w:styles>";
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:b w:val=\"0\"/></w:rPr><w:t>Plain</w:t></w:r></w:p>",
            stylesXml: stylesXml);
        var texts = LayoutDocx(docx);
        Assert.Equal("ArialMT", PsName(Assert.Single(texts).Font));
    }

    [Fact]
    public void Pptx_LatinOnlyFontWithChinese_FallsBackWithoutNotdefGlyphs()
    {
        const string shape =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"T\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr>" +
            "<p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"5080000\" cy=\"1270000\"/></a:xfrm>" +
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>" +
            "<a:rPr lang=\"zh-CN\" sz=\"1800\"><a:latin typeface=\"Arial\"/><a:ea typeface=\"Arial\"/></a:rPr>" +
            "<a:t>Hello 中文</a:t></a:r></a:p></p:txBody></p:sp>";
        using var pptx = RawPptx.Build(shape);

        var options = new ConversionOptions();
        var warnings = new WarningSink();
        var model = PptxParser.Parse(pptx, options, warnings);
        using var fonts = new FontResolver(options);
        var pages = new PptxLayoutEngine(model, fonts, warnings).Layout();
        var texts = pages.SelectMany(p => p.Commands).OfType<DrawTextCommand>()
            .Where(t => t.Text.Contains("中文")).ToList();

        Assert.NotEmpty(texts);
        Assert.All(texts, t =>
        {
            Assert.All(t.Glyphs, g => Assert.NotEqual(0, g.GlyphId));
            Assert.NotEqual("ArialMT", PsName(t.Font));
        });
    }

    [Fact]
    public void Xlsx_LatinOnlyFontWithChinese_FallsBackWithoutNotdefGlyphs()
    {
        const string stylesXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Arial\"/></font></fonts>" +
            "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill></fills>" +
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
            "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs>" +
            "</styleSheet>";
        using var xlsx = RawXlsx.Build(
            "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\" s=\"0\"><is><t>中文与Latin</t></is></c></row></sheetData>",
            new RawXlsxOptions(StylesXml: stylesXml));

        var options = new ConversionOptions();
        var warnings = new Transtopdf.Xlsx.WarningSink();
        var model = Transtopdf.Xlsx.XlsxParser.Parse(xlsx, options, warnings);
        using var fonts = new FontResolver(options);
        var pages = new Transtopdf.Xlsx.XlsxLayoutEngine(model, fonts, warnings).Layout();
        var texts = pages.SelectMany(p => p.Commands).OfType<DrawTextCommand>().ToList();

        DrawTextCommand chinese = Assert.Single(texts, t => t.Text.Contains('中'));
        DrawTextCommand latin = Assert.Single(texts, t => t.Text.Contains("Latin"));
        Assert.All(chinese.Glyphs, g => Assert.NotEqual(0, g.GlyphId));
        Assert.NotEqual("ArialMT", PsName(chinese.Font));
        Assert.Equal("ArialMT", PsName(latin.Font));
    }

    [Fact]
    public void PdfWriter_FontGroupWithOnlyNotdefGlyphs_DoesNotThrow()
    {
        var options = new ConversionOptions();
        using var resolver = new FontResolver(options);
        FontSource arial = resolver.Resolve("Arial");
        var glyphs = resolver.Shape("中文", arial);
        Assert.NotEmpty(glyphs);
        Assert.All(glyphs, g => Assert.Equal(0, g.GlyphId));

        var page = new PdfPage(595, 842, new DrawCommand[]
        {
            new DrawTextCommand(50, 700, "中文", glyphs, arial, 12, PdfColor.Black)
        });
        byte[] pdf = PdfWriter.Write(new[] { page }, new PdfWriterOptions());
        Assert.True(pdf.Length > 500, "仅含 .notdef 的字体组也应输出可解析的 PDF。");
    }
}

using Transtopdf.Core;
using Transtopdf.Docx;
using Transtopdf.Pdf;
using Transtopdf.Pptx;
using System.IO.Compression;
using System.Text;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 字体解析与脚本回退回归测试：多词家族名、粗/斜体变体、TTC face 精确匹配、
/// CJK 回退、DOCX 中西文字体分离与主题字体、空字形组子集化。
/// 依赖本机 Windows 字体（simhei.ttf / simsun.ttc / arial.ttf / times.ttf / msyh.ttc）。
/// </summary>
[Collection("Pdfium")]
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

    /// <summary>取出 PDF 中 FlateDecode 内容流明文（以 BT 开头的文本绘制流），用于断言文本矩阵等指令。</summary>
    private static string ExtractContentStreams(byte[] pdf)
    {
        var sb = new StringBuilder();
        byte[] start = Encoding.ASCII.GetBytes("\nstream\n");
        byte[] end = Encoding.ASCII.GetBytes("\nendstream");
        int pos = 0;
        while ((pos = Find(pdf, start, pos)) >= 0)
        {
            int from = pos + start.Length;
            int to = Find(pdf, end, from);
            if (to < 0) break;
            try
            {
                using var input = new MemoryStream(pdf, from, to - from);
                using var zlib = new ZLibStream(input, CompressionMode.Decompress);
                using var output = new MemoryStream();
                zlib.CopyTo(output);
                string text = Encoding.Latin1.GetString(output.ToArray());
                if (text.Contains("BT\n", StringComparison.Ordinal)) sb.Append(text);
            }
            catch (InvalidDataException)
            {
                // 非 Flate 流（如未压缩对象或图像字节）跳过
            }
            pos = to + 1;
        }
        return sb.ToString();

        static int Find(byte[] haystack, byte[] needle, int startIndex)
        {
            int limit = haystack.Length - needle.Length;
            for (int i = startIndex; i <= limit; i++)
            {
                int j = 0;
                while (j < needle.Length && haystack[i + j] == needle[j]) j++;
                if (j == needle.Length) return i;
            }
            return -1;
        }
    }

    [Fact]
    public void ResolveItalic_SyntheticFlagOnlyWhenFontLacksItalicGlyphs()
    {
        using var resolver = new FontResolver(new ConversionOptions());

        // 字体自带斜体字形（ariali.ttf）：直接倾斜字形，不再合成
        FontSource arialItalic = resolver.Resolve("Arial", italic: true);
        Assert.Equal("Arial-ItalicMT", PsName(arialItalic));
        Assert.True(arialItalic.Italic);
        Assert.False(arialItalic.SyntheticItalic);

        // SimHei / 宋体没有斜体变体：请求斜体回落到常规文件，需合成斜体
        FontSource simHeiItalic = resolver.Resolve("SimHei", italic: true);
        Assert.Equal("SimHei", PsName(simHeiItalic));
        Assert.True(simHeiItalic.Italic);
        Assert.True(simHeiItalic.SyntheticItalic);

        Assert.False(resolver.Resolve("SimHei").SyntheticItalic);
        Assert.True(resolver.Resolve("宋体", italic: true).SyntheticItalic);
    }

    [Fact]
    public void Docx_ItalicWithSyntheticFont_SkewsTextMatrixAndKeepsRunsSeparate()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:t>正体</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>斜体</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        DrawTextCommand plain = Assert.Single(texts, t => t.Text == "正体");
        DrawTextCommand italic = Assert.Single(texts, t => t.Text == "斜体");
        Assert.False(plain.Font.SyntheticItalic);
        Assert.True(italic.Font.SyntheticItalic);

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string content = ExtractContentStreams(pdf.ToArray());
        Assert.Contains("1 0 0.213 1", content); // 合成斜体：文本矩阵斜切 tan(12°)
        Assert.Contains("1 0 0 1", content);     // 相邻正体不斜切
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("斜体", extracted);
    }

    [Fact]
    public void Docx_ItalicWithRealItalicFont_DoesNotSynthesizeSkew()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:i/></w:rPr>" +
            "<w:t>Italic</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        DrawTextCommand italic = Assert.Single(texts);
        Assert.Equal("Arial-ItalicMT", PsName(italic.Font));
        Assert.False(italic.Font.SyntheticItalic);

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        Assert.DoesNotContain("1 0 0.213 1", ExtractContentStreams(pdf.ToArray()));
    }

    [Fact]
    public void ResolveBold_SyntheticFlagOnlyWhenFontLacksBoldGlyphs()
    {
        using var resolver = new FontResolver(new ConversionOptions());

        // 字体自带粗体变体：使用粗体文件，不再合成描边
        FontSource arialBold = resolver.Resolve("Arial", bold: true);
        Assert.Equal("Arial-BoldMT", PsName(arialBold));
        Assert.False(arialBold.SyntheticBold);
        FontSource yaheiBold = resolver.Resolve("微软雅黑", bold: true);
        Assert.Equal("MicrosoftYaHei-Bold", PsName(yaheiBold));
        Assert.False(yaheiBold.SyntheticBold);

        // SimHei / 宋体没有粗体变体：请求粗体回落到常规文件，需合成粗体
        FontSource simHeiBold = resolver.Resolve("SimHei", bold: true);
        Assert.Equal("SimHei", PsName(simHeiBold));
        Assert.True(simHeiBold.SyntheticBold);
        FontSource simSunBold = resolver.Resolve("宋体", bold: true);
        Assert.Equal("SimSun", PsName(simSunBold));
        Assert.True(simSunBold.SyntheticBold);

        Assert.False(resolver.Resolve("SimHei").SyntheticBold);
    }

    [Fact]
    public void Docx_SyntheticBold_UsesFillStrokeModeAndKeepsBoldRunsSeparate()
    {
        // 相邻的常规与粗体 run 解析到同一字体文件（SimHei），仍不得合并为同一条绘制指令，否则粗体丢失
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>常规</w:t></w:r>" +
            "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>加粗</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        DrawTextCommand plain = Assert.Single(texts, t => t.Text == "常规");
        DrawTextCommand bold = Assert.Single(texts, t => t.Text == "加粗");
        Assert.False(plain.Font.SyntheticBold);
        Assert.True(bold.Font.SyntheticBold);

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string content = ExtractContentStreams(pdf.ToArray());
        Assert.Contains("q\nBT", content); // 合成粗体块用 q/Q 包裹以恢复 Tr 与线宽
        Assert.Contains("2 Tr", content);  // 文本渲染模式 2：填充+描边
        Assert.Contains("ET\nQ", content);
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("常规", extracted);
        Assert.Contains("加粗", extracted);
    }

    [Fact]
    public void Docx_BoldWithRealBoldFont_DoesNotUseSyntheticStroke()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Microsoft YaHei\" w:hAnsi=\"Microsoft YaHei\" " +
            "w:eastAsia=\"Microsoft YaHei\"/><w:b/></w:rPr><w:t>加粗中文Bold</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        Assert.All(texts, t => Assert.False(t.Font.SyntheticBold));
        Assert.Contains(texts, t => PsName(t.Font) == "MicrosoftYaHei-Bold");

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        Assert.DoesNotContain("2 Tr", ExtractContentStreams(pdf.ToArray()));
    }

    [Fact]
    public void ResolveSymbol_Wingdings2Checkbox_UsesFontOrUnicodeMapping()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        bool wingdings2Installed = File.Exists(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "wingding2.ttf"));

        var checkedBox = resolver.ResolveSymbol("Wingdings 2", 0xF052);
        var emptyBox = resolver.ResolveSymbol("Wingdings 2", 0xF0A3);
        Assert.NotNull(checkedBox);
        Assert.NotNull(emptyBox);

        // 未装 Wingdings 2 的机器上映射为 Unicode（☑ / ⬜），字形来自带该符号的系统字体
        Assert.Equal(wingdings2Installed ? "\uF052" : "\u2611", checkedBox!.Value.Text);
        Assert.Equal(wingdings2Installed ? "\uF0A3" : "\u2B1C", emptyBox!.Value.Text);
        Assert.True(resolver.SupportsCodePoint(checkedBox.Value.Font, char.ConvertToUtf32(checkedBox.Value.Text, 0)));
        Assert.True(resolver.SupportsCodePoint(emptyBox.Value.Font, char.ConvertToUtf32(emptyBox.Value.Text, 0)));

        // 无映射的未知符号返回 null（调用方告警跳过，而非输出 .notdef）
        Assert.Null(resolver.ResolveSymbol("Wingdings 2", 0x0041));
        Assert.Null(resolver.ResolveSymbol("Some Unknown Font", 0xF999));
    }

    [Fact]
    public void Docx_Wingdings2Boxes_RenderVisibleGlyphsAndSurviveExtraction()
    {
        using var docx = RawDocx.Build(
            "<w:p><w:r><w:sym w:font=\"Wingdings 2\" w:char=\"F052\"/><w:t>已选</w:t></w:r>" +
            "<w:r><w:sym w:font=\"Wingdings 2\" w:char=\"F0A3\"/><w:t>未选</w:t></w:r></w:p>");
        var texts = LayoutDocx(docx);
        Assert.DoesNotContain(texts, t => t.Glyphs.Any(g => g.GlyphId == 0));

        var symbolTexts = texts.Where(t =>
            t.Text.Contains('\uF052') || t.Text.Contains('\u2611') ||
            t.Text.Contains('\uF0A3') || t.Text.Contains('\u2B1C')).ToList();
        Assert.Equal(2, symbolTexts.Count);

        docx.Position = 0;
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("已选", extracted);
        Assert.Contains("未选", extracted);
        foreach (var symbol in symbolTexts)
            Assert.True(extracted.IndexOf(symbol.Text, StringComparison.Ordinal) >= 0,
                $"抽取文本应包含符号字符 {symbol.Text}，实际：{extracted}");
    }

    [Fact]
    public void Resolve_PathLikeFamilyName_DoesNotEscapeFontDirectory()
    {
        using var fonts = new FontResolver(new ConversionOptions());
        FontSource fallback = fonts.Resolve("../../../../Windows/Fonts/simfang.ttf");
        Assert.Equal(fonts.Resolve("SimHei").Data, fallback.Data);
    }
}

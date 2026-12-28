using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 4 纯文本（TXT）转换测试：编码探测（UTF-8/UTF-16/UTF-32/GB18030）、换行统一与控制字符清理、
/// 默认版式坐标（A4/1 英寸边距/10.5pt/1.5 倍行距）、中英字体回退、折行（英文按词/中文按字/超长 token 强拆）、
/// 制表位、换页符、自动分页与安全上限。
/// </summary>
[Collection("Pdfium")]
public sealed class TxtConverterTests
{
    private static (PlainTextModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(
        byte[] bytes, ConversionOptions? options = null)
    {
        options ??= new ConversionOptions();
        var warnings = new WarningSink();
        var model = PlainTextParser.Parse(new MemoryStream(bytes), warnings);
        using var fonts = new FontResolver(options);
        var layout = new PlainTextLayoutEngine(model, fonts, warnings, options);
        return (model, layout.Layout().ToList(), warnings);
    }

    private static (PlainTextModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(
        string text, ConversionOptions? options = null)
        => ParseAndLayout(new UTF8Encoding(false).GetBytes(text), options);

    private static IEnumerable<string> LineTexts(PdfPage page)
        => page.Commands.OfType<DrawTextCommand>().Select(c => c.Text);

    [Fact]
    public void Convert_Utf8ChineseAndEnglish_PdfiumExtractsTextAndSubsetsFonts()
    {
        string text = "纯文本转换测试 TXT -> PDF\nHello Transtopdf 2026\n第二行中文内容\n";
        using var input = new MemoryStream(new UTF8Encoding(false).GetBytes(text));
        using var pdf = new MemoryStream();
        TxtConverter.Convert(input, pdf);
        byte[] bytes = pdf.ToArray();

        string extracted = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        string compact = PdfiumHelper.RemoveWhitespace(extracted);
        Assert.Contains("纯文本转换测试TXT->PDF", compact);
        Assert.Contains("HelloTranstopdf2026", compact);
        Assert.Contains("第二行中文内容", compact);

        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        int fontCompressed = PdfiumHelper.ExtractFontStreamCompressedLengths(bytes).Sum();
        Assert.True(fontRaw > 0);
        Assert.InRange(fontCompressed, 1, 200 * 1024);
    }

    [Fact]
    public void ConvertAsync_ProducesReadablePdf()
    {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes("异步转换测试 async ok"));
        using var pdf = new MemoryStream();
        TxtConverter.ConvertAsync(input, pdf).GetAwaiter().GetResult();
        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("异步转换测试", PdfiumHelper.RemoveWhitespace(extracted));
    }

    [Fact]
    public void Parse_EncodingDetection_Utf8_Utf16_Utf32_AndGb18030()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        string sample = "编码探测：中文ABC 123";

        // UTF-8 无 BOM → UTF-8
        var (m1, _, _) = ParseAndLayout(new UTF8Encoding(false).GetBytes(sample));
        Assert.Equal("UTF-8", m1.EncodingName);
        Assert.Equal(sample, Assert.Single(m1.Lines).Text);

        // UTF-8 带 BOM → UTF-8，BOM 不算正文
        var (m2, _, _) = ParseAndLayout(new UTF8Encoding(true).GetBytes(sample));
        Assert.Equal("UTF-8", m2.EncodingName);
        Assert.Equal(sample, Assert.Single(m2.Lines).Text);

        // UTF-16 LE 带 BOM
        var (m3, _, _) = ParseAndLayout(Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(sample)).ToArray());
        Assert.Equal("UTF-16 LE", m3.EncodingName);
        Assert.Equal(sample, Assert.Single(m3.Lines).Text);

        // UTF-16 BE 带 BOM
        byte[] beBytes = new UnicodeEncoding(bigEndian: true, byteOrderMark: true).GetBytes(sample);
        var (m4, _, _) = ParseAndLayout(beBytes);
        Assert.Equal("UTF-16 BE", m4.EncodingName);
        Assert.Equal(sample, Assert.Single(m4.Lines).Text);

        // UTF-16 LE 无 BOM（ASCII 为主时按 NUL 分布识别）
        byte[] noBom16 = new UnicodeEncoding(bigEndian: false, byteOrderMark: false).GetBytes("Hello UTF-16 without BOM\nSecond line");
        var (m5, _, w5) = ParseAndLayout(noBom16);
        Assert.Equal("UTF-16 LE", m5.EncodingName);
        Assert.Equal("Hello UTF-16 without BOM", m5.Lines[0].Text);
        Assert.Equal("Second line", m5.Lines[1].Text);
        Assert.Contains(w5.Items, w => w.Contains("无 BOM") && w.Contains("UTF-16 LE"));

        // UTF-32 LE 带 BOM（GetBytes 不含前导码，需显式拼接 GetPreamble）
        byte[] u32 = Encoding.UTF32.GetPreamble().Concat(Encoding.UTF32.GetBytes("UTF32 内容")).ToArray();
        var (m6, _, w6) = ParseAndLayout(u32);
        Assert.Equal("UTF-32 LE", m6.EncodingName);
        Assert.Equal("UTF32 内容", Assert.Single(m6.Lines).Text);
        Assert.Contains(w6.Items, w => w.Contains("UTF-32 LE"));

        // GB18030（不含任何合法的 UTF-8 编码字节序列）
        byte[] gbBytes = Encoding.GetEncoding("GB18030").GetBytes(sample + "\n第二行：记事本 ANSI");
        var (m7, _, w7) = ParseAndLayout(gbBytes);
        Assert.Equal("GB18030", m7.EncodingName);
        Assert.Equal(sample, m7.Lines[0].Text);
        Assert.Contains("记事本ANSI", m7.Lines[1].Text.Replace(" ", ""));
        Assert.Contains(w7.Items, w => w.Contains("GB18030"));
    }

    [Fact]
    public void Parse_NewLines_FormFeed_ControlChars_AndTrailingNewline()
    {
        // CRLF / 裸 CR 统一为 LF；文末换行不额外产生空行；连续空行保留
        var (m1, _, _) = ParseAndLayout("a\r\nb\rc\n");
        Assert.Equal(new[] { "a", "b", "c" }, m1.Lines.Select(l => l.Text).ToArray());

        var (m2, _, _) = ParseAndLayout("a\n\n");
        Assert.Equal(new[] { "a", "" }, m2.Lines.Select(l => l.Text).ToArray());

        // 换页符：结束当前行并让下一行从新页顶部开始
        var (m3, pages, _) = ParseAndLayout("第一页内容\f第二页内容");
        Assert.Equal(2, pages.Count);
        Assert.Equal("第一页内容", Assert.Single(LineTexts(pages[0])));
        Assert.Equal("第二页内容", Assert.Single(LineTexts(pages[1])));
        Assert.False(m3.Lines[0].StartsNewPage);
        Assert.True(m3.Lines[1].StartsNewPage);

        // 控制字符（含 NUL、SOH、DEL）移除并告警；Tab 保留
        var (m4, _, w4) = ParseAndLayout("A\0B\u0001C\u007FD\tE");
        Assert.Equal("ABCD\tE", Assert.Single(m4.Lines).Text);
        Assert.Contains(w4.Items, w => w.Contains("已移除 3 个不可打印控制字符"));

        // 文首换页符不产生空白第一页
        var (_, pages5, _) = ParseAndLayout("\f首页");
        Assert.Equal(1, pages5.Count);
        Assert.Equal("首页", Assert.Single(LineTexts(pages5[0])));
    }

    [Fact]
    public void Layout_DefaultMetricsAndFontFallback_MatchCoordinates()
    {
        var options = new ConversionOptions { DefaultFontFamily = "Arial" };
        var (_, pages, _) = ParseAndLayout("中文行\nEnglish line\n", options);
        var page = Assert.Single(pages);

        Assert.Equal(PlainTextLayoutEngine.PageWidth, page.Width, 2);
        Assert.Equal(PlainTextLayoutEngine.PageHeight, page.Height, 2);

        var commands = page.Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(2, commands.Count);

        // 首行基线 = 页高 - 上边距 - 字号 × 1.1；第二行再降 1.5 倍行距
        double firstBaseline = PlainTextLayoutEngine.PageHeight - PlainTextLayoutEngine.Margin
            - PlainTextLayoutEngine.DefaultFontSize * 1.1;
        Assert.Equal(PlainTextLayoutEngine.Margin, commands[0].X, 2);
        Assert.Equal(firstBaseline, commands[0].BaselineY, 2);
        Assert.Equal(firstBaseline - PlainTextLayoutEngine.DefaultFontSize * PlainTextLayoutEngine.LineSpacing,
            commands[1].BaselineY, 2);
        Assert.All(commands, c => Assert.Equal(PlainTextLayoutEngine.DefaultFontSize, c.FontSize, 2));

        // 中文回退 SimHei（请求 Arial 无 CJK 字形），英文用 Arial
        Assert.Equal("SimHei", commands[0].Font.FamilyName);
        Assert.Equal("Arial", commands[1].Font.FamilyName);
        Assert.Equal("中文行", commands[0].Text);
        Assert.Equal("English line", commands[1].Text);
    }

    [Fact]
    public void Layout_DefaultFontFamilyWithCjk_KeepsSingleFontForChinese()
    {
        // 缺省 DefaultFontFamily 为 SimHei（自带 CJK），中英统一使用同一字体，单行合并为一条指令
        var (_, pages, _) = ParseAndLayout("中文与 English 混排");
        var cmd = Assert.Single(pages[0].Commands.OfType<DrawTextCommand>());
        Assert.Equal("中文与 English 混排", cmd.Text);
        Assert.Equal("SimHei", cmd.Font.FamilyName);
    }

    [Fact]
    public void Layout_WordWrap_BreaksAtWordBoundary_AndForcesLongTokenSplit()
    {
        // 英文按词折行：每行文本都只由完整单词组成
        string english = string.Join(" ", Enumerable.Repeat("knowledge", 40));
        var (_, pagesEn, _) = ParseAndLayout(english);
        var enCommands = pagesEn[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.True(enCommands.Count > 2, "长英文段落应折成多行");
        foreach (string line in enCommands.Select(c => c.Text.Trim()))
            Assert.Equal("knowledge", Assert.Single(line.Split(' ', StringSplitOptions.RemoveEmptyEntries).Distinct()));
        Assert.Equal(english.Replace(" ", ""), string.Concat(enCommands.Select(c => c.Text)).Replace(" ", ""));

        // 中文逐字折行：100 个汉字（10.5 × 100 = 1050pt）超出 451pt 版心 → 3 行
        string cjk = new string('中', 100);
        var (_, pagesCjk, _) = ParseAndLayout(cjk);
        var cjkCommands = pagesCjk[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(3, cjkCommands.Count);
        Assert.Equal(cjk, string.Concat(cjkCommands.Select(c => c.Text)));

        // 超长无空格 token（URL）按字符强拆，不丢字符
        string url = "https://intranet.example.com/" + new string('a', 300);
        var (_, pagesUrl, _) = ParseAndLayout(url);
        var urlCommands = pagesUrl[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.True(urlCommands.Count > 1);
        Assert.Equal(url, string.Concat(urlCommands.Select(c => c.Text)));
        Assert.StartsWith("https://intranet.example.com/", urlCommands[0].Text);
    }

    [Fact]
    public void Layout_TabExpandsToTabStops_AndPreservesLeadingIndent()
    {
        var (_, pages, _) = ParseAndLayout("\tA\n\t\tB\n    C\n");
        var commands = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(3, commands.Count);
        // 制表位 = 4 个空格宽：一个 Tab → 4 空格，两个 Tab → 8 空格；前导普通空格原样保留
        Assert.StartsWith(new string(' ', 4), commands[0].Text);
        Assert.EndsWith("A", commands[0].Text);
        Assert.StartsWith(new string(' ', 8), commands[1].Text);
        Assert.EndsWith("B", commands[1].Text);
        Assert.Equal("    C", commands[2].Text);
        // 每行都从左边距开始
        Assert.All(commands, c => Assert.Equal(PlainTextLayoutEngine.Margin, c.X, 2));
    }

    [Fact]
    public void Layout_Pagination_SplitsAtPageCapacity_AndStartsNewPageAtTop()
    {
        // 每页 44 行（可用高度 697.89 / 行高 15.75 = 44.3）
        var sb = new StringBuilder();
        for (int i = 1; i <= 100; i++)
            sb.Append("Line ").Append(i.ToString("000")).Append('\n');
        var (_, pages, _) = ParseAndLayout(sb.ToString());
        Assert.Equal(3, pages.Count);
        Assert.Equal(44, pages[0].Commands.Count);
        Assert.Equal(44, pages[1].Commands.Count);
        Assert.Equal(12, pages[2].Commands.Count);

        double firstBaseline = PlainTextLayoutEngine.PageHeight - PlainTextLayoutEngine.Margin
            - PlainTextLayoutEngine.DefaultFontSize * 1.1;
        foreach (var page in pages)
        {
            var first = page.Commands.OfType<DrawTextCommand>().First();
            Assert.Equal(firstBaseline, first.BaselineY, 2);
            Assert.Equal(PlainTextLayoutEngine.Margin, first.X, 2);
        }
        Assert.Equal("Line 001", pages[0].Commands.OfType<DrawTextCommand>().First().Text);
        Assert.Equal("Line 045", pages[1].Commands.OfType<DrawTextCommand>().First().Text);
        Assert.Equal("Line 089", pages[2].Commands.OfType<DrawTextCommand>().First().Text);
    }

    [Fact]
    public void Layout_EmptyInput_ProducesSingleBlankPage_AndBlankLinesOccupyHeight()
    {
        var (_, emptyPages, _) = ParseAndLayout(string.Empty);
        var blank = Assert.Single(emptyPages);
        Assert.Empty(blank.Commands);
        Assert.Equal(PlainTextLayoutEngine.PageWidth, blank.Width, 2);

        // 前导空行与空行间距：第 2 行基线比第 1 行低一个行距，即便第 1 行为空
        var (_, pages, _) = ParseAndLayout("first\n\nthird");
        var commands = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Equal(2, commands.Count);
        double gap = PlainTextLayoutEngine.DefaultFontSize * PlainTextLayoutEngine.LineSpacing;
        Assert.Equal(gap * 2, commands[0].BaselineY - commands[1].BaselineY, 2);
    }

    [Fact]
    public void Parse_SecurityLimits_OversizedInputThrows_LineCapTruncates_PageCapWarns()
    {
        // 超过 50 MB 直接拒绝
        using var huge = new MemoryStream(new byte[PlainTextParser.MaxInputBytes + 1]);
        Assert.Throws<ConversionException>(() => PlainTextParser.Parse(huge, new WarningSink()));

        // 行数超上限截断并告警
        string manyLines = string.Join("\n", Enumerable.Repeat("x", PlainTextParser.MaxLines + 5));
        var model = PlainTextParser.Parse(new MemoryStream(Encoding.UTF8.GetBytes(manyLines)), new WarningSink());
        Assert.Equal(PlainTextParser.MaxLines, model.Lines.Count);

        var capWarnings = new WarningSink();
        var capModel = PlainTextParser.Parse(new MemoryStream(Encoding.UTF8.GetBytes(manyLines)), capWarnings);
        Assert.Contains(capWarnings.Items, w => w.Contains("行数超过安全上限"));

        // 页数超上限（500 页 × 44 行 = 22000 行）截断并告警
        string overflow = new string('\n', 25000);
        var (_, pages, warnings) = ParseAndLayout(overflow);
        Assert.Equal(PlainTextLayoutEngine.MaxPages, pages.Count);
        Assert.Contains(warnings.Items, w => w.Contains("500 页上限"));
        Assert.NotNull(capModel);
    }
}

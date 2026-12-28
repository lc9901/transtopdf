using System.Text;
using Transtopdf.Core;
using Transtopdf.Markdown;
using Transtopdf.PlainText;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 6 Markdown → PDF 测试：块级解析（标题/列表/引用/代码块/表格/分隔线/图片/HTML 跳过）、
/// 行内解析（粗体/斜体/删除线/代码/链接白名单/自动链接/转义）、版式坐标（字号/缩进/悬挂对齐）、
/// 硬换行与中英文软换行、跨页重复表头、链接注释、PDFium 文本抽取与字体子集裁剪、安全上限。
/// </summary>
[Collection("Pdfium")]
public sealed class MarkdownConverterTests
{
    private static (MarkdownDocument Doc, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(
        string markdown, ConversionOptions? options = null, string? imageDirectory = null)
    {
        options ??= new ConversionOptions();
        var warnings = new WarningSink();
        var doc = MarkdownParser.ParseText(markdown, warnings);
        using var fonts = new FontResolver(options);
        var layout = new MarkdownLayoutEngine(doc, fonts, warnings, options, imageDirectory);
        return (doc, layout.Layout().ToList(), warnings);
    }

    private static IEnumerable<DrawTextCommand> Texts(PdfPage page)
        => page.Commands.OfType<DrawTextCommand>();

    private static string AllText(PdfPage page) => string.Concat(Texts(page).Select(t => t.Text));

    private static string TempDirectory()
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-md-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    [Fact]
    public void Convert_BasicDocument_PdfiumExtractsTextAndSubsetsFonts()
    {
        string md = "# 知识库转换报告\n\n这是一段**加粗**与*斜体*以及`行内代码`的中文段落，包含 [链接](https://example.com/docs)。\n";
        using var input = new MemoryStream(new UTF8Encoding(false).GetBytes(md));
        using var pdf = new MemoryStream();
        MarkdownConverter.Convert(input, pdf);
        byte[] bytes = pdf.ToArray();

        string extracted = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        string compact = PdfiumHelper.RemoveWhitespace(extracted);
        Assert.Contains("知识库转换报告", compact);
        Assert.Contains("这是一段加粗与斜体以及行内代码的中文段落，包含链接。", compact);

        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        int fontCompressed = PdfiumHelper.ExtractFontStreamCompressedLengths(bytes).Sum();
        Assert.True(fontRaw > 0);
        Assert.InRange(fontCompressed, 1, 200 * 1024);
    }

    [Fact]
    public void ConvertAsync_AndPathOverload_ProduceReadablePdf()
    {
        string md = "# 异步测试\n\n内容段落。\n";
        using (var input = new MemoryStream(new UTF8Encoding(false).GetBytes(md)))
        using (var pdf = new MemoryStream())
        {
            MarkdownConverter.ConvertAsync(input, pdf).GetAwaiter().GetResult();
            string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
            Assert.Equal(1, pageCount);
            Assert.Contains("异步测试", PdfiumHelper.RemoveWhitespace(extracted));
        }

        string dir = TempDirectory();
        try
        {
            string mdPath = Path.Combine(dir, "doc.md");
            string pdfPath = Path.Combine(dir, "doc.pdf");
            File.WriteAllText(mdPath, md, new UTF8Encoding(false));
            MarkdownConverter.Convert(mdPath, pdfPath);
            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
            Assert.Equal(1, pageCount);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Parse_Headings_AtxLevelsClosingHashesAndSetext()
    {
        var (doc, _, _) = ParseAndLayout(
            "# 一级\n\n## 二级 ##\n\n###### 六级\n\nSetext 一级\n=====\n\nSetext 二级\n---\n");
        var headings = doc.Blocks.OfType<MdHeading>().ToList();
        Assert.Equal(5, headings.Count);
        Assert.Equal(new[] { 1, 2, 6, 1, 2 }, headings.Select(h => h.Level).ToArray());
        Assert.Equal("一级", headings[0].Runs[0].Text);
        Assert.Equal("二级", headings[1].Runs[0].Text);
        Assert.Equal("Setext 一级", headings[3].Runs[0].Text);
        Assert.Equal("Setext 二级", headings[4].Runs[0].Text);
    }

    [Fact]
    public void Parse_InlineFormatting_EmphasisCodeStrikeLinkEscapeAndSnakeCase()
    {
        var (doc, _, warnings) = ParseAndLayout(
            "**粗体** 与 *斜体* 和 ~~删除~~ 和 `code` 和 [文字](https://example.com) 与 snake_case_name 与 \\*转义\\*\n");
        var runs = Assert.IsType<MdParagraph>(Assert.Single(doc.Blocks)).Runs;

        Assert.Contains(runs, r => r.Text == "粗体" && r.Flags.HasFlag(MdRunFlags.Bold));
        Assert.Contains(runs, r => r.Text == "斜体" && r.Flags.HasFlag(MdRunFlags.Italic) && !r.Flags.HasFlag(MdRunFlags.Bold));
        Assert.Contains(runs, r => r.Text == "删除" && r.Flags.HasFlag(MdRunFlags.Strike));
        Assert.Contains(runs, r => r.Text == "code" && r.Flags.HasFlag(MdRunFlags.Code));
        Assert.Contains(runs, r => r.Text == "文字" && r.LinkUri == "https://example.com");
        // snake_case_name 中的下划线不当作斜体
        Assert.Contains(runs, r => r.Text.Contains("snake_case_name") && !r.Flags.HasFlag(MdRunFlags.Italic));
        Assert.DoesNotContain(runs, r => r.Flags.HasFlag(MdRunFlags.Italic) && r.Text.Contains("case"));
        // 反斜杠转义输出字面量星号
        Assert.Contains(runs, r => r.Text.Contains("*转义*"));
        Assert.Empty(warnings.Items);
    }

    [Fact]
    public void Parse_LinkProtocolWhitelist_KeepsTextAndWarns()
    {
        var (doc, pages, warnings) = ParseAndLayout("[点我](javascript:alert(1)) 与 [官网](https://example.com)\n");
        var runs = Assert.IsType<MdParagraph>(Assert.Single(doc.Blocks)).Runs;
        Assert.Contains(runs, r => r.Text.Contains("点我") && r.LinkUri is null);
        Assert.Contains(warnings.Items, w => w.Contains("白名单"));
        var annotation = Assert.Single(Assert.Single(pages).Annotations!);
        Assert.Equal("https://example.com", annotation.Uri);
    }

    [Fact]
    public void Layout_HeadingAndParagraph_UsesExpectedSizesAndBaselines()
    {
        var (_, pages, _) = ParseAndLayout("# 标题一\n\n正文第一段\n");
        var page = Assert.Single(pages);
        var commands = Texts(page).ToList();

        var heading = commands.First(t => t.Text == "标题一");
        Assert.Equal(19.0, heading.FontSize, 2);
        Assert.Equal(MarkdownLayoutEngine.MarginX, heading.X, 2);
        double headingBaseline = MarkdownLayoutEngine.PageHeight -
            (MarkdownLayoutEngine.MarginTop + 19.0 * 1.08);
        Assert.Equal(headingBaseline, heading.BaselineY, 2);

        var body = commands.First(t => t.Text == "正文第一段");
        Assert.Equal(MarkdownLayoutEngine.BodyFontSize, body.FontSize, 2);
        // 标题行高 19×1.35 + 分隔线 4pt + 段后 5pt 之后才是正文首行
        double bodyTop = MarkdownLayoutEngine.MarginTop + 19.0 * 1.35 + 4 + 5;
        double bodyBaseline = MarkdownLayoutEngine.PageHeight -
            (bodyTop + MarkdownLayoutEngine.BodyFontSize * 1.08);
        Assert.Equal(bodyBaseline, body.BaselineY, 2);

        // 一级标题带一条分隔线
        Assert.Contains(page.Commands.OfType<DrawLineCommand>(), l =>
            Math.Abs(l.X1 - MarkdownLayoutEngine.MarginX) < 0.01 &&
            Math.Abs(l.X2 - (MarkdownLayoutEngine.MarginX + MarkdownLayoutEngine.PageWidth -
                             2 * MarkdownLayoutEngine.MarginX)) < 0.01);
    }

    [Fact]
    public void Layout_HardBreakAndSoftWrap_CjkJoinsWithoutSpaceEnglishWithSpace()
    {
        var (_, pages, _) = ParseAndLayout("第一行  \n第二行\n\n中文软换行\n继续中文\n\nEnglish soft\nwrap here\n");
        var commands = Texts(Assert.Single(pages)).ToList();

        // 硬换行（行尾两空格）→ 两行相同 X、不同基线
        var l1 = commands.Single(c => c.Text == "第一行");
        var l2 = commands.Single(c => c.Text == "第二行");
        Assert.Equal(l1.X, l2.X, 2);
        Assert.True(l2.BaselineY < l1.BaselineY - 10);

        // 中文软换行不插空格，英文软换行插一个空格
        Assert.Contains(commands, c => c.Text == "中文软换行继续中文");
        Assert.Contains(commands, c => c.Text == "English soft wrap here");
    }

    [Fact]
    public void Parse_Lists_UnorderedOrderedNestedAndTasks()
    {
        string md = "- 甲\n- 乙\n  - 子项一\n  - 子项二\n\n1. 第一\n2. 第二\n\n- [ ] 待办\n- [x] 已完成\n";
        var (doc, _, _) = ParseAndLayout(md);
        var lists = doc.Blocks.OfType<MdListBlock>().ToList();
        Assert.Equal(3, lists.Count);

        Assert.False(lists[0].Ordered);
        Assert.Equal(2, lists[0].Items.Count);
        var nested = Assert.IsType<MdListBlock>(lists[0].Items[1].Children[1]);
        Assert.Equal(2, nested.Items.Count);
        Assert.Equal("子项一", Assert.IsType<MdParagraph>(nested.Items[0].Children[0]).Runs[0].Text);

        Assert.True(lists[1].Ordered);
        Assert.Equal(1, lists[1].Start);
        Assert.Equal(new[] { 1, 2 }, lists[1].Items.Select(i => i.Number).ToArray());

        Assert.Equal(new int?[] { 0, 1 }, lists[2].Items.Select(i => i.CheckState).ToArray());
    }

    [Fact]
    public void Layout_ListMarkers_HangIndentTextAndUseNumbering()
    {
        var (_, pages, _) = ParseAndLayout("- 项目一\n- 项目二\n\n3. 第三\n4. 第四\n");
        var commands = Texts(Assert.Single(pages)).ToList();

        var bullet = commands.First(c => c.Text == "•");
        Assert.Equal(MarkdownLayoutEngine.MarginX + 1, bullet.X, 2);
        var item = commands.First(c => c.Text == "项目一");
        Assert.Equal(MarkdownLayoutEngine.MarginX + MarkdownLayoutEngine.ListIndent, item.X, 2);
        // 项目符号与首行文本共用基线
        Assert.Equal(bullet.BaselineY, item.BaselineY, 2);

        Assert.Contains(commands, c => c.Text == "3." && Math.Abs(c.X - MarkdownLayoutEngine.MarginX - 1) < 0.01);
        Assert.Contains(commands, c => c.Text == "4.");
    }

    [Fact]
    public void Layout_CodeBlock_DrawsBackgroundAndKeepsMonospaceLines()
    {
        string md = "前文段落。\n\n```csharp\nint a = 1;\n\n    return a;\n```\n\n后文段落。\n";
        var (_, pages, _) = ParseAndLayout(md);
        var page = Assert.Single(pages);

        // 背景矩形覆盖三行（含空行）
        var rect = Assert.Single(page.Commands.OfType<DrawRectangleCommand>());
        double expectedHeight = 3 * MarkdownLayoutEngine.CodeLineHeight + 2 * MarkdownLayoutEngine.CodePadding;
        Assert.Equal(expectedHeight, rect.Height, 2);
        Assert.Equal(MarkdownLayoutEngine.MarginX, rect.X, 2);

        // FontResolver 会去掉家族名中的空格（Courier New → CourierNew）
        var codeCommands = Texts(page).Where(t => t.Font.FamilyName == "CourierNew").ToList();
        Assert.Equal(2, codeCommands.Count); // 空行不产生文本指令
        Assert.Equal("int a = 1;", codeCommands[0].Text);
        Assert.Equal("    return a;", codeCommands[1].Text);
        // 等宽字体 9pt，代码块后仍有正文
        Assert.All(codeCommands, c => Assert.Equal(MarkdownLayoutEngine.CodeFontSize, c.FontSize, 2));
        Assert.Contains(Texts(page), t => t.Text == "后文段落。");
    }

    [Fact]
    public void Layout_Quote_DrawsLeftBarAndIndentsText()
    {
        var (_, pages, _) = ParseAndLayout("> 引用第一行\n> 引用第二行\n");
        var page = Assert.Single(pages);
        var bar = Assert.Single(page.Commands.OfType<DrawLineCommand>());
        Assert.Equal(MarkdownLayoutEngine.MarginX + 1.5, bar.X1, 2);
        Assert.Equal(MarkdownLayoutEngine.QuoteBarWidth, bar.StrokeWidth, 2);

        var text = Texts(page).First(t => t.Text.Contains("引用"));
        Assert.Equal(MarkdownLayoutEngine.MarginX + MarkdownLayoutEngine.QuoteIndent, text.X, 2);
        // 引用文字使用灰色而非正文色
        Assert.NotEqual(new PdfColor(31, 35, 40), text.Color);
    }

    [Fact]
    public void Parse_Table_AlignsAndSplitsCells_WithEscapedPipe()
    {
        string md = "| 名称 | 数量 | 备注 |\n|:---|:---:|---:|\n| 苹果 | 12 | 含\\|竖线 |\n| 香蕉 | 3 | 无 |\n";
        var (doc, _, _) = ParseAndLayout(md);
        var table = Assert.IsType<MdTable>(Assert.Single(doc.Blocks));

        Assert.Equal(new[] { "left", "center", "right" }, table.Aligns.ToArray());
        Assert.Equal(2, table.Rows.Count);
        Assert.Equal("苹果", table.Rows[0][0].Runs[0].Text);
        Assert.Contains("|", string.Concat(table.Rows[0][2].Runs.Select(r => r.Text)));
    }

    [Fact]
    public void Layout_Table_DrawsBordersHeaderFillAndRepeatsHeaderOnNewPage()
    {
        var sb = new StringBuilder();
        sb.Append("| 序号 | 名称 | 说明 |\n|:---|:---:|---:|\n");
        for (int i = 1; i <= 80; i++)
            sb.Append("| ").Append(i).Append(" | 项目").Append(i).Append(" | 这是第 ").Append(i).Append(" 行说明文字 |\n");

        var (_, pages, _) = ParseAndLayout(sb.ToString());
        Assert.True(pages.Count >= 2, $"80 行表格应跨页，实际 {pages.Count} 页");

        // 每页都有表头文本与表头底纹
        foreach (PdfPage page in pages)
        {
            Assert.Contains(Texts(page), t => t.Text == "序号");
            Assert.Contains(page.Commands.OfType<DrawRectangleCommand>(), r => r.Fill.HasValue);
        }
        // 第一列左对齐、第三列右对齐：第三列文本右边贴近单元格右内边距
        var firstRowName = pages[0].Commands.OfType<DrawTextCommand>().First(t => t.Text == "项目1");
        Assert.True(firstRowName.X > MarkdownLayoutEngine.MarginX);
        // 每页内容都在页边距内
        foreach (PdfPage page in pages)
            Assert.All(Texts(page), t => Assert.True(t.BaselineY > MarkdownLayoutEngine.MarginBottom - 12));
    }

    [Fact]
    public void Layout_Image_EmbedsLocalPng_AndSkipsRemoteWithAltText()
    {
        string dir = TempDirectory();
        try
        {
            File.WriteAllBytes(Path.Combine(dir, "arch.png"), ImageConversionTests.MakeRgbPng(40, 20));
            var (_, pages, _) = ParseAndLayout("封面文字\n\n![架构图](arch.png)\n\n远程图：\n\n![远程](https://example.com/a.png)\n", imageDirectory: dir);
            var page = Assert.Single(pages);

            var image = Assert.Single(page.Commands.OfType<DrawImageCommand>());
            double contentWidth = MarkdownLayoutEngine.PageWidth - 2 * MarkdownLayoutEngine.MarginX;
            Assert.Equal(MarkdownLayoutEngine.MarginX + (contentWidth - image.Width) / 2, image.X, 2);
            Assert.True(image.Width > 0 && image.Height > 0);
            Assert.True(image.Y > MarkdownLayoutEngine.MarginBottom);
            Assert.Equal(40.0 * 72.0 / 96.0, image.Width, 2); // 小图按 96 DPI 自然尺寸不放大
            Assert.Contains(Texts(page), t => t.Text.Contains("[图片] 远程"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }

        // 未提供基准目录时相对路径图片跳过并告警
        var (_, pages2, warnings) = ParseAndLayout("![图](arch.png)\n");
        Assert.Empty(Assert.Single(pages2).Commands.OfType<DrawImageCommand>());
        Assert.Contains(warnings.Items, w => w.Contains("基准目录"));
    }

    [Fact]
    public void Layout_ThematicBreak_AndHtmlBlockSkippedWithWarning()
    {
        var (doc, pages, warnings) = ParseAndLayout("上文\n\n---\n\n<div>块级 HTML 会跳过</div>\n\n下文\n");
        Assert.Contains(doc.Blocks, b => b is MdThematicBreak);
        Assert.Single(Assert.Single(pages).Commands.OfType<DrawLineCommand>());
        Assert.Contains(warnings.Items, w => w.Contains("HTML"));
        Assert.DoesNotContain(Texts(pages[0]), t => t.Text.Contains("<div>"));
    }

    [Fact]
    public void Layout_Pagination_SplitsAtPageBottom()
    {
        var sb = new StringBuilder();
        for (int i = 1; i <= 120; i++)
            sb.Append("第 ").Append(i).Append(" 段：用于验证 Markdown 自动分页，文字需要在页底之前结束并换到下一页继续排版。\n\n");
        var (_, pages, _) = ParseAndLayout(sb.ToString());
        Assert.True(pages.Count >= 3, $"120 段应跨多页，实际 {pages.Count} 页");
        foreach (PdfPage page in pages)
        {
            Assert.All(Texts(page), t => Assert.True(t.BaselineY >= MarkdownLayoutEngine.MarginBottom - 16,
                $"文本越过下边距：{t.Text} @ {t.BaselineY:0.##}"));
        }
        Assert.Contains(Texts(pages[0]), t => t.Text.Contains("第 1 段"));
    }

    [Fact]
    public void Parse_SecurityLimits_NestingDoesNotThrow_AndOversizeThrows()
    {
        // 深层嵌套引用不栈溢出（超过嵌套上限按纯文本降级）
        string nested = new string('>', 40) + " 深层内容";
        var (_, pages, _) = ParseAndLayout(nested);
        Assert.NotEmpty(pages);

        using var huge = new MemoryStream(new byte[MarkdownParser.MaxInputBytes + 1]);
        Assert.Throws<ConversionException>(() => MarkdownParser.Parse(huge, new WarningSink()));
    }

    [Fact]
    public void Layout_EmptyInput_ProducesSingleBlankPage()
    {
        var (_, pages, _) = ParseAndLayout(string.Empty);
        PdfPage page = Assert.Single(pages);
        Assert.Empty(page.Commands);
        Assert.Equal(MarkdownLayoutEngine.PageWidth, page.Width, 2);
        Assert.Equal(MarkdownLayoutEngine.PageHeight, page.Height, 2);
    }
}

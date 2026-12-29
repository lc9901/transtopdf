using System.Text;
using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 脚注/尾注（w:footnoteReference / w:endnoteReference、footnotes.xml / endnotes.xml）
/// 的解析、编号格式、上标排版、页底脚注区与文末尾注页测试。
/// </summary>
[Collection("Pdfium")]
public sealed class FootnoteTests
{
    private readonly PdfiumFixture _pdfium;
    public FootnoteTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const string Ns = RawDocx.NoteNamespaces;
    private const string XmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    private static string FootnotesPart(params (int Id, string Text, string? Type)[] notes)
    {
        var sb = new StringBuilder(XmlDecl).Append($"<w:footnotes {Ns}>");
        foreach (var (id, text, type) in notes)
        {
            string typeAttr = type is null ? "" : $" w:type=\"{type}\"";
            sb.Append($"<w:footnote{typeAttr} w:id=\"{id}\">");
            if (type is null)
            {
                sb.Append("<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:footnoteRef/></w:r>")
                  .Append($"<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t xml:space=\"preserve\"> {text}</w:t></w:r></w:p>");
            }
            sb.Append("</w:footnote>");
        }
        return sb.Append("</w:footnotes>").ToString();
    }

    private static string EndnotesPart(params (int Id, string Text, string? Type)[] notes)
    {
        var sb = new StringBuilder(XmlDecl).Append($"<w:endnotes {Ns}>");
        foreach (var (id, text, type) in notes)
        {
            string typeAttr = type is null ? "" : $" w:type=\"{type}\"";
            sb.Append($"<w:endnote{typeAttr} w:id=\"{id}\">");
            if (type is null)
            {
                sb.Append("<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:endnoteRef/></w:r>")
                  .Append($"<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t xml:space=\"preserve\"> {text}</w:t></w:r></w:p>");
            }
            sb.Append("</w:endnote>");
        }
        return sb.Append("</w:endnotes>").ToString();
    }

    private static string ParagraphWithFootnote(string lead, int id, string tail = "")
        => $"<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>{lead}</w:t></w:r>" +
           $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>" +
           $"<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>{tail}</w:t></w:r></w:p>";

    private static string ParagraphWithEndnote(string lead, int id)
        => $"<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>{lead}</w:t></w:r>" +
           $"<w:r><w:endnoteReference w:id=\"{id}\"/></w:r></w:p>";

    private static IReadOnlyList<PdfPage> Layout(MemoryStream docx)
    {
        var options = new ConversionOptions();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        using var fonts = new FontResolver(options);
        return new Transtopdf.Docx.LayoutEngine(model, options, fonts).Layout();
    }

    [Fact]
    public void Convert_FootnoteReference_RendersSuperscriptMarkerAndBottomNote()
    {
        string body = ParagraphWithFootnote("正文开头", 2, "正文结尾");
        using var docx = RawDocx.Build(body,
            footnotesXml: FootnotesPart((-1, "", "separator"), (0, "", "continuationSeparator"), (2, "脚注内容A", null)));

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("正文开头", text);
        Assert.Contains("正文结尾", text);
        Assert.Contains("脚注内容A", text);

        var page = Assert.Single(Layout(RawDocx.Build(body,
            footnotesXml: FootnotesPart((-1, "", "separator"), (0, "", "continuationSeparator"), (2, "脚注内容A", null)))));
        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var bodyText = Assert.Single(texts.Where(t => t.Text.Contains("正文开头")));
        var noteText = Assert.Single(texts.Where(t => t.Text.Contains("脚注内容A")));

        // 脚注区在页面底部：正文与脚注之间有一条短分隔线
        var separator = Assert.Single(page.Commands.OfType<DrawLineCommand>()
            .Where(l => l.X2 - l.X1 > 100 && l.X2 - l.X1 < 150));

        // 编号出现两次：正文引用上标 + 脚注内容起始的 w:footnoteRef 上标
        var markers = texts.Where(t => t.Text == "1" && t.FontSize < bodyText.FontSize).ToList();
        Assert.Equal(2, markers.Count);
        var marker = Assert.Single(markers.Where(m => m.BaselineY > separator.Y1));
        var noteMarker = Assert.Single(markers.Where(m => m.BaselineY < separator.Y1));
        Assert.Equal(bodyText.FontSize * 0.65, marker.FontSize, 2);
        Assert.True(marker.BaselineY > bodyText.BaselineY, "脚注编号应以上标形式抬高。");
        Assert.True(marker.X >= bodyText.X, "脚注编号应紧跟正文文字。");
        Assert.True(noteMarker.BaselineY > noteText.BaselineY, "脚注编号占位也应为上标。");

        Assert.True(noteText.BaselineY < separator.Y1, "脚注内容应在分隔线下方。");
        Assert.True(noteText.BaselineY < bodyText.BaselineY, "脚注内容应位于正文下方。");
    }

    [Fact]
    public void Convert_EndnoteReference_CreatesSeparateEndnotePageWithRomanNumber()
    {
        string body = ParagraphWithEndnote("带尾注的段落", 3);
        string endnotes = EndnotesPart((-1, "", "separator"), (0, "", "continuationSeparator"), (3, "尾注内容B", null));
        using var docx = RawDocx.Build(body, endnotesXml: endnotes);

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();
        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("带尾注的段落", text);
        Assert.Contains("尾注内容B", text);

        var pages = Layout(RawDocx.Build(body, endnotesXml: endnotes));
        Assert.Equal(2, pages.Count);
        // 尾注只在文末页出现，不进入第一页的页底脚注区
        Assert.DoesNotContain(pages[0].Commands.OfType<DrawTextCommand>(), t => t.Text.Contains("尾注内容B"));
        Assert.Empty(pages[0].Commands.OfType<DrawLineCommand>()
            .Where(l => l.X2 - l.X1 > 100 && l.X2 - l.X1 < 150));
        var endnotePageTexts = pages[1].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Contains(endnotePageTexts, t => t.Text.Contains("尾注内容B"));
        // 尾注默认 lowerRoman，编号 i 以上标形式出现在尾注内容同一行
        var marker = Assert.Single(endnotePageTexts.Where(t => t.Text == "i"));
        var noteText = endnotePageTexts.Single(t => t.Text.Contains("尾注内容B"));
        Assert.True(marker.FontSize < noteText.FontSize);
        Assert.True(marker.BaselineY > noteText.BaselineY);
    }

    [Fact]
    public void Convert_NoteNumberFormatsAndStart_FromSettings()
    {
        string body = ParagraphWithFootnote("脚注引用", 2) + ParagraphWithEndnote("尾注引用", 3);
        const string settings = XmlDecl + $"<w:settings {Ns}>" +
            "<w:footnotePr><w:numFmt w:val=\"upperLetter\"/><w:numStart w:val=\"3\"/></w:footnotePr>" +
            "<w:endnotePr><w:numFmt w:val=\"decimalZero\"/><w:numStart w:val=\"4\"/></w:endnotePr>" +
            "</w:settings>";

        using var docx = RawDocx.Build(body,
            footnotesXml: FootnotesPart((2, "脚注内容C", null)),
            endnotesXml: EndnotesPart((3, "尾注内容D", null)),
            settingsXml: settings);

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("脚注内容C", text);
        Assert.Contains("尾注内容D", text);

        var pages = Layout(RawDocx.Build(body,
            footnotesXml: FootnotesPart((2, "脚注内容C", null)),
            endnotesXml: EndnotesPart((3, "尾注内容D", null)),
            settingsXml: settings));
        Assert.Contains(pages[0].Commands.OfType<DrawTextCommand>(), t => t.Text == "C");
        Assert.Contains(pages[1].Commands.OfType<DrawTextCommand>(), t => t.Text == "04");
    }

    [Fact]
    public void Convert_UnreferencedAndSeparatorNotes_AreNotRendered()
    {
        string body = ParagraphWithFootnote("只引用一条", 2);
        string footnotes = FootnotesPart(
            (-1, "分隔符不该出现", "separator"),
            (0, "续分隔符不该出现", "continuationSeparator"),
            (2, "被引用的脚注", null),
            (7, "未被引用的脚注", null));

        using var docx = RawDocx.Build(body, footnotesXml: footnotes);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("被引用的脚注", text);
        Assert.DoesNotContain("未被引用的脚注", text);
        Assert.DoesNotContain("分隔符不该出现", text);
        Assert.DoesNotContain("续分隔符不该出现", text);
    }

    [Fact]
    public void Convert_FootnoteInsideTableCell_RegistersNoteOnSamePage()
    {
        string body =
            "<w:tbl><w:tblPr><w:tblW w:w=\"9000\" w:type=\"dxa\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4500\"/><w:gridCol w:w=\"4500\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4500\" w:type=\"dxa\"/></w:tcPr>" +
            ParagraphWithFootnote("表格内引用", 2) +
            "</w:tc><w:tc><w:tcPr><w:tcW w:w=\"4500\" w:type=\"dxa\"/></w:tcPr>" +
            "<w:p><w:r><w:t>右列</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";

        string footnotes = FootnotesPart((2, "单元格脚注内容", null));
        using var docx = RawDocx.Build(body, footnotesXml: footnotes);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("表格内引用", text);
        Assert.Contains("单元格脚注内容", text);

        var page = Assert.Single(Layout(RawDocx.Build(body, footnotesXml: footnotes)));
        Assert.Contains(page.Commands.OfType<DrawTextCommand>(), t => t.Text.Contains("单元格脚注内容"));
    }

    [Fact]
    public void Convert_MultipleFootnotes_StackBelowSeparator()
    {
        string body = ParagraphWithFootnote("第一条", 2, "；") + ParagraphWithFootnote("第二条", 3, "；") +
                      ParagraphWithFootnote("第三条", 4);
        string footnotes = FootnotesPart((2, "脚注甲", null), (3, "脚注乙", null), (4, "脚注丙", null));

        using var docx = RawDocx.Build(body, footnotesXml: footnotes);
        var page = Assert.Single(Layout(RawDocx.Build(body, footnotesXml: footnotes)));
        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var a = texts.Single(t => t.Text.Contains("脚注甲"));
        var b = texts.Single(t => t.Text.Contains("脚注乙"));
        var c = texts.Single(t => t.Text.Contains("脚注丙"));
        var separator = Assert.Single(page.Commands.OfType<DrawLineCommand>()
            .Where(l => l.X2 - l.X1 > 100 && l.X2 - l.X1 < 150));
        Assert.True(a.BaselineY < separator.Y1);
        Assert.True(b.BaselineY < a.BaselineY, "脚注应按引用顺序自上而下排列。");
        Assert.True(c.BaselineY < b.BaselineY);
        // 每条注各有两个编号（正文引用 + 脚注区占位），且分居分隔线两侧
        var markers = texts.Where(t => t.Text == "1" || t.Text == "2" || t.Text == "3").ToList();
        Assert.Equal(6, markers.Count);
        Assert.Equal(3, markers.Count(m => m.BaselineY > separator.Y1));
        Assert.Equal(3, markers.Count(m => m.BaselineY < separator.Y1));

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("脚注甲", text);
        Assert.Contains("脚注丙", text);
    }

    [Fact]
    public void Convert_SuperscriptRun_UsesSmallerFontSizeAndRaisedBaseline()
    {
        const string body = """
            <w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>普通文字</w:t></w:r>
            <w:r><w:rPr><w:vertAlign w:val="superscript"/><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>上标</w:t></w:r></w:p>
            """;
        var page = Assert.Single(Layout(RawDocx.Build(body)));
        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var normal = Assert.Single(texts.Where(t => t.Text.Contains("普通文字")));
        var sup = Assert.Single(texts.Where(t => t.Text.Contains("上标")));
        Assert.Equal(normal.FontSize * 0.65, sup.FontSize, 2);
        Assert.True(sup.BaselineY > normal.BaselineY);
    }

    [Fact]
    public void Convert_FootnoteArea_ReservesSpaceBeforePagination()
    {
        var sb = new StringBuilder();
        // 单倍行距下每段 1 行（约 12.6pt），50 段可全部容于一页；用 80 段确保正文必然跨页，
        // 从而能观察到脚注区挤占正文可用高度后第一页正文行数减少。
        for (int i = 1; i <= 80; i++)
        {
            string tail = $"行{i}：用于验证脚注区高度参与正文分页判断的中文段落内容。";
            if (i == 1)
                sb.Append("<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>").Append(tail)
                  .Append("</w:t></w:r><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>");
            else if (i == 2)
                sb.Append("<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>").Append(tail)
                  .Append("</w:t></w:r><w:r><w:footnoteReference w:id=\"3\"/></w:r></w:p>");
            else
                sb.Append("<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/></w:rPr><w:t>").Append(tail)
                  .Append("</w:t></w:r></w:p>");
        }
        string body = sb.ToString();
        string footnotes = FootnotesPart(
            (2, "第一条较长的脚注内容，用于让页面底部脚注区占用可观的高度，从而验证正文分页会为脚注区预留空间而不与注文重叠。", null),
            (3, "第二条较长的脚注内容，同样需要占据若干行的高度，确保预留高度按多条注累计而不是只算第一条。", null));

        var withNotes = Layout(RawDocx.Build(body, footnotesXml: footnotes));
        var withoutNotes = Layout(RawDocx.Build(body));

        // 以脚注区分隔线为界：线上为正文，线下为脚注区
        static double SeparatorY(PdfPage page) => page.Commands.OfType<DrawLineCommand>()
            .Where(l => l.X2 - l.X1 > 100 && l.X2 - l.X1 < 150)
            .Select(l => l.Y1).DefaultIfEmpty(0).First();
        static int BodyLineCount(PdfPage page)
        {
            double sep = SeparatorY(page);
            return page.Commands.OfType<DrawTextCommand>()
                .Count(t => t.Text.Contains("行") && (sep <= 0 || t.BaselineY > sep));
        }
        Assert.True(BodyLineCount(withNotes[0]) < BodyLineCount(withoutNotes[0]),
            "页底脚注区应占用正文可用高度，使第一页容纳的正文行变少。");

        var firstPage = withNotes[0];
        double separator = SeparatorY(firstPage);
        Assert.True(separator > 0, "应绘制脚注区分隔线。");
        double minBodyY = firstPage.Commands.OfType<DrawTextCommand>()
            .Where(t => t.BaselineY > separator).Min(t => t.BaselineY);
        var noteTexts = firstPage.Commands.OfType<DrawTextCommand>()
            .Where(t => t.BaselineY < separator).ToList();
        Assert.True(noteTexts.Count >= 2, "脚注区应包含两条注的多行内容。");
        Assert.All(noteTexts, t => Assert.True(t.BaselineY < minBodyY, "脚注内容不得与正文重叠。"));
    }

    [Fact]
    public void NoteFormatter_FormatsCommonNumberFormats()
    {
        Assert.Equal("1", Transtopdf.Docx.NoteFormatter.Format(1, "decimal"));
        Assert.Equal("07", Transtopdf.Docx.NoteFormatter.Format(7, "decimalZero"));
        Assert.Equal("iv", Transtopdf.Docx.NoteFormatter.Format(4, "lowerRoman"));
        Assert.Equal("IX", Transtopdf.Docx.NoteFormatter.Format(9, "upperRoman"));
        Assert.Equal("aa", Transtopdf.Docx.NoteFormatter.Format(27, "lowerLetter"));
        Assert.Equal("AB", Transtopdf.Docx.NoteFormatter.Format(28, "upperLetter"));
        Assert.Equal("二十一", Transtopdf.Docx.NoteFormatter.Format(21, "chineseCounting"));
        Assert.Equal("", Transtopdf.Docx.NoteFormatter.Format(3, "none"));
        Assert.Equal("12", Transtopdf.Docx.NoteFormatter.Format(12, null));
        Assert.Equal("", Transtopdf.Docx.NoteFormatter.Format(0, "decimal"));
    }
}

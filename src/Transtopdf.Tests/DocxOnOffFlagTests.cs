using Transtopdf.Core;
using Transtopdf.Docx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// OOXML 布尔开关（ST_OnOff：省略 w:val 为真，w:val 为 0/false/off 为假）解析回归。
/// WPS 会给普通段落逐个写出 &lt;w:keepNext w:val="0"/&gt;、&lt;w:keepLines w:val="0"/&gt;、
/// &lt;w:pageBreakBefore w:val="0"/&gt;（真实样本 手工测试文档_04.docx 的 39 个段落全部带），
/// 若只看元素是否存在，会把整篇文档误判为「每段强制分页」（44 页 vs 10 页）。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxOnOffFlagTests
{
    private static DocumentModel Parse(string bodyXml, string? stylesXml = null,
        string? settingsXml = null, string? sectionPropsXml = null)
    {
        using var docx = RawDocx.Build(bodyXml, settingsXml: settingsXml,
            sectionPropsXml: sectionPropsXml, stylesXml: stylesXml);
        return DocxParser.Parse(docx, new ConversionOptions());
    }

    private static string P(string text, string pPr = "")
        => "<w:p><w:pPr>" + pPr + "</w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static ResolvedParagraph ResolveFirst(DocumentModel model)
    {
        var para = Assert.IsType<ParagraphNode>(model.Sections[0].Blocks[0]);
        return new StyleResolver(model.Styles).ResolveParagraph(para);
    }

    private static IReadOnlyList<PdfPage> Layout(string bodyXml)
    {
        using var docx = RawDocx.Build(bodyXml);
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = DocxParser.Parse(docx, options);
        return new LayoutEngine(model, options, fonts).Layout();
    }

    // ---------------- 段落开关 ----------------

    [Fact]
    public void ParagraphOffFlags_ValZero_AreFalse()
    {
        var model = Parse(P("后输入默认密码",
            "<w:keepNext w:val=\"0\"/><w:keepLines w:val=\"0\"/><w:pageBreakBefore w:val=\"0\"/>"));
        var resolved = ResolveFirst(model);
        Assert.False(resolved.KeepNext);
        Assert.False(resolved.KeepLines);
        Assert.False(resolved.PageBreakBefore);
    }

    [Theory]
    [InlineData("", true)]
    [InlineData(" w:val=\"1\"", true)]
    [InlineData(" w:val=\"true\"", true)]
    [InlineData(" w:val=\"on\"", true)]
    [InlineData(" w:val=\"0\"", false)]
    [InlineData(" w:val=\"false\"", false)]
    [InlineData(" w:val=\"off\"", false)]
    public void ParagraphOffFlags_ValForOnOff(string attr, bool expected)
    {
        var model = Parse(P("甲",
            "<w:keepNext" + attr + "/><w:keepLines" + attr + "/><w:pageBreakBefore" + attr + "/>"));
        var resolved = ResolveFirst(model);
        Assert.Equal(expected, resolved.KeepNext);
        Assert.Equal(expected, resolved.KeepLines);
        Assert.Equal(expected, resolved.PageBreakBefore);
    }

    [Fact]
    public void StyleKeepNext_CancelledByExplicitZero()
    {
        const string stylesXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"H\"/>" +
            "<w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/><w:keepLines/><w:pageBreakBefore/></w:pPr></w:style>" +
            "</w:styles>";

        // 仅引用样式：继承样式上的开关
        var inherited = ResolveFirst(Parse(P("甲", "<w:pStyle w:val=\"H\"/>"), stylesXml));
        Assert.True(inherited.KeepNext);
        Assert.True(inherited.KeepLines);
        Assert.True(inherited.PageBreakBefore);

        // 直接格式显式 0：必须覆盖样式继承
        var cancelled = ResolveFirst(Parse(P("甲",
            "<w:pStyle w:val=\"H\"/>" +
            "<w:keepNext w:val=\"0\"/><w:keepLines w:val=\"0\"/><w:pageBreakBefore w:val=\"0\"/>"), stylesXml));
        Assert.False(cancelled.KeepNext);
        Assert.False(cancelled.KeepLines);
        Assert.False(cancelled.PageBreakBefore);
    }

    [Fact]
    public void PageBreakBefore_ValZero_DoesNotStartNewPage()
    {
        // val="0" 的段落紧跟上一段，应仍在同一页
        var single = Layout(P("甲") + P("乙", "<w:pageBreakBefore w:val=\"0\"/>"));
        Assert.Single(single);

        // 省略 val 表示真，应另起一页
        var two = Layout(P("甲") + P("乙", "<w:pageBreakBefore/>"));
        Assert.Equal(2, two.Count);
    }

    // ---------------- 表格行开关 ----------------

    [Theory]
    [InlineData("<w:tblHeader w:val=\"0\"/><w:cantSplit w:val=\"0\"/>", false, false)]
    [InlineData("<w:tblHeader/><w:cantSplit/>", true, true)]
    [InlineData("<w:tblHeader w:val=\"1\"/><w:cantSplit w:val=\"true\"/>", true, true)]
    public void TableRowFlags_ValForOnOff(string trPr, bool header, bool cantSplit)
    {
        string body =
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid>" +
            "<w:tr><w:trPr>" + trPr + "</w:trPr>" +
            "<w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        var model = Parse(body);
        var table = Assert.IsType<TableNode>(model.Sections[0].Blocks[0]);
        Assert.Equal(header, table.Rows[0].IsHeader);
        Assert.Equal(cantSplit, table.Rows[0].CantSplit);
    }

    // ---------------- 节与文档级开关 ----------------

    [Fact]
    public void TitlePg_ValZero_NotDifferentFirstPage()
    {
        var off = Parse(P("甲"), sectionPropsXml: "<w:titlePg w:val=\"0\"/>");
        Assert.False(off.Sections[0].DifferentFirstPage);

        var on = Parse(P("甲"), sectionPropsXml: "<w:titlePg/>");
        Assert.True(on.Sections[0].DifferentFirstPage);
    }

    [Theory]
    [InlineData("<w:evenAndOddHeaders w:val=\"0\"/>", false)]
    [InlineData("<w:evenAndOddHeaders/>", true)]
    [InlineData("<w:evenAndOddHeaders w:val=\"1\"/>", true)]
    public void EvenAndOddHeaders_ValForOnOff(string element, bool expected)
    {
        string settingsXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:defaultTabStop w:val=\"360\"/>" + element + "</w:settings>";
        var model = Parse(P("甲"), settingsXml: settingsXml);
        Assert.Equal(18, model.DefaultTabStop);
        Assert.Equal(expected, model.EvenAndOddHeaders);
    }
}

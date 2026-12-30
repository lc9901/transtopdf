using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 节页码格式（w:pgNumType@w:fmt）与 PAGE / PAGEREF 域页码显示回归测试。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxPageNumberFormatTests
{
    private readonly PdfiumFixture _pdfium;
    public DocxPageNumberFormatTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private static string FooterWithField(string instruction) =>
        "<w:ftr " + RawDocx.NoteNamespaces + ">" +
        "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
        "<w:r><w:instrText xml:space=\"preserve\"> " + instruction + " </w:instrText></w:r>" +
        "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
        "<w:r><w:t>0</w:t></w:r>" +
        "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
        "</w:p></w:ftr>";

    private static string Paragraph(string text) =>
        "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static string PageBreak() =>
        "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>";

    private static byte[] Convert(string bodyXml, string? sectionPropsXml = null, string? footerXml = null)
    {
        using var docx = RawDocx.Build(bodyXml, sectionPropsXml: sectionPropsXml, footerXml: footerXml);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        return pdf.ToArray();
    }

    [Fact]
    public void LowerRomanPageNumberFormat_RendersRomanNumeralsInFooter()
    {
        string body = Paragraph("前置页一") + PageBreak() + Paragraph("前置页二") + PageBreak() + Paragraph("前置页三");
        byte[] pdf = Convert(body,
            sectionPropsXml: "<w:pgNumType w:fmt=\"lowerRoman\"/>",
            footerXml: FooterWithField("PAGE"));

        var pages = PdfiumHelper.ExtractTextByPage(pdf);
        Assert.Equal(3, pages.Count);
        Assert.Equal("前置页一i", PdfiumHelper.RemoveWhitespace(pages[0]));
        Assert.Equal("前置页二ii", PdfiumHelper.RemoveWhitespace(pages[1]));
        Assert.Equal("前置页三iii", PdfiumHelper.RemoveWhitespace(pages[2]));
    }

    [Fact]
    public void MultiSection_RomanFrontMatterThenDecimalBody_RestartsAtOne()
    {
        // 第 1 节 2 页用小写罗马数字；第 2 节 2 页用阿拉伯数字并从 1 重新编号（常见论文/正式文档版式）。
        string body =
            Paragraph("目录一") + PageBreak() +
            Paragraph("目录二") +
            "<w:p><w:pPr><w:sectPr><w:pgNumType w:fmt=\"lowerRoman\" w:start=\"1\"/>" +
            "</w:sectPr></w:pPr></w:p>" +
            Paragraph("正文一") + PageBreak() +
            Paragraph("正文二");
        byte[] pdf = Convert(body,
            sectionPropsXml: "<w:pgNumType w:fmt=\"decimal\" w:start=\"1\"/>",
            footerXml: FooterWithField("PAGE"));

        var pages = PdfiumHelper.ExtractTextByPage(pdf);
        Assert.Equal(4, pages.Count);
        Assert.Equal("目录一i", PdfiumHelper.RemoveWhitespace(pages[0]));
        Assert.Equal("目录二ii", PdfiumHelper.RemoveWhitespace(pages[1]));
        Assert.Equal("正文一1", PdfiumHelper.RemoveWhitespace(pages[2]));
        Assert.Equal("正文二2", PdfiumHelper.RemoveWhitespace(pages[3]));
    }

    [Fact]
    public void PageFieldFormatSwitch_OverridesSectionFormat()
    {
        // Word 通用域开关区分大小写：\* roman 小写罗马、\* ROMAN 大写罗马，优先于节 w:pgNumType@w:fmt。
        string footer =
            "<w:ftr " + RawDocx.NoteNamespaces + ">" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> PAGE \\* roman </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>0</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> PAGE \\* ROMAN </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>0</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:ftr>";
        string body = Paragraph("首页") + PageBreak() + Paragraph("次页");
        byte[] pdf = Convert(body,
            sectionPropsXml: "<w:pgNumType w:fmt=\"decimal\"/>", footerXml: footer);

        var pages = PdfiumHelper.ExtractTextByPage(pdf);
        Assert.Equal(2, pages.Count);
        Assert.Equal("首页iI", PdfiumHelper.RemoveWhitespace(pages[0]));
        Assert.Equal("次页iiII", PdfiumHelper.RemoveWhitespace(pages[1]));
    }

    [Fact]
    public void Pageref_UsesTargetSectionPageNumberFormat()
    {
        // 书签位于小写罗马节的第 2 页；PAGEREF 缓存为阿拉伯数字，第二遍布局应求值为 "ii"。
        string body =
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> PAGEREF _Ref1 \\h </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>2</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            PageBreak() +
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Ref1\"/>" +
            "<w:r><w:t>目标段</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        byte[] pdf = Convert(body,
            sectionPropsXml: "<w:pgNumType w:fmt=\"lowerRoman\" w:start=\"1\"/>");

        var pages = PdfiumHelper.ExtractTextByPage(pdf);
        Assert.Equal(2, pages.Count);
        Assert.Equal("ii", PdfiumHelper.RemoveWhitespace(pages[0]));
        Assert.Equal("目标段", PdfiumHelper.RemoveWhitespace(pages[1]));
    }
}

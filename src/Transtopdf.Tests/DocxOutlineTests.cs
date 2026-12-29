using System.Runtime.InteropServices;
using System.Text;
using PDFiumCore;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// DOCX 标题 → PDF 大纲（/Outlines）测试：样式继承、直接 outlineLvl 覆盖、目录链接与书签目标一致性。
/// </summary>
[Collection("Pdfium")]
public sealed class DocxOutlineTests
{
    private readonly PdfiumFixture _pdfium;
    public DocxOutlineTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    private const string StylesXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\">" +
        "<w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\">" +
        "<w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Heading1\"/>" +
        "<w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>" +
        "</w:styles>";

    private static string Para(string? styleId, string text, string? extraProps = null)
        => "<w:p><w:pPr>" + (styleId is null ? "" : $"<w:pStyle w:val=\"{styleId}\"/>") +
           (extraProps ?? "") + "</w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    [Fact]
    public void Convert_HeadingStyles_CreateHierarchicalOutlines()
    {
        string body =
            Para("Heading1", "第一章 中文标题") +
            Para("Heading2", "1.1 小节") +
            Para(null, "普通正文内容。") +
            Para("Heading1", "第二章 结尾");
        using var docx = RawDocx.Build(body, stylesXml: StylesXml);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        byte[] bytes = pdf.ToArray();
        Assert.Contains("/Outlines", Encoding.Latin1.GetString(bytes));
        Assert.Contains("/PageMode /UseOutlines", Encoding.Latin1.GetString(bytes));

        var bookmarks = ReadBookmarks(bytes);
        Assert.Equal(new[]
        {
            ("第一章 中文标题", 0),
            ("1.1 小节", 0),
            ("第二章 结尾", 0),
        }, bookmarks);
    }

    [Fact]
    public void Convert_DirectOutlineLvl_OverridesStyleAndNineSuppressesOutline()
    {
        // w:outlineLvl val=9（正文级）覆盖标题样式；直接 val=0 让普通段落进入大纲
        string body =
            Para("Heading1", "不进大纲的标题", "<w:outlineLvl w:val=\"9\"/>") +
            Para(null, "直接指定大纲的段落", "<w:outlineLvl w:val=\"0\"/>");
        using var docx = RawDocx.Build(body, stylesXml: StylesXml);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        Assert.Equal(new[] { ("直接指定大纲的段落", 0) }, ReadBookmarks(pdf.ToArray()));
    }

    [Fact]
    public void Convert_TocFieldAndHeading_ShareSameDestinationPage()
    {
        // 目录域缓存：HYPERLINK \l "_Toc1" 内嵌 PAGEREF _Toc1，标题段以 _Toc1 书签标记
        string body =
            "<w:p>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-1\" \\h </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:hyperlink w:anchor=\"_Toc1\">" +
            "<w:r><w:t>1. 旧书</w:t><w:tab/></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> PAGEREF _Toc1 \\h </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>2</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
            "</w:hyperlink>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
            "</w:p>" +
            "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>" +
            "<w:bookmarkStart w:id=\"1\" w:name=\"_Toc1\"/>" +
            "<w:r><w:t>1. 旧书</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        using var docx = RawDocx.Build(body, stylesXml: StylesXml);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        byte[] bytes = pdf.ToArray();
        Assert.Equal(new[] { ("1. 旧书", 1) }, ReadBookmarks(bytes));
        var links = PdfiumHelper.ExtractLinkAnnotations(bytes)
            .SelectMany(page => page)
            .Where(link => link.DestinationPageIndex >= 0)
            .ToList();
        Assert.Contains(links, link => link.DestinationPageIndex == 1);
        string extracted = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("1. 旧书", extracted);
    }

    [Fact]
    public void Convert_NoHeadings_WritesNoOutlines()
    {
        using var docx = RawDocx.Build(Para(null, "只有正文，没有标题。"));
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        byte[] bytes = pdf.ToArray();
        Assert.DoesNotContain("/Outlines", Encoding.Latin1.GetString(bytes));
        Assert.Empty(ReadBookmarks(bytes));
    }

    [Fact]
    public void PdfWriter_Outlines_BuildsNestedTreeWithUnicodeTitles()
    {
        var page = new PdfPage(595.28, 841.89, Array.Empty<DrawCommand>());
        var items = new[]
        {
            new PdfOutlineItem("一、总览", new PdfDestination(0, 90, 700), 0),
            new PdfOutlineItem("1.1 子节 (特殊字符)", new PdfDestination(0, 90, 650), 1),
            new PdfOutlineItem("1.1.1 深层", new PdfDestination(0, 90, 600), 2),
            new PdfOutlineItem("二、结论", new PdfDestination(0, 90, 500), 0),
        };
        byte[] bytes = PdfWriter.Write(new[] { page }, new PdfWriterOptions { Outlines = items });
        string text = Encoding.Latin1.GetString(bytes);

        // 根 Count=4；一级 "一、总览" 含 2 个后代，/Count=2；二级含 1 个后代，/Count=1；叶子与 "二、结论" 为 0
        Assert.Contains("/Type /Outlines", text);
        Assert.Contains("/Count 4 >>", text);
        Assert.Contains("/Count 2 /Dest", text);
        Assert.Contains("/Count 1 /Dest", text);
        Assert.Equal(new[]
        {
            ("一、总览", 0),
            ("1.1 子节 (特殊字符)", 0),
            ("1.1.1 深层", 0),
            ("二、结论", 0),
        }, ReadBookmarks(bytes));
    }

    // PDFiumCore 的托管绑定未暴露书签 API，这里按需声明原生入口（与包内 pdfium.dll 一致）
    [DllImport("pdfium.dll", EntryPoint = "FPDFBookmark_GetFirstChild", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr GetFirstChild(IntPtr document, IntPtr bookmark);

    [DllImport("pdfium.dll", EntryPoint = "FPDFBookmark_GetNextSibling", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr GetNextSibling(IntPtr document, IntPtr bookmark);

    [DllImport("pdfium.dll", EntryPoint = "FPDFBookmark_GetTitle", CallingConvention = CallingConvention.Cdecl)]
    private static extern uint GetBookmarkTitle(IntPtr bookmark, byte[]? buffer, uint buflen);

    [DllImport("pdfium.dll", EntryPoint = "FPDFBookmark_GetDest", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr GetBookmarkDest(IntPtr document, IntPtr bookmark);

    [DllImport("pdfium.dll", EntryPoint = "FPDFDest_GetDestPageIndex", CallingConvention = CallingConvention.Cdecl)]
    private static extern int GetDestPageIndex(IntPtr document, IntPtr dest);

    /// <summary>用 PDFium 遍历书签树，返回按阅读顺序排列的（标题，目标页索引）。</summary>
    private static List<(string Title, int PageIndex)> ReadBookmarks(byte[] pdf)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            // PDFiumCore 的 FpdfDocumentT 是非公开句柄包装类，取原始指针传给原生书签 API
            IntPtr docHandle = (IntPtr)typeof(FpdfDocumentT)
                .GetProperty("__Instance", System.Reflection.BindingFlags.Instance |
                    System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic)!
                .GetValue(doc)!;
            try
            {
                var result = new List<(string, int)>();
                void Walk(IntPtr bookmark)
                {
                    IntPtr current = bookmark;
                    while (current != IntPtr.Zero)
                    {
                        uint len = GetBookmarkTitle(current, null, 0);
                        var raw = new byte[len];
                        if (len > 0) GetBookmarkTitle(current, raw, len);
                        string title = Encoding.Unicode.GetString(raw).TrimEnd('\0');
                        IntPtr dest = GetBookmarkDest(docHandle, current);
                        int pageIndex = dest != IntPtr.Zero ? GetDestPageIndex(docHandle, dest) : -1;
                        result.Add((title, pageIndex));
                        IntPtr child = GetFirstChild(docHandle, current);
                        if (child != IntPtr.Zero) Walk(child);
                        current = GetNextSibling(docHandle, current);
                    }
                }
                Walk(GetFirstChild(docHandle, IntPtr.Zero));
                return result;
            }
            finally
            {
                fpdfview.FPDF_CloseDocument(doc);
            }
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
        }
    }
}

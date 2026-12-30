using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using PDFiumCore;
using Xunit;

namespace Transtopdf.Tests;

internal static class PdfiumHelper
{
    public static string RemoveWhitespace(string value)
    {
        var sb = new StringBuilder(value.Length);
        foreach (char c in value)
            if (!char.IsWhiteSpace(c)) sb.Append(c);
        return sb.ToString();
    }

    /// <summary>提取 PDF 中字体流（/FontFile2 或 /FontFile3）的未压缩长度（/Length1），用于字体裁剪断言。</summary>
    public static List<int> ExtractFontStreamLengths(byte[] pdf)
    {
        string text = Encoding.Latin1.GetString(pdf);
        var matches = Regex.Matches(text, @"/Length1 (\d+) /Length \d+ >>\s*stream\n");
        return matches.Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToList();
    }

    /// <summary>提取 PDF 中字体流（/FontFile2 或 /FontFile3）的压缩后长度（/Length），即实际写入 PDF 的字体字节数。</summary>
    public static List<int> ExtractFontStreamCompressedLengths(byte[] pdf)
    {
        string text = Encoding.Latin1.GetString(pdf);
        var matches = Regex.Matches(text, @"/Length1 \d+ /Length (\d+) >>\s*stream\n");
        return matches.Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToList();
    }

    public static string ExtractTextWithPdfium(byte[] pdf, out int pageCount)
    {
        var pages = ExtractTextByPage(pdf);
        pageCount = pages.Count;
        return string.Concat(pages);
    }

    /// <summary>按页提取 PDF 文本，便于逐页校验页码、页眉页脚等与页序相关的内容。</summary>
    public static List<string> ExtractTextByPage(byte[] pdf)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            int pageCount = fpdfview.FPDF_GetPageCount(doc);
            Assert.True(pageCount > 0, "PDFium 无法打开生成的 PDF 或页数为 0。");
            try
            {
                var pages = new List<string>(pageCount);
                for (int p = 0; p < pageCount; p++)
                {
                    var page = fpdfview.FPDF_LoadPage(doc, p);
                    var textPage = fpdf_text.FPDFTextLoadPage(page);
                    try
                    {
                        int count = fpdf_text.FPDFTextCountChars(textPage);
                        var sb = new StringBuilder(count);
                        for (int i = 0; i < count; i++)
                            sb.Append((char)fpdf_text.FPDFTextGetUnicode(textPage, i));
                        pages.Add(sb.ToString());
                    }
                    finally
                    {
                        fpdf_text.FPDFTextClosePage(textPage);
                        fpdfview.FPDF_ClosePage(page);
                    }
                }
                return pages;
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

    /// <summary>PDFium 读出的链接注释信息：Subtype（2 = /Link）、URI 与内部目标页索引（无目标为 -1）。</summary>
    public sealed record PdfLinkInfo(int Subtype, string? Uri, int DestinationPageIndex);

    /// <summary>逐页枚举 PDFium 可见的注释，用于校验 /Annots /Subtype /Link 与内部目标。</summary>
    public static IReadOnlyList<IReadOnlyList<PdfLinkInfo>> ExtractLinkAnnotations(byte[] pdf)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            int pageCount = fpdfview.FPDF_GetPageCount(doc);
            Assert.True(pageCount > 0, "PDFium 无法打开生成的 PDF。");
            try
            {
                var result = new List<IReadOnlyList<PdfLinkInfo>>(pageCount);
                for (int p = 0; p < pageCount; p++)
                {
                    var page = fpdfview.FPDF_LoadPage(doc, p);
                    try
                    {
                        var annotations = new List<PdfLinkInfo>();
                        int count = fpdf_annot.FPDFPageGetAnnotCount(page);
                        for (int i = 0; i < count; i++)
                        {
                            var annot = fpdf_annot.FPDFPageGetAnnot(page, i);
                            try
                            {
                                int subtype = fpdf_annot.FPDFAnnotGetSubtype(annot);
                                string? uri = null;
                                int destPage = -1;
                                var link = fpdf_annot.FPDFAnnotGetLink(annot);
                                if (link is not null)
                                {
                                    var action = fpdf_doc.FPDFLinkGetAction(link);
                                    if (action is not null)
                                    {
                                        uint len = fpdf_doc.FPDFActionGetURIPath(doc, action, IntPtr.Zero, 0);
                                        if (len > 1)
                                        {
                                            IntPtr uriBuffer = Marshal.AllocHGlobal((int)len);
                                            try
                                            {
                                                if (fpdf_doc.FPDFActionGetURIPath(doc, action, uriBuffer, len) > 0)
                                                    uri = Marshal.PtrToStringAnsi(uriBuffer);
                                            }
                                            finally
                                            {
                                                Marshal.FreeHGlobal(uriBuffer);
                                            }
                                        }
                                    }

                                    var dest = fpdf_doc.FPDFLinkGetDest(doc, link);
                                    if (dest is not null)
                                        destPage = fpdf_doc.FPDFDestGetDestPageIndex(doc, dest);
                                }
                                annotations.Add(new PdfLinkInfo(subtype, uri, destPage));
                            }
                            finally
                            {
                                fpdf_annot.FPDFPageCloseAnnot(annot);
                            }
                        }
                        result.Add(annotations);
                    }
                    finally
                    {
                        fpdfview.FPDF_ClosePage(page);
                    }
                }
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

    /// <summary>光栅化后的页面：RGB 三通道、逐行紧凑排列（无行填充）。</summary>
    public sealed record RenderedPage(int Width, int Height, byte[] Rgb);

    /// <summary>用 PDFium 以指定 DPI 逐页渲染为 RGB 像素，供视觉回归比对。</summary>
    public static IReadOnlyList<RenderedPage> RenderPagesRgb(byte[] pdf, double dpi)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            int pageCount = fpdfview.FPDF_GetPageCount(doc);
            Assert.True(pageCount > 0, "PDFium 无法打开生成的 PDF。");
            try
            {
                var result = new List<RenderedPage>(pageCount);
                for (int p = 0; p < pageCount; p++)
                {
                    var page = fpdfview.FPDF_LoadPage(doc, p);
                    try
                    {
                        double wPt = fpdfview.FPDF_GetPageWidthF(page);
                        double hPt = fpdfview.FPDF_GetPageHeightF(page);
                        int w = Math.Max(1, (int)Math.Round(wPt * dpi / 72.0));
                        int h = Math.Max(1, (int)Math.Round(hPt * dpi / 72.0));
                        var bitmap = fpdfview.FPDFBitmapCreate(w, h, 0);
                        try
                        {
                            fpdfview.FPDFBitmapFillRect(bitmap, 0, 0, w, h, 0xFFFFFFFF);
                            fpdfview.FPDF_RenderPageBitmap(bitmap, page, 0, 0, w, h, 0, 0);
                            IntPtr pixels = fpdfview.FPDFBitmapGetBuffer(bitmap);
                            int stride = fpdfview.FPDFBitmapGetStride(bitmap);
                            byte[] bgra = new byte[stride * h];
                            Marshal.Copy(pixels, bgra, 0, bgra.Length);
                            byte[] rgb = new byte[w * h * 3];
                            for (int y = 0; y < h; y++)
                            {
                                int srcRow = y * stride;
                                int dstRow = y * w * 3;
                                for (int x = 0; x < w; x++)
                                {
                                    int s = srcRow + x * 4;
                                    int d = dstRow + x * 3;
                                    rgb[d] = bgra[s + 2];
                                    rgb[d + 1] = bgra[s + 1];
                                    rgb[d + 2] = bgra[s];
                                }
                            }
                            result.Add(new RenderedPage(w, h, rgb));
                        }
                        finally
                        {
                            fpdfview.FPDFBitmapDestroy(bitmap);
                        }
                    }
                    finally
                    {
                        fpdfview.FPDF_ClosePage(page);
                    }
                }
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

    /// <summary>统计 PDF 中图像页对象数量（FPDF_PAGEOBJ_IMAGE = 3），并渲染每页确认可正常光栅化。</summary>
    public static int CountImageObjectsAndRender(byte[] pdf)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            int pageCount = fpdfview.FPDF_GetPageCount(doc);
            Assert.True(pageCount > 0, "PDFium 无法打开生成的 PDF。");
            try
            {
                int imageCount = 0;
                for (int p = 0; p < pageCount; p++)
                {
                    var page = fpdfview.FPDF_LoadPage(doc, p);
                    try
                    {
                        int objects = fpdf_edit.FPDFPageCountObjects(page);
                        for (int i = 0; i < objects; i++)
                        {
                            var obj = fpdf_edit.FPDFPageGetObject(page, i);
                            if ((int)fpdf_edit.FPDFPageObjGetType(obj) == 3)
                                imageCount++;
                        }

                        var bitmap = fpdfview.FPDFBitmapCreate(180, 240, 0);
                        try
                        {
                            fpdfview.FPDFBitmapFillRect(bitmap, 0, 0, 180, 240, 0xFFFFFFFF);
                            fpdfview.FPDF_RenderPageBitmap(bitmap, page, 0, 0, 180, 240, 0, 0);
                        }
                        finally
                        {
                            fpdfview.FPDFBitmapDestroy(bitmap);
                        }
                    }
                    finally
                    {
                        fpdfview.FPDF_ClosePage(page);
                    }
                }
                return imageCount;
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

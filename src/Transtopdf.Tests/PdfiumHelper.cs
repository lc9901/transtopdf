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

    /// <summary>提取 PDF 中 /FontFile2 流的未压缩长度（/Length1），用于字体裁剪断言。</summary>
    public static List<int> ExtractFontStreamLengths(byte[] pdf)
    {
        string text = Encoding.Latin1.GetString(pdf);
        var matches = Regex.Matches(text, @"/Length1 (\d+) /Length \d+ >>\s*stream\n");
        return matches.Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToList();
    }

    public static string ExtractTextWithPdfium(byte[] pdf, out int pageCount)
    {
        IntPtr buffer = Marshal.AllocHGlobal(pdf.Length);
        try
        {
            Marshal.Copy(pdf, 0, buffer, pdf.Length);
            var doc = fpdfview.FPDF_LoadMemDocument(buffer, pdf.Length, null!);
            pageCount = fpdfview.FPDF_GetPageCount(doc);
            Assert.True(pageCount > 0, "PDFium 无法打开生成的 PDF 或页数为 0。");
            try
            {
                var sb = new StringBuilder();
                for (int p = 0; p < pageCount; p++)
                {
                    var page = fpdfview.FPDF_LoadPage(doc, p);
                    var textPage = fpdf_text.FPDFTextLoadPage(page);
                    try
                    {
                        int count = fpdf_text.FPDFTextCountChars(textPage);
                        for (int i = 0; i < count; i++)
                            sb.Append((char)fpdf_text.FPDFTextGetUnicode(textPage, i));
                    }
                    finally
                    {
                        fpdf_text.FPDFTextClosePage(textPage);
                        fpdfview.FPDF_ClosePage(page);
                    }
                }
                return sb.ToString();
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

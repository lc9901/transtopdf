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
}

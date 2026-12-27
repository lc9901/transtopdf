using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using PDFiumCore;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;

namespace Transtopdf.Tests;

[CollectionDefinition("Pdfium", DisableParallelization = true)]
public sealed class PdfiumCollection : ICollectionFixture<PdfiumFixture> { }

public sealed class PdfiumFixture : IDisposable
{
    public PdfiumFixture() => fpdfview.FPDF_InitLibrary();
    public void Dispose() => fpdfview.FPDF_DestroyLibrary();
}

[Collection("Pdfium")]
public sealed class PdfWriterTests
{
    private const double A4Width = 595.28;
    private const double A4Height = 841.89;

    private readonly PdfiumFixture _pdfium;

    public PdfWriterTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void Subset_WithRetainGids_ShrinksLargeChineseFont()
    {
        var source = LoadFont("simhei.ttf");
        string sample = BuildChineseSample(source, 350);
        var glyphs = HarfBuzzNative.ShapeOnce(source.Data, source.FaceIndex, sample);
        ushort[] used = glyphs.Select(g => g.GlyphId).Where(g => g != 0).Distinct().ToArray();
        Assert.True(used.Length >= 300, "样本应包含至少 300 个有效字形。");

        byte[] subset = HarfBuzzNative.SubsetOnce(source.Data, source.FaceIndex, used);
        var original = TrueTypeFont.Parse(source.Data, source.FaceIndex);
        var parsedSubset = TrueTypeFont.Parse(subset, 0);

        Assert.True(subset.Length < source.Data.Length / 10,
            $"子集字体应显著小于原字体：子集 {subset.Length} B / 原字体 {source.Data.Length} B。");
        Assert.True(parsedSubset.NumGlyphs > used.Max() && parsedSubset.NumGlyphs <= original.NumGlyphs,
            "RETAIN_GIDS 应保留最大 GID 并将 numGlyphs 收缩至 maxGid + 1。");
        foreach (var g in glyphs.Where(x => x.GlyphId != 0 && x.Unicode != 0).Take(50))
        {
            Assert.True(parsedSubset.UnicodeToGlyph.TryGetValue(g.Unicode, out ushort mapped) && mapped == g.GlyphId,
                "RETAIN_GIDS 不应改变已保留字形的 GID。");
        }
        Assert.True(subset.Length < 300 * 1024,
            $"350 汉字子集应控制在 300 KB 内，实际 {subset.Length} B。");
    }

    [Fact]
    public void Write_ChineseText_IsExtractableAndSubsetted()
    {
        var source = LoadFont("simhei.ttf");
        string sample = BuildChineseSample(source, 350);
        var commands = BuildWrappedLines(source, sample, 25, 12.0, 50, 800, 20);

        byte[] pdf = PdfWriter.Write(
            new[] { new PdfPage(A4Width, A4Height, commands) },
            new PdfWriterOptions { Title = "字体子集闭环验证" });

        string extracted = ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Equal(RemoveWhitespace(sample), RemoveWhitespace(extracted));
        Assert.True(ExtractFontStreamLengths(pdf).Sum() < 300 * 1024,
            "嵌入字体流总量应远小于整份字体。");
    }

    [Fact]
    public void Write_MultiPageWithShapes_KeepsPageCountAndText()
    {
        var source = LoadFont("simhei.ttf");
        var page1 = new PdfPage(A4Width, A4Height, new DrawCommand[]
        {
            new DrawRectangleCommand(40, 700, 200, 60, new PdfColor(240, 240, 240), new PdfColor(0, 0, 0), 0.5),
            new DrawLineCommand(40, 690, 240, 690, new PdfColor(0, 0, 0), 0.5),
            new DrawTextCommand(50, 730, "第一页标题",
                HarfBuzzNative.ShapeOnce(source.Data, source.FaceIndex, "第一页标题"),
                source, 14, PdfColor.Black)
        });
        var page2 = new PdfPage(A4Width, A4Height, new DrawCommand[]
        {
            new DrawTextCommand(50, 760, "第二页内容",
                HarfBuzzNative.ShapeOnce(source.Data, source.FaceIndex, "第二页内容"),
                source, 12, PdfColor.Black)
        });

        byte[] pdf = PdfWriter.Write(new[] { page1, page2 });
        string extracted = ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("第一页标题", extracted);
        Assert.Contains("第二页内容", extracted);
    }

    [Fact]
    public void Subset_TtcFace_ParsesAndShrinks()
    {
        var source = LoadFont("msyh.ttc", faceIndex: 0);
        string sample = BuildChineseSample(source, 200);
        var glyphs = HarfBuzzNative.ShapeOnce(source.Data, source.FaceIndex, sample);
        ushort[] used = glyphs.Select(g => g.GlyphId).Where(g => g != 0).Distinct().ToArray();

        byte[] subset = HarfBuzzNative.SubsetOnce(source.Data, source.FaceIndex, used);
        var parsedSubset = TrueTypeFont.Parse(subset, 0);

        Assert.True(subset.Length < source.Data.Length / 10,
            $"TTC 子集应显著小于原文件：{subset.Length} B / {source.Data.Length} B。");
        Assert.True(parsedSubset.NumGlyphs > 0);
    }

    private static FontSource LoadFont(string fileName, int faceIndex = 0)
    {
        string fontDir = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
        string path = Path.Combine(fontDir, fileName);
        Assert.True(File.Exists(path), "未找到系统字体：" + path);
        return new FontSource(Path.GetFileNameWithoutExtension(fileName), File.ReadAllBytes(path), faceIndex);
    }

    private static string BuildChineseSample(FontSource source, int uniqueCount)
    {
        var candidate = new StringBuilder();
        for (int cp = 0x4E00; cp <= 0x9FA5; cp++) candidate.Append((char)cp);

        var glyphs = HarfBuzzNative.ShapeOnce(source.Data, source.FaceIndex, candidate.ToString());
        var seen = new HashSet<uint>();
        var sb = new StringBuilder();
        foreach (var g in glyphs)
        {
            if (g.GlyphId == 0 || g.Unicode == 0) continue;
            if (seen.Add(g.Unicode)) sb.Append((char)g.Unicode);
            if (seen.Count >= uniqueCount) break;
        }
        Assert.Equal(uniqueCount, seen.Count);
        return sb.ToString();
    }

    private static List<DrawCommand> BuildWrappedLines(
        FontSource source, string sample, int charsPerLine, double fontSize,
        double startX, double startY, double lineHeight)
    {
        var commands = new List<DrawCommand>();
        using var face = new HarfBuzzNative.HarfBuzzFace(source.Data, source.FaceIndex);
        for (int offset = 0; offset < sample.Length; offset += charsPerLine)
        {
            string line = sample.Substring(offset, Math.Min(charsPerLine, sample.Length - offset));
            commands.Add(new DrawTextCommand(
                startX, startY - (offset / charsPerLine) * lineHeight,
                line, face.Shape(line), source, fontSize, PdfColor.Black));
        }
        return commands;
    }

    private static string RemoveWhitespace(string value)
    {
        var sb = new StringBuilder(value.Length);
        foreach (char c in value)
        {
            if (!char.IsWhiteSpace(c)) sb.Append(c);
        }
        return sb.ToString();
    }

    /// <summary>提取 PDF 中 /FontFile2 流的未压缩长度（/Length1），用于字体裁剪断言。</summary>
    private static List<int> ExtractFontStreamLengths(byte[] pdf)
    {
        string text = Encoding.Latin1.GetString(pdf);
        var matches = Regex.Matches(text, @"/Length1 (\d+) /Length \d+ >>\s*stream\n");
        return matches.Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToList();
    }

    private static string ExtractTextWithPdfium(byte[] pdf, out int pageCount)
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

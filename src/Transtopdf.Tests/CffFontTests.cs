using System.Text;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

/// <summary>
/// CFF/OTF 字体子集化与 CIDFontType0 嵌入测试。
/// 夹具字体位于 src/Transtopdf.Tests/Fonts：由 Inter（name-keyed CFF）与 Noto Sans CJK SC（CID-keyed CFF）
/// 裁剪出的最小 OFL 子集（许可见同目录 LICENSE-Inter.txt / LICENSE-Noto-CJK.txt），避免入库十几 MB 的整字体。
/// </summary>
[Collection("Pdfium")]
public sealed class CffFontTests
{
    private const double PageWidth = 595.28;
    private const double PageHeight = 841.89;
    private const double InkDpi = 150;

    private const string NameKeyedFont = "Inter-Regular.otf";
    private const string CidKeyedFont = "NotoSansCJKsc-Regular.otf";
    private const string LatinSample = "Hello CFF 123";
    private const string CjkSample = "中文字体子集化测试：CFF ABC 123";

    private readonly PdfiumFixture _pdfium;
    private readonly ITestOutputHelper _output;

    public CffFontTests(PdfiumFixture pdfium, ITestOutputHelper output)
    {
        _pdfium = pdfium;
        _output = output;
    }

    [Fact]
    public void Parse_Cff_DetectsNameKeyedAndCidKeyedRos()
    {
        var (_, nameKeyed, nameCff) = LoadFixtureWithCff(NameKeyedFont);
        Assert.True(nameKeyed.IsCff);
        Assert.False(nameCff.IsCidKeyed);
        Assert.Equal("Adobe", nameCff.Registry);
        Assert.Equal("Identity", nameCff.Ordering);
        Assert.Equal(0, nameCff.Supplement);
        Assert.True(nameCff.NumGlyphs > 0);
        Assert.Equal(5, nameCff.GetCid(5)); // name-keyed：CID 直接等于 GID
        Assert.Equal(-1, nameCff.GetCid(nameCff.NumGlyphs));

        var (cidKeyed, cidFont, cidCff) = LoadFixtureWithCff(CidKeyedFont);
        Assert.True(cidFont.IsCff);
        Assert.True(cidCff.IsCidKeyed);
        Assert.Equal("Adobe", cidCff.Registry);
        Assert.Equal("Identity", cidCff.Ordering);
        Assert.Equal(0, cidCff.Supplement);
        Assert.Equal(0, cidCff.GetCid(0));

        // CID-keyed 夹具来自 Noto Sans CJK SC：紧凑子集的 GID 与原 CID 不同，GetCid 应返回 charset 中的原 CID
        var glyphs = HarfBuzzNative.ShapeOnce(cidKeyed.Data, cidKeyed.FaceIndex, "中");
        ushort gid = Assert.Single(glyphs).GlyphId;
        int cid = cidCff.GetCid(gid);
        Assert.True(cid > 0);
        Assert.NotEqual((int)gid, cid);
        var cids = Enumerable.Range(1, cidCff.NumGlyphs - 1).Select(cidCff.GetCid).ToList();
        Assert.Equal(cids.Count, cids.Distinct().Count());
    }

    [Fact]
    public void Parse_Cff2_IsRejectedWithClearMessage()
    {
        byte[] cff2Header = { 0x02, 0x00, 0x04, 0x04 };
        var ex = Assert.Throws<ConversionException>(() => CffFont.Parse(cff2Header, 0, cff2Header.Length));
        Assert.Contains("CFF2", ex.Message);
    }

    [Fact]
    public void CompactSubset_NameKeyedCff_RemapsGlyphsAndShrinks()
    {
        var (font, _, _) = LoadFixtureWithCff(NameKeyedFont);
        var shaped = HarfBuzzNative.ShapeOnce(font.Data, font.FaceIndex, LatinSample);
        ushort[] used = shaped.Select(g => g.GlyphId).Where(g => g != 0).Distinct().ToArray();

        CompactSubsetResult result = HarfBuzzNative.SubsetCompactOnce(font.Data, font.FaceIndex, used);
        var subsetFont = TrueTypeFont.Parse(result.Data, 0);
        Assert.True(subsetFont.IsCff);
        Assert.True(result.Data.Length < font.Data.Length,
            $"紧凑子集应小于原字体：{result.Data.Length} B / {font.Data.Length} B。");
        Assert.True(subsetFont.NumGlyphs <= used.Length + 16,
            $"紧凑子集字形数应接近用字数（含闭包），实际 {subsetFont.NumGlyphs}。");

        Assert.True(result.GlyphMap.TryGetValue(0, out ushort notdef));
        Assert.Equal(0, notdef);
        var mapped = new List<ushort>();
        foreach (ushort gid in used)
        {
            Assert.True(result.GlyphMap.TryGetValue(gid, out ushort newGid), "映射缺少已用字形：" + gid);
            Assert.NotEqual(0, newGid);
            Assert.True(newGid < subsetFont.NumGlyphs);
            mapped.Add(newGid);
        }
        Assert.Equal(mapped.Count, mapped.Distinct().Count());

        // 用子集字体重新整形：GID 序列应与原字形经映射后逐一对应，度量不变
        using var subsetFace = new HarfBuzzNative.HarfBuzzFace(result.Data, 0);
        var reshaped = subsetFace.Shape(LatinSample);
        Assert.Equal(shaped.Count, reshaped.Count);
        for (int i = 0; i < shaped.Count; i++)
        {
            Assert.Equal(result.GlyphMap[shaped[i].GlyphId], reshaped[i].GlyphId);
            Assert.Equal(shaped[i].XAdvance, reshaped[i].XAdvance);
        }

        Assert.False(CffFont.Parse(result.Data, CffTableOffset(subsetFont), CffTableLength(subsetFont)).IsCidKeyed);
    }

    [Fact]
    public void CompactSubset_CidKeyedCff_PreservesOriginalCids()
    {
        var (font, _, originalCff) = LoadFixtureWithCff(CidKeyedFont);
        var shaped = HarfBuzzNative.ShapeOnce(font.Data, font.FaceIndex, CjkSample);
        ushort[] used = shaped.Select(g => g.GlyphId).Where(g => g != 0).Distinct().ToArray();

        CompactSubsetResult result = HarfBuzzNative.SubsetCompactOnce(font.Data, font.FaceIndex, used);
        var subsetFont = TrueTypeFont.Parse(result.Data, 0);
        var subsetCff = CffFont.Parse(result.Data, CffTableOffset(subsetFont), CffTableLength(subsetFont));

        Assert.True(subsetCff.IsCidKeyed);
        Assert.Equal(originalCff.Registry, subsetCff.Registry);
        Assert.Equal(originalCff.Ordering, subsetCff.Ordering);
        Assert.Equal(originalCff.Supplement, subsetCff.Supplement);
        Assert.True(result.Data.Length < font.Data.Length);

        foreach (ushort oldGid in used)
        {
            ushort newGid = result.GlyphMap[oldGid];
            Assert.True(newGid < subsetCff.NumGlyphs);
            // HarfBuzz CFF 子集保留原 CID：charset 中 newGid 对应的 CID 与原始字体一致
            Assert.Equal(originalCff.GetCid(oldGid), subsetCff.GetCid(newGid));
        }
    }

    [Fact]
    public void Write_NameKeyedCff_EmbedsCidFontType0C_ExtractsAndRenders()
    {
        var font = LoadFixtureSource(NameKeyedFont);
        byte[] pdf = WriteTextPdf(font, LatinSample, 18, 72, 700);
        string raw = Encoding.Latin1.GetString(pdf);

        Assert.Contains("/Subtype /CIDFontType0 /BaseFont", raw);
        Assert.Contains("/Subtype /CIDFontType0C", raw);
        Assert.Contains("/FontFile3", raw);
        Assert.Contains("/Registry (Adobe) /Ordering (Identity) /Supplement 0", raw);
        Assert.DoesNotContain("/FontFile2", raw);
        Assert.DoesNotContain("/CIDToGIDMap", raw);

        List<int> rawLengths = PdfiumHelper.ExtractFontStreamLengths(pdf);
        int rawFont = Assert.Single(rawLengths);
        Assert.True(rawFont > 0 && rawFont < font.Data.Length,
            $"嵌入 CFF 子集流应小于原字体：{rawFont} B / {font.Data.Length} B。");

        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Equal(PdfiumHelper.RemoveWhitespace(LatinSample), PdfiumHelper.RemoveWhitespace(extracted));

        var page = Assert.Single(PdfiumHelper.RenderPagesRgb(pdf, InkDpi));
        var (top, bottom) = CountDarkPixels(page);
        _output.WriteLine($"[name-keyed CFF] PDF={pdf.Length}B CFF={rawFont}B 深色像素 top={top} bottom={bottom}");
        Assert.True(top > 150, "西文 CFF 文本渲染后应在页面上部出现字形墨迹。");
        Assert.Equal(0, bottom);
    }

    [Fact]
    public void Write_CidKeyedCff_EmbedsCidFontType0C_ExtractsAndRendersChinese()
    {
        var font = LoadFixtureSource(CidKeyedFont);
        byte[] pdf = WriteTextPdf(font, CjkSample, 18, 60, 700);
        string raw = Encoding.Latin1.GetString(pdf);

        Assert.Contains("/Subtype /CIDFontType0 /BaseFont", raw);
        Assert.Contains("/Subtype /CIDFontType0C", raw);
        Assert.Contains("/FontFile3", raw);
        Assert.Contains("/Registry (Adobe) /Ordering (Identity) /Supplement 0", raw);
        Assert.DoesNotContain("/FontFile2", raw);
        Assert.DoesNotContain("/CIDToGIDMap", raw);

        int rawFont = Assert.Single(PdfiumHelper.ExtractFontStreamLengths(pdf));
        Assert.True(rawFont > 0 && rawFont < font.Data.Length);

        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Equal(PdfiumHelper.RemoveWhitespace(CjkSample), PdfiumHelper.RemoveWhitespace(extracted));

        var page = Assert.Single(PdfiumHelper.RenderPagesRgb(pdf, InkDpi));
        var (top, bottom) = CountDarkPixels(page);
        _output.WriteLine($"[cid-keyed CFF] PDF={pdf.Length}B CFF={rawFont}B 深色像素 top={top} bottom={bottom}");
        Assert.True(top > 400, "中文 CFF 文本渲染后应出现足量字形墨迹。");
        Assert.Equal(0, bottom);
    }

    [Fact]
    public void Write_MixedTrueTypeAndCff_EmbedsBothFontPrograms()
    {
        var simhei = LoadSystemFont("simhei.ttf");
        var inter = LoadFixtureSource(NameKeyedFont);
        var commands = new DrawCommand[]
        {
            new DrawTextCommand(72, 740, "宋体文字",
                HarfBuzzNative.ShapeOnce(simhei.Data, simhei.FaceIndex, "宋体文字"),
                simhei, 16, PdfColor.Black),
            new DrawTextCommand(72, 700, LatinSample,
                HarfBuzzNative.ShapeOnce(inter.Data, inter.FaceIndex, LatinSample),
                inter, 16, PdfColor.Black),
        };
        byte[] pdf = PdfWriter.Write(new[] { new PdfPage(PageWidth, PageHeight, commands) });
        string raw = Encoding.Latin1.GetString(pdf);

        Assert.Contains("/Subtype /CIDFontType2", raw);
        Assert.Contains("/Subtype /CIDFontType0 ", raw);
        Assert.Contains("/FontFile2", raw);
        Assert.Contains("/FontFile3", raw);
        Assert.Equal(2, PdfiumHelper.ExtractFontStreamLengths(pdf).Count);

        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(1, pageCount);
        string flat = PdfiumHelper.RemoveWhitespace(extracted);
        Assert.Contains("宋体文字", flat);
        Assert.Contains("HelloCFF123", flat);
    }

    [Fact]
    public void Docx_WithCffFontFamilies_ConvertsAndExtractsText()
    {
        string body =
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"NotoSansCJKsc-Regular\" w:hAnsi=\"NotoSansCJKsc-Regular\" " +
            "w:eastAsia=\"NotoSansCJKsc-Regular\"/><w:sz w:val=\"28\"/></w:rPr>" +
            "<w:t>排版示例：中文字体嵌入测试</w:t></w:r></w:p>" +
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Inter-Regular\" w:hAnsi=\"Inter-Regular\" " +
            "w:eastAsia=\"Inter-Regular\"/><w:sz w:val=\"24\"/></w:rPr>" +
            "<w:t>Hello CFF 123</w:t></w:r></w:p>";

        using var docx = RawDocx.Build(body);
        var options = new ConversionOptions { FontDirectories = new[] { FixturesDir } };
        using var pdfStream = new MemoryStream();
        DocxConverter.Convert(docx, pdfStream, options);
        byte[] pdf = pdfStream.ToArray();
        string raw = Encoding.Latin1.GetString(pdf);

        Assert.Contains("/Subtype /CIDFontType0C", raw);
        Assert.DoesNotContain("/FontFile2", raw);
        Assert.Equal(2, PdfiumHelper.ExtractFontStreamLengths(pdf).Count);

        string extracted = PdfiumHelper.ExtractTextWithPdfium(pdf, out int pageCount);
        Assert.Equal(1, pageCount);
        string flat = PdfiumHelper.RemoveWhitespace(extracted);
        Assert.Contains("排版示例：中文字体嵌入测试", flat);
        Assert.Contains("HelloCFF123", flat);
    }

    private static byte[] WriteTextPdf(FontSource font, string text, double fontSize, double x, double y)
    {
        var command = new DrawTextCommand(
            x, y, text,
            HarfBuzzNative.ShapeOnce(font.Data, font.FaceIndex, text),
            font, fontSize, PdfColor.Black);
        return PdfWriter.Write(new[] { new PdfPage(PageWidth, PageHeight, new DrawCommand[] { command }) });
    }

    private static (int Top, int Bottom) CountDarkPixels(PdfiumHelper.RenderedPage page)
    {
        int top = 0;
        int bottom = 0;
        int half = page.Height / 2;
        for (int y = 0; y < page.Height; y++)
        {
            for (int x = 0; x < page.Width; x++)
            {
                int i = (y * page.Width + x) * 3;
                if (page.Rgb[i] < 128 && page.Rgb[i + 1] < 128 && page.Rgb[i + 2] < 128)
                {
                    if (y < half) top++;
                    else bottom++;
                }
            }
        }
        return (top, bottom);
    }

    private static (FontSource Source, TrueTypeFont Font, CffFont Cff) LoadFixtureWithCff(string fileName)
    {
        byte[] data = File.ReadAllBytes(Path.Combine(FixturesDir, fileName));
        var font = TrueTypeFont.Parse(data, 0);
        Assert.True(font.IsCff);
        var cff = CffFont.Parse(data, CffTableOffset(font), CffTableLength(font));
        return (new FontSource(font.PostScriptName, data), font, cff);
    }

    private static FontSource LoadFixtureSource(string fileName)
    {
        byte[] data = File.ReadAllBytes(Path.Combine(FixturesDir, fileName));
        var font = TrueTypeFont.Parse(data, 0);
        return new FontSource(font.PostScriptName, data);
    }

    private static FontSource LoadSystemFont(string fileName)
    {
        string dir = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
        byte[] data = File.ReadAllBytes(Path.Combine(dir, fileName));
        return new FontSource(Path.GetFileNameWithoutExtension(fileName), data);
    }

    private static int CffTableOffset(TrueTypeFont font)
    {
        Assert.True(font.TryGetTableRange("CFF ", out int offset, out _));
        return offset;
    }

    private static int CffTableLength(TrueTypeFont font)
    {
        Assert.True(font.TryGetTableRange("CFF ", out _, out int length));
        return length;
    }

    private static string FixturesDir => Path.Combine(FindRepoRoot(), "src", "Transtopdf.Tests", "Fonts");

    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "src", "Transtopdf.sln")))
                return dir.FullName;
            dir = dir.Parent;
        }
        throw new InvalidOperationException("未能定位仓库根目录（src/Transtopdf.sln）。");
    }
}

using System.Text;
using Xunit;
using Xunit.Abstractions;

namespace Transtopdf.Tests;

/// <summary>
/// S1–S11（DOCX）与 P1（PPTX）验收样本的视觉回归与长文档稳定性测试。
/// 基线页图位于 tests/baselines/（150 DPI RGB PNG），由 TRANSTOPDF_UPDATE_BASELINES=1 生成。
/// 说明：基线绑定当前宿主字体集（SimHei 等系统字体），更换字体环境需重新生成基线并在 PROGRESS.md 记录。
/// </summary>
[Collection("Pdfium")]
public sealed class VisualRegressionTests
{
    private readonly PdfiumFixture _pdfium;
    private readonly ITestOutputHelper _output;
    public VisualRegressionTests(PdfiumFixture pdfium, ITestOutputHelper output)
    {
        _pdfium = pdfium;
        _output = output;
    }

    /// <summary>渲染 DPI：与 doc/03 基线约定一致。</summary>
    private const double RenderDpi = 150;
    /// <summary>单像素任一通道差异超过该值视为不同像素。</summary>
    private const int ChannelTolerance = 24;
    /// <summary>不同像素占全页比例超过该阈值判定回归。</summary>
    private const double MaxDiffPixelRatio = 0.002;

    [Theory]
    [InlineData("S1", 1)]
    [InlineData("S2", 2)]
    [InlineData("S3", 1)]
    [InlineData("S4", 2)]
    [InlineData("S5", 1)]
    [InlineData("S7", 1)]
    [InlineData("S8", 2)]
    [InlineData("S9", 2)]
    [InlineData("S10", 1)]
    [InlineData("S11", 1)]
    public void Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var docx = VisualSamples.Build(sampleId);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>PPTX 阶段视觉基线：P1（2.1 基础）、P2（2.2 主题与继承）、P3（2.3a 表格与组合）。</summary>
    [Theory]
    [InlineData("P1")]
    [InlineData("P2")]
    [InlineData("P3")]
    public void Pptx_Samples_MatchVisualBaselines(string sampleId)
    {
        using var pptx = VisualSamples.BuildPptx(sampleId);
        using var pdf = new MemoryStream();
        PptxConverter.Convert(pptx, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), 1);
    }

    /// <summary>XLSX 阶段视觉基线：X1（3.1 网格与样式）、X2（3.2 打印设置）、X3（3.3 图片与条件格式）。</summary>
    [Theory]
    [InlineData("X1", 1)]
    [InlineData("X2", 2)]
    [InlineData("X3", 1)]
    public void Xlsx_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var xlsx = VisualSamples.BuildXlsx(sampleId);
        using var pdf = new MemoryStream();
        XlsxConverter.Convert(xlsx, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>纯文本阶段视觉基线：T1（编码/中英混排/折行/制表符/换页符/自动分页）。</summary>
    [Theory]
    [InlineData("T1", 3)]
    public void Txt_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var txt = VisualSamples.BuildTxt(sampleId);
        using var pdf = new MemoryStream();
        TxtConverter.Convert(txt, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>图片阶段视觉基线：I1（多图合并：横向与纵向 A4 各一页）。</summary>
    [Theory]
    [InlineData("I1", 2)]
    public void Image_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        byte[][] images = VisualSamples.BuildImages(sampleId);
        using var pdf = new MemoryStream();
        ImageConverter.Convert(images, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>Markdown 阶段视觉基线：M1（标题/行内样式/列表/引用/代码块/跨页表格/图片/分隔线）。</summary>
    [Theory]
    [InlineData("M1", 2)]
    public void Markdown_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        string dir = Path.Combine(Path.GetTempPath(), "transtopdf-visual-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            // 视觉样本中的相对路径图片：写入临时目录并作为 imageBaseDirectory 传入
            File.WriteAllBytes(Path.Combine(dir, "figure.png"), ImageConversionTests.MakeRgbPng(48, 24));
            using var md = VisualSamples.BuildMarkdown(sampleId);
            using var pdf = new MemoryStream();
            MarkdownConverter.Convert(md, pdf, imageBaseDirectory: dir);
            AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    /// <summary>CSV / TSV 阶段视觉基线：C1（RFC 4180 与跨页表头）、C2（制表符分列与引号字面量）。</summary>
    [Theory]
    [InlineData("C1", 2)]
    [InlineData("C2", 1)]
    public void Tabular_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var stream = sampleId == "C1" ? VisualSamples.BuildCsv(sampleId) : VisualSamples.BuildTsv(sampleId);
        using var pdf = new MemoryStream();
        if (sampleId == "C1") CsvConverter.Convert(stream, pdf);
        else TsvConverter.Convert(stream, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>ODT 阶段视觉基线：O1（标题/样式/列表/表格/图片/页眉页脚/跨页）。</summary>
    [Theory]
    [InlineData("O1", 2)]
    public void Odt_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var odt = VisualSamples.BuildOdt(sampleId);
        using var pdf = new MemoryStream();
        OdtConverter.Convert(odt, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    /// <summary>ODS / ODP 阶段视觉基线：O2（网格/样式/数字/跨页表头）、O3（两页幻灯片）。</summary>
    [Theory]
    [InlineData("O2", 2)]
    [InlineData("O3", 2)]
    public void OdsOdp_Samples_MatchVisualBaselines(string sampleId, int expectedPages)
    {
        using var stream = sampleId == "O2" ? VisualSamples.BuildOds(sampleId) : VisualSamples.BuildOdp(sampleId);
        using var pdf = new MemoryStream();
        if (sampleId == "O2") OdsConverter.Convert(stream, pdf);
        else OdpConverter.Convert(stream, pdf);
        AssertVisualBaselines(sampleId, pdf.ToArray(), expectedPages);
    }

    private void AssertVisualBaselines(string sampleId, byte[] bytes, int expectedPages)
    {
        var pages = PdfiumHelper.RenderPagesRgb(bytes, RenderDpi);
        Assert.Equal(expectedPages, pages.Count);
        int fontRaw = PdfiumHelper.ExtractFontStreamLengths(bytes).Sum();
        int fontCompressed = PdfiumHelper.ExtractFontStreamCompressedLengths(bytes).Sum();
        _output.WriteLine($"[{sampleId}] 页数={pages.Count} PDF大小={bytes.Length}B 字体流(压缩)={fontCompressed}B 字体流(解压)={fontRaw}B 首张渲染={pages[0].Width}x{pages[0].Height}");

        string root = FindRepoRoot();
        string baselineDir = Path.Combine(root, "tests", "baselines");
        bool update = Environment.GetEnvironmentVariable("TRANSTOPDF_UPDATE_BASELINES") == "1";

        for (int i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            string baselinePath = Path.Combine(baselineDir, $"{sampleId}-p{i + 1}.png");
            byte[] actualPng = TestPng.EncodeRgb(page.Width, page.Height, page.Rgb);

            if (update)
            {
                Directory.CreateDirectory(baselineDir);
                File.WriteAllBytes(baselinePath, actualPng);
                continue;
            }

            if (!File.Exists(baselinePath))
                Assert.Fail($"缺少视觉基线 {baselinePath}；请以 TRANSTOPDF_UPDATE_BASELINES=1 重新生成并提交。");

            var baseline = TestPng.DecodeRgb(File.ReadAllBytes(baselinePath));
            Assert.Equal(baseline.Width, page.Width);
            Assert.Equal(baseline.Height, page.Height);

            var (diffPixels, diffImage) = Compare(baseline.Rgb, page.Rgb, page.Width, page.Height);
            double ratio = (double)diffPixels / (page.Width * page.Height);
            if (ratio > MaxDiffPixelRatio)
            {
                string outDir = Path.Combine(root, "scripts", "tmp", "visual");
                Directory.CreateDirectory(outDir);
                string prefix = Path.Combine(outDir, $"{sampleId}-p{i + 1}");
                File.WriteAllBytes(prefix + ".actual.png", actualPng);
                File.WriteAllBytes(prefix + ".diff.png", TestPng.EncodeRgb(page.Width, page.Height, diffImage));
                Assert.Fail($"{sampleId} 第 {i + 1} 页视觉回归差异 {ratio:P3}（{diffPixels} 像素），" +
                            $"超过阈值 {MaxDiffPixelRatio:P3}。差异图已输出到 {prefix}.diff.png");
            }
        }
    }

    [Fact]
    public void S6_LongDocument_OverHundredPagesAndRasterizes()
    {
        using var docx = VisualSamples.Build("S6");
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        _output.WriteLine($"[S6] 页数={pageCount} PDF大小={bytes.Length}B 抽取字符数={text.Length}");
        Assert.True(pageCount >= 100, $"S6 长文档应不少于 100 页，实际 {pageCount} 页。");
        Assert.Contains("第 1 段", text);
        Assert.Contains("长文档结束标记", text);

        // 全部页面可被 PDFium 正常解析与光栅化，验证 xref 与页面树完整
        Assert.Equal(0, PdfiumHelper.CountImageObjectsAndRender(bytes));

        string raw = Encoding.Latin1.GetString(bytes);
        Assert.Contains("xref", raw);
        Assert.Contains("startxref", raw);
        Assert.Contains("trailer", raw);
    }

    private static (int DiffPixels, byte[] DiffImage) Compare(byte[] expected, byte[] actual, int width, int height)
    {
        int pixelCount = width * height;
        byte[] diff = new byte[pixelCount * 3];
        int changed = 0;
        for (int i = 0; i < pixelCount; i++)
        {
            int o = i * 3;
            int dr = Math.Abs(expected[o] - actual[o]);
            int dg = Math.Abs(expected[o + 1] - actual[o + 1]);
            int db = Math.Abs(expected[o + 2] - actual[o + 2]);
            if (dr > ChannelTolerance || dg > ChannelTolerance || db > ChannelTolerance)
            {
                changed++;
                diff[o] = 255;
                diff[o + 1] = 0;
                diff[o + 2] = 0;
            }
            else
            {
                byte gray = (byte)((expected[o] + expected[o + 1] + expected[o + 2]) / 6 + 191);
                diff[o] = gray;
                diff[o + 1] = gray;
                diff[o + 2] = gray;
            }
        }
        return (changed, diff);
    }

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

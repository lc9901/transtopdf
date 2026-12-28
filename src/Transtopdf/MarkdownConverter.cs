using Transtopdf.Core;
using Transtopdf.Markdown;
using Transtopdf.Pdf;
using Transtopdf.PlainText;

namespace Transtopdf;

/// <summary>
/// Markdown → PDF 转换门面。全进程内运行，不依赖外部转换工具。
/// 支持 GFM 常见子集：ATX/Setext 标题、段落、粗体/斜体/删除线/行内代码/链接/自动链接/
/// 围栏代码块、有序与无序列表（含任务列表与嵌套）、引用、GFM 管道表格、分隔线与独占段落的
/// 本地 JPEG/PNG 图片；编码探测复用纯文本模块（UTF-8 / UTF-16 / GB18030）。
/// 版式为 A4 纵向、左右 60pt / 上下 64pt 页边距、正文 10.5pt / 1.7 倍行距。
/// 每次调用独立创建字体与布局实例，线程安全、可重入。
/// </summary>
public static class MarkdownConverter
{
    /// <summary>把 Markdown 流转换为 PDF 并写入输出流；相对路径图片按 imageBaseDirectory 解析（为空则跳过并告警）。</summary>
    public static void Convert(Stream markdown, Stream pdf, ConversionOptions? options = null,
        string? imageBaseDirectory = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = ConvertToBytes(markdown, options, imageBaseDirectory);
        pdf.Write(bytes, 0, bytes.Length);
    }

    /// <summary>按文件路径转换；相对路径图片以源 Markdown 所在目录为基准解析。</summary>
    public static void Convert(string markdownPath, string pdfPath, ConversionOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentException("输出路径不能为空。", nameof(pdfPath));
        using var output = File.Create(pdfPath);
        using var input = File.OpenRead(markdownPath);
        Convert(input, output, options, ResolveBaseDirectory(markdownPath));
    }

    /// <summary>异步版本；取消令牌在排队、转换与写出各阶段生效。</summary>
    public static async Task ConvertAsync(Stream markdown, Stream pdf, ConversionOptions? options = null,
        string? imageBaseDirectory = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(markdown, options, imageBaseDirectory), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>按文件路径异步转换；相对路径图片以源 Markdown 所在目录为基准解析。</summary>
    public static async Task ConvertAsync(string markdownPath, string pdfPath, ConversionOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentException("输出路径不能为空。", nameof(pdfPath));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        await using (var input = File.OpenRead(markdownPath))
        {
            string? baseDirectory = ResolveBaseDirectory(markdownPath);
            bytes = await Task.Run(() => ConvertToBytes(input, options, baseDirectory), cancellationToken)
                .ConfigureAwait(false);
        }
        await using var output = File.Create(pdfPath);
        await output.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    private static string? ResolveBaseDirectory(string markdownPath)
    {
        if (string.IsNullOrWhiteSpace(markdownPath)) return null;
        return Path.GetDirectoryName(Path.GetFullPath(markdownPath));
    }

    private static byte[] ConvertToBytes(Stream markdown, ConversionOptions? options, string? imageBaseDirectory)
    {
        if (markdown is null) throw new ArgumentNullException(nameof(markdown));
        var effective = options ?? new ConversionOptions();
        using var fonts = new FontResolver(effective);
        var warnings = new WarningSink();
        MarkdownDocument document = MarkdownParser.Parse(markdown, warnings);
        var layout = new MarkdownLayoutEngine(document, fonts, warnings, effective, imageBaseDirectory);
        IReadOnlyList<PdfPage> pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
        });
    }
}

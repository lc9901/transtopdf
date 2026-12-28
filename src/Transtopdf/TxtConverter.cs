using Transtopdf.Core;
using Transtopdf.Pdf;
using Transtopdf.PlainText;

namespace Transtopdf;

/// <summary>
/// 纯文本（TXT / LOG / CSV 等）→ PDF 转换门面。全进程内运行，不依赖 Office / WPS 或任何外部转换进程。
/// 每次调用独立创建编码探测、字体与布局实例，线程安全、可重入。
/// 编码按 BOM → 严格 UTF-8 → GB18030 顺序探测；版式为 A4 纵向、四边 1 英寸页边距、
/// 10.5pt（五号）字号、1.5 倍行距，默认字体取 <see cref="ConversionOptions.DefaultFontFamily"/>（缺省 SimHei）。
/// </summary>
public static class TxtConverter
{
    /// <summary>把纯文本流转换为 PDF 并写入输出流。</summary>
    public static void Convert(Stream txt, Stream pdf, ConversionOptions? options = null)
    {
        byte[] bytes = ConvertToBytes(txt, options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    /// <summary>异步版本；取消令牌在排队、转换与写出各阶段生效。</summary>
    public static async Task ConvertAsync(Stream txt, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(txt, options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>按文件路径转换（源文件只读打开，目标文件覆盖写入）。</summary>
    public static void Convert(string txtPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(txtPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    private static byte[] ConvertToBytes(Stream txt, ConversionOptions? options)
    {
        if (txt is null) throw new ArgumentNullException(nameof(txt));
        var effective = options ?? new ConversionOptions();

        using var fonts = new FontResolver(effective);
        var warnings = new WarningSink();
        var model = PlainTextParser.Parse(txt, warnings);
        var layout = new PlainTextLayoutEngine(model, fonts, warnings, effective);
        var pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
        });
    }
}

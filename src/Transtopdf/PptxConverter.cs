using Transtopdf.Core;
using Transtopdf.Pdf;
using Transtopdf.Pptx;

namespace Transtopdf;

/// <summary>
/// PPTX → PDF 转换门面。全进程内运行，不依赖 Office / WPS / OnlyOffice / LibreOffice。
/// 每次调用独立创建解析、字体与布局实例，线程安全、可重入。
/// </summary>
public static class PptxConverter
{
    public static void Convert(Stream pptx, Stream pdf, ConversionOptions? options = null)
    {
        byte[] bytes = ConvertToBytes(pptx, options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    public static async Task ConvertAsync(Stream pptx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(pptx, options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public static void Convert(string pptxPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(pptxPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    private static byte[] ConvertToBytes(Stream pptx, ConversionOptions? options)
    {
        if (pptx is null) throw new ArgumentNullException(nameof(pptx));
        var effective = options ?? new ConversionOptions();

        using var fonts = new FontResolver(effective);
        var warnings = new WarningSink();
        var model = PptxParser.Parse(pptx, effective, warnings);
        var layout = new PptxLayoutEngine(model, fonts, warnings);
        var pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
        });
    }
}

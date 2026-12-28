using Transtopdf.Core;
using Transtopdf.Pdf;
using Transtopdf.Xlsx;

namespace Transtopdf;

/// <summary>
/// XLSX → PDF 转换门面。全进程内运行，不依赖 Office / WPS / OnlyOffice / LibreOffice。
/// 每次调用独立创建解析、字体与布局实例，线程安全、可重入。
/// </summary>
public static class XlsxConverter
{
    public static void Convert(Stream xlsx, Stream pdf, ConversionOptions? options = null)
    {
        byte[] bytes = ConvertToBytes(xlsx, options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    public static async Task ConvertAsync(Stream xlsx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(xlsx, options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public static void Convert(string xlsxPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(xlsxPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    private static byte[] ConvertToBytes(Stream xlsx, ConversionOptions? options)
    {
        if (xlsx is null) throw new ArgumentNullException(nameof(xlsx));
        var effective = options ?? new ConversionOptions();

        using var fonts = new FontResolver(effective);
        var warnings = new WarningSink();
        var model = XlsxParser.Parse(xlsx, effective, warnings);
        var layout = new XlsxLayoutEngine(model, fonts, warnings);
        var pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
        });
    }
}

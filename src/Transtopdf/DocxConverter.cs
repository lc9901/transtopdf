using Transtopdf.Core;
using Transtopdf.Docx;
using Transtopdf.Pdf;

namespace Transtopdf;

/// <summary>
/// DOCX → PDF 转换门面。全进程内运行，不依赖 Office / WPS / OnlyOffice / LibreOffice。
/// 每次调用独立创建解析、字体与布局实例，线程安全、可重入。
/// </summary>
public static class DocxConverter
{
    public static void Convert(Stream docx, Stream pdf, ConversionOptions? options = null)
    {
        byte[] bytes = ConvertToBytes(docx, options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    public static async Task ConvertAsync(Stream docx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(docx, options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public static void Convert(string docxPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(docxPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    private static byte[] ConvertToBytes(Stream docx, ConversionOptions? options)
    {
        if (docx is null) throw new ArgumentNullException(nameof(docx));
        var effective = options ?? new ConversionOptions();

        using var fonts = new FontResolver(effective);
        var model = DocxParser.Parse(docx, effective);
        fonts.RegisterAliases(model.FontAliases);
        var layout = new LayoutEngine(model, effective, fonts);
        var pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
            Outlines = layout.Outlines,
        });
    }
}

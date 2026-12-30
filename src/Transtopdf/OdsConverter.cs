using Transtopdf.Core;
using Transtopdf.Odf;

namespace Transtopdf;

/// <summary>
/// ODS（OpenDocument Spreadsheet）→ PDF 转换门面。全进程内解析 ZIP/XML，
/// 不依赖 LibreOffice 或外部进程，不新增运行时依赖。线程安全、可重入。
/// </summary>
public static class OdsConverter
{
    public static void Convert(Stream ods, Stream pdf, ConversionOptions? options = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = OdfPipeline.Convert(ods, OdfPipeline.MimeSpreadsheet, options, OdsParser.Parse,
            (doc, text, warnings) => new OdsLayoutEngine(doc, text, warnings).Layout());
        pdf.Write(bytes, 0, bytes.Length);
    }

    public static void Convert(string odsPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(odsPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    public static async Task ConvertAsync(Stream ods, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => OdfPipeline.Convert(ods, OdfPipeline.MimeSpreadsheet, options,
            OdsParser.Parse, (doc, text, warnings) => new OdsLayoutEngine(doc, text, warnings).Layout()),
            cancellationToken).ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public static async Task ConvertAsync(string odsPath, string pdfPath,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        await using (var input = File.OpenRead(odsPath))
            bytes = await Task.Run(() => OdfPipeline.Convert(input, OdfPipeline.MimeSpreadsheet, options,
                OdsParser.Parse, (doc, text, warnings) => new OdsLayoutEngine(doc, text, warnings).Layout()),
                cancellationToken).ConfigureAwait(false);
        await using var output = File.Create(pdfPath);
        await output.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }
}

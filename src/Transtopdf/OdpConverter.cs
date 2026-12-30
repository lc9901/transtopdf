using Transtopdf.Core;
using Transtopdf.Odf;

namespace Transtopdf;

/// <summary>
/// ODP（OpenDocument Presentation）→ PDF 转换门面。全进程内解析 ZIP/XML，
/// 不依赖 LibreOffice 或外部进程，不新增运行时依赖。线程安全、可重入。
/// </summary>
public static class OdpConverter
{
    public static void Convert(Stream odp, Stream pdf, ConversionOptions? options = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = OdfPipeline.Convert(odp, OdfPipeline.MimePresentation, options, OdpParser.Parse,
            (doc, text, warnings) => new OdpLayoutEngine(doc, text, warnings).Layout());
        pdf.Write(bytes, 0, bytes.Length);
    }

    public static void Convert(string odpPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(odpPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    public static async Task ConvertAsync(Stream odp, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => OdfPipeline.Convert(odp, OdfPipeline.MimePresentation, options,
            OdpParser.Parse, (doc, text, warnings) => new OdpLayoutEngine(doc, text, warnings).Layout()),
            cancellationToken).ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public static async Task ConvertAsync(string odpPath, string pdfPath,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        await using (var input = File.OpenRead(odpPath))
            bytes = await Task.Run(() => OdfPipeline.Convert(input, OdfPipeline.MimePresentation, options,
                OdpParser.Parse, (doc, text, warnings) => new OdpLayoutEngine(doc, text, warnings).Layout()),
                cancellationToken).ConfigureAwait(false);
        await using var output = File.Create(pdfPath);
        await output.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }
}

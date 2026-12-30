using Transtopdf.Core;
using Transtopdf.Pdf;
using Transtopdf.PlainText;

namespace Transtopdf.Odf;

/// <summary>ODT / ODS / ODP 三类转换器共用的管线：安全解包 → 解析 → 布局 → 子集化 PDF 写入。</summary>
internal static class OdfPipeline
{
    public const string MimeText = "application/vnd.oasis.opendocument.text";
    public const string MimeSpreadsheet = "application/vnd.oasis.opendocument.spreadsheet";
    public const string MimePresentation = "application/vnd.oasis.opendocument.presentation";

    public static byte[] Convert(Stream input, string expectedMime, ConversionOptions? options,
        Func<OdfPackage, OdfDocument> parse,
        Func<OdfDocument, OdfTextLayout, WarningSink, IReadOnlyList<PdfPage>> layout)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        var effective = options ?? new ConversionOptions();
        var warnings = new WarningSink();
        OdfPackage package = OdfPackage.Open(input, expectedMime, effective, warnings);
        OdfDocument doc = parse(package);
        using var fonts = new FontResolver(effective);
        var text = new OdfTextLayout(fonts, effective.DefaultFontFamily);
        IReadOnlyList<PdfPage> pages = layout(doc, text, warnings);
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
            Outlines = doc.Outlines.Count > 0 ? doc.Outlines : null,
        });
    }
}

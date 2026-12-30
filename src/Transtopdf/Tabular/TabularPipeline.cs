using Transtopdf.Core;
using Transtopdf.Pdf;
using Transtopdf.PlainText;

namespace Transtopdf.Tabular;

/// <summary>CSV / TSV 两个门面共用的转换管线（解析 → 布局 → PDF 写入）。</summary>
internal static class TabularPipeline
{
    public static byte[] ConvertToBytes(Stream input, char delimiter, ConversionOptions? options)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        var effective = options ?? new ConversionOptions();
        using var fonts = new FontResolver(effective);
        var warnings = new WarningSink();
        var model = TabularParser.Parse(input, delimiter, warnings);
        var layout = new TabularLayoutEngine(model, fonts, warnings, effective);
        IReadOnlyList<PdfPage> pages = layout.Layout();
        return PdfWriter.Write(pages, new PdfWriterOptions { CreationTime = DateTimeOffset.UtcNow });
    }
}

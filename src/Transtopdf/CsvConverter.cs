using Transtopdf.Core;
using Transtopdf.Tabular;

namespace Transtopdf;

/// <summary>
/// CSV（逗号分隔，RFC 4180）→ PDF 转换门面。全进程内运行，不依赖外部转换工具。
/// 自动探测编码、按内容分配列宽、首行表头加粗并跨页重复；每次调用独立创建实例，线程安全、可重入。
/// </summary>
public static class CsvConverter
{
    /// <summary>把 CSV 流转换为 PDF 并写入输出流。</summary>
    public static void Convert(Stream csv, Stream pdf, ConversionOptions? options = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = TabularPipeline.ConvertToBytes(csv, ',', options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    /// <summary>按文件路径转换 CSV → PDF。</summary>
    public static void Convert(string csvPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(csvPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    /// <summary>异步把 CSV 流转换为 PDF 并写入输出流。</summary>
    public static async Task ConvertAsync(Stream csv, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => TabularPipeline.ConvertToBytes(csv, ',', options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>按文件路径异步转换 CSV → PDF。</summary>
    public static async Task ConvertAsync(string csvPath, string pdfPath,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        await using (var input = File.OpenRead(csvPath))
            bytes = await Task.Run(() => TabularPipeline.ConvertToBytes(input, ',', options), cancellationToken)
                .ConfigureAwait(false);
        await using var output = File.Create(pdfPath);
        await output.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }
}

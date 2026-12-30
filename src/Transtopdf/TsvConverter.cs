using Transtopdf.Core;
using Transtopdf.Tabular;

namespace Transtopdf;

/// <summary>
/// TSV（制表符分隔）→ PDF 转换门面。按 \t 切列，引号视为普通字符；其余版式与 CSV 一致。
/// 每次调用独立创建实例，线程安全、可重入。
/// </summary>
public static class TsvConverter
{
    /// <summary>把 TSV 流转换为 PDF 并写入输出流。</summary>
    public static void Convert(Stream tsv, Stream pdf, ConversionOptions? options = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = TabularPipeline.ConvertToBytes(tsv, '\t', options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    /// <summary>按文件路径转换 TSV → PDF。</summary>
    public static void Convert(string tsvPath, string pdfPath, ConversionOptions? options = null)
    {
        using var input = File.OpenRead(tsvPath);
        using var output = File.Create(pdfPath);
        Convert(input, output, options);
    }

    /// <summary>异步把 TSV 流转换为 PDF 并写入输出流。</summary>
    public static async Task ConvertAsync(Stream tsv, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => TabularPipeline.ConvertToBytes(tsv, '\t', options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>按文件路径异步转换 TSV → PDF。</summary>
    public static async Task ConvertAsync(string tsvPath, string pdfPath,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes;
        await using (var input = File.OpenRead(tsvPath))
            bytes = await Task.Run(() => TabularPipeline.ConvertToBytes(input, '\t', options), cancellationToken)
                .ConfigureAwait(false);
        await using var output = File.Create(pdfPath);
        await output.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }
}

using Transtopdf.Core;
using Transtopdf.Image;
using Transtopdf.Pdf;

namespace Transtopdf;

/// <summary>
/// 图片（JPEG / PNG）→ PDF 转换门面。全进程内运行，不重编码图片字节（JPEG 走 /DCTDecode、
/// PNG 走 FlateDecode 透传）。一张图片一页，页面按图片方向取 A4 纵向或横向，图片等比缩放居中；
/// 多张图片按传入顺序合并为一本 PDF。每次调用独立创建布局与写入实例，线程安全、可重入。
/// </summary>
public static class ImageConverter
{
    /// <summary>把单张图片流转换为单页 PDF 并写入输出流。</summary>
    public static void Convert(Stream image, Stream pdf, ConversionOptions? options = null)
    {
        if (image is null) throw new ArgumentNullException(nameof(image));
        Convert(new[] { ImageInput.Read(image) }, pdf, options);
    }

    /// <summary>把多张图片字节按顺序合并为一本 PDF（一张一页）并写入输出流。</summary>
    public static void Convert(IReadOnlyList<byte[]> images, Stream pdf, ConversionOptions? options = null)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        byte[] bytes = ConvertToBytes(images, options);
        pdf.Write(bytes, 0, bytes.Length);
    }

    /// <summary>按文件路径转换单张图片（源文件只读打开，目标文件覆盖写入）。</summary>
    public static void Convert(string imagePath, string pdfPath, ConversionOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentException("输出路径不能为空。", nameof(pdfPath));
        Convert(new[] { ImageInput.ReadFile(imagePath) }, pdfPath, options);
    }

    /// <summary>按文件路径列表把多张图片按顺序合并为一本 PDF（源文件只读打开，目标文件覆盖写入）。</summary>
    public static void Convert(IReadOnlyList<string> imagePaths, string pdfPath, ConversionOptions? options = null)
    {
        if (imagePaths is null) throw new ArgumentNullException(nameof(imagePaths));
        if (string.IsNullOrWhiteSpace(pdfPath)) throw new ArgumentException("输出路径不能为空。", nameof(pdfPath));
        var blobs = new List<byte[]>(imagePaths.Count);
        foreach (string path in imagePaths)
            blobs.Add(ImageInput.ReadFile(path));
        using var output = File.Create(pdfPath);
        Convert(blobs, output, options);
    }

    /// <summary>单张图片的异步版本；取消令牌在排队与写出阶段生效。</summary>
    public static async Task ConvertAsync(Stream image, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (image is null) throw new ArgumentNullException(nameof(image));
        cancellationToken.ThrowIfCancellationRequested();
        byte[][] images = { ImageInput.Read(image) };
        await ConvertAsync(images, pdf, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>多张图片的异步版本；取消令牌在排队与写出阶段生效。</summary>
    public static async Task ConvertAsync(IReadOnlyList<byte[]> images, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (pdf is null) throw new ArgumentNullException(nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await Task.Run(() => ConvertToBytes(images, options), cancellationToken)
            .ConfigureAwait(false);
        await pdf.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    private static void Convert(IReadOnlyList<byte[]> blobs, string pdfPath, ConversionOptions? options)
    {
        using var output = File.Create(pdfPath);
        Convert(blobs, output, options);
    }

    private static byte[] ConvertToBytes(IReadOnlyList<byte[]> images, ConversionOptions? options)
    {
        if (images is null) throw new ArgumentNullException(nameof(images));
        var effective = options ?? new ConversionOptions();
        var warnings = new WarningSink();
        var pages = ImageLayoutEngine.Layout(images, effective, warnings);
        return PdfWriter.Write(pages, new PdfWriterOptions
        {
            CreationTime = DateTimeOffset.UtcNow,
        });
    }
}

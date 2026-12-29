using Transtopdf.Core;

namespace Transtopdf.Image;

/// <summary>
/// 图片布局引擎：唯一几何来源。一张图片一页，页面按图片方向取 A4 纵向或横向
/// （宽 &gt; 高 用横向 841.89 × 595.28 pt，否则纵向 595.28 × 841.89 pt），
/// 图片按像素尺寸等比缩放到页面内并水平/垂直居中（无页边距，保留原始比例）。
/// 坐标系：输出 <see cref="DrawImageCommand"/> 使用 PDF point、原点左下、Y 轴向上。
/// </summary>
internal sealed class ImageLayoutEngine
{
    /// <summary>A4 纵向宽度（pt）。</summary>
    public const double A4Width = 595.28;
    /// <summary>A4 纵向高度（pt）。</summary>
    public const double A4Height = 841.89;
    /// <summary>单份 PDF 最大页数（即最大图片数）；超出截断并告警。</summary>
    public const int MaxPages = 500;

    /// <summary>
    /// 把图片字节列表排版为 PDF 页面。不支持的格式按 <see cref="ConversionOptions.ImageFallback"/>
    /// 处理：<see cref="ImageFallbackPolicy.Throw"/> 抛异常，其余策略告警并跳过（图片无法用占位框表达）。
    /// 全部图片均不可用时抛 <see cref="ConversionException"/>，不输出空白 PDF。
    /// </summary>
    public static IReadOnlyList<PdfPage> Layout(IReadOnlyList<byte[]> images, ConversionOptions options,
        WarningSink warnings)
    {
        if (images is null) throw new ArgumentNullException(nameof(images));
        var pages = new List<PdfPage>(Math.Min(images.Count, MaxPages));

        for (int i = 0; i < images.Count; i++)
        {
            if (pages.Count >= MaxPages)
            {
                warnings.Add($"图片数量超过 {MaxPages} 页上限，已截断后续 {images.Count - i} 张。");
                break;
            }

            byte[] data = images[i] ?? Array.Empty<byte>();
            PdfImageSource? source = PdfImageSource.TryCreate(data);
            if (source is null)
            {
                string message = $"第 {i + 1} 张图片无法识别为 JPEG 或 PNG，已跳过。";
                if (options.ImageFallback == ImageFallbackPolicy.Throw)
                    throw new ConversionException($"第 {i + 1} 张图片格式不受支持（仅支持 JPEG 与 PNG）。");
                warnings.Add(message);
                continue;
            }

            pages.Add(BuildPage(source));
        }

        if (pages.Count == 0)
            throw new ConversionException("没有可转换的图片（仅支持 JPEG 与 PNG）。");
        return pages;
    }

    private static PdfPage BuildPage(PdfImageSource source)
    {
        bool landscape = source.PixelWidth > source.PixelHeight;
        double pageWidth = landscape ? A4Height : A4Width;
        double pageHeight = landscape ? A4Width : A4Height;

        double scale = Math.Min(pageWidth / source.PixelWidth, pageHeight / source.PixelHeight);
        double width = source.PixelWidth * scale;
        double height = source.PixelHeight * scale;
        double x = (pageWidth - width) / 2;
        double y = (pageHeight - height) / 2;

        var commands = new DrawCommand[] { new DrawImageCommand(x, y, width, height, source) };
        return new PdfPage(pageWidth, pageHeight, commands);
    }
}

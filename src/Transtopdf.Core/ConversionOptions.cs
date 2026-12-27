namespace Transtopdf;

/// <summary>无法直接嵌入 PDF 的图片/图形处理策略。</summary>
public enum ImageFallbackPolicy
{
    /// <summary>绘制占位框并在日志中给出告警，不中断转换。</summary>
    PlaceholderWithWarning = 0,
    /// <summary>跳过并在日志中给出告警，不中断转换。</summary>
    SkipWithWarning = 1,
    /// <summary>直接抛出 <see cref="ConversionException"/>。</summary>
    Throw = 2,
}

/// <summary>公开转换选项。每次转换独立传入，无静态全局可变状态。</summary>
public sealed class ConversionOptions
{
    /// <summary>额外字体搜索目录，优先于系统字体目录。</summary>
    public IReadOnlyList<string>? FontDirectories { get; set; }

    /// <summary>字体回退顺序（家族名），在目标字体缺失时依次尝试。</summary>
    public IReadOnlyList<string>? FontFallbacks { get; set; }

    /// <summary>当文档中未指定有效字体时使用的默认字体家族名。</summary>
    public string DefaultFontFamily { get; set; } = "SimHei";

    /// <summary>OOXML ZIP 最大条目数。</summary>
    public int MaxZipEntries { get; set; } = 4096;

    /// <summary>单个 ZIP 条目最大解压字节数。</summary>
    public long MaxUncompressedEntryBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>全部 ZIP 条目最大解压总字节数。</summary>
    public long MaxTotalUncompressedBytes { get; set; } = 1024L * 1024 * 1024;

    /// <summary>默认接受修订（w:ins 保留、w:del 忽略）。</summary>
    public bool AcceptRevisions { get; set; } = true;

    /// <summary>不支持的图片/图形策略。</summary>
    public ImageFallbackPolicy ImageFallback { get; set; } = ImageFallbackPolicy.PlaceholderWithWarning;
}

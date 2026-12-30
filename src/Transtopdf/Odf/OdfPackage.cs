using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Odf;

internal static class OdfNs
{
    public static readonly XNamespace Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    public static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    public static readonly XNamespace Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    public static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    public static readonly XNamespace Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    public static readonly XNamespace Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    public static readonly XNamespace Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    public static readonly XNamespace Xlink = "http://www.w3.org/1999/xlink";
    public static readonly XNamespace Presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
    public static readonly XNamespace Number = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";

    public static string? Attr(this XElement element, XNamespace ns, string name)
        => element.Attribute(ns + name)?.Value;

    public static int IntAttr(this XElement element, XNamespace ns, string name, int fallback = 1)
        => int.TryParse(element.Attribute(ns + name)?.Value, out int v) ? v : fallback;
}

/// <summary>ODF 长度与颜色换算（统一转为 PDF point 与 RGB，禁止散落进布局层）。</summary>
internal static class OdfUnits
{
    public static double ToPoints(string? raw, double relativeTo = 0)
    {
        if (string.IsNullOrWhiteSpace(raw)) return 0;
        string s = raw.Trim();
        int i = 0;
        if (i < s.Length && (s[i] == '+' || s[i] == '-')) i++;
        while (i < s.Length && (char.IsDigit(s[i]) || s[i] == '.')) i++;
        if (i == 0 || !double.TryParse(s[..i], System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out double value))
            return 0;
        string unit = s[i..].Trim().ToLowerInvariant();
        return unit switch
        {
            "cm" => value * 72.0 / 2.54,
            "mm" => value * 72.0 / 25.4,
            "in" => value * 72.0,
            "pt" => value,
            "pc" => value * 12.0,
            "px" => value * 0.75,
            "%" => relativeTo * value / 100.0,
            _ => value, // 无单位按 pt（ODF 规范允许部分属性省略单位）
        };
    }

    public static PdfColor? ParseColor(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        string s = raw.Trim();
        if (s.Equals("transparent", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("none", StringComparison.OrdinalIgnoreCase) ||
            s.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase))
            return null;
        if (s.StartsWith('#'))
        {
            string hex = s[1..];
            if (hex.Length == 3)
                hex = string.Concat(hex.Select(ch => ch.ToString() + ch));
            if (hex.Length == 6 &&
                byte.TryParse(hex[..2], System.Globalization.NumberStyles.HexNumber, null, out byte r) &&
                byte.TryParse(hex[2..4], System.Globalization.NumberStyles.HexNumber, null, out byte g) &&
                byte.TryParse(hex[4..6], System.Globalization.NumberStyles.HexNumber, null, out byte b))
                return new PdfColor(r, g, b);
        }
        return null;
    }
}

/// <summary>
/// ODF 包安全读取：校验 mimetype、ZIP 条目数/解压上限/路径穿越，XML 禁用 DTD 与外部实体。
/// 不下载任何外部关系，图片仅从包内 Pictures/ 读取。
/// </summary>
internal sealed class OdfPackage
{
    public const long MaxInputBytes = 50L * 1024 * 1024;

    public XDocument Content { get; }
    public XDocument Styles { get; }
    public OdfStyleResolver StyleResolver { get; }
    public Dictionary<string, byte[]> Pictures { get; } = new(StringComparer.Ordinal);
    public WarningSink Warnings { get; }
    public ConversionOptions Options { get; }

    private OdfPackage(XDocument content, XDocument styles, ConversionOptions options, WarningSink warnings,
        Dictionary<string, byte[]> pictures)
    {
        Content = content;
        Styles = styles;
        Options = options;
        Warnings = warnings;
        Pictures = pictures;
        StyleResolver = new OdfStyleResolver(content, styles);
    }

    public static OdfPackage Open(Stream input, string expectedMime, ConversionOptions options, WarningSink warnings)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        using var buffer = new MemoryStream();
        input.CopyTo(buffer);
        byte[] data = buffer.ToArray();
        if (data.Length > MaxInputBytes)
            throw new ConversionException($"ODF 输入超过 {MaxInputBytes / (1024 * 1024)} MB 上限，无法转换。");

        using var archive = new ZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
        if (archive.Entries.Count > options.MaxZipEntries)
            throw new ConversionException($"ODF ZIP 条目数超过 {options.MaxZipEntries} 上限，无法转换。");

        // ODF 规范：mimetype 必须为首个条目且未压缩
        if (archive.Entries.Count == 0 || archive.Entries[0].FullName != "mimetype")
            throw new ConversionException("ODF 包缺少首个 mimetype 条目。");
        string mime = System.Text.Encoding.UTF8.GetString(
            ReadEntry(archive.Entries[0], 4096, options, warnings, countTowardTotal: false)).Trim();
        if (!mime.Equals(expectedMime, StringComparison.Ordinal))
            throw new ConversionException($"ODF 文档类型不匹配：期望 {expectedMime}，实际 {mime}。");

        XDocument? content = null;
        XDocument? styles = null;
        var pictures = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long total = 0;
        foreach (var entry in archive.Entries)
        {
            ValidatePath(entry.FullName);
            string name = entry.FullName;
            if (name == "mimetype" || name.EndsWith('/')) continue;

            byte[] bytes = ReadEntry(entry, options.MaxUncompressedEntryBytes, options, warnings,
                countTowardTotal: true, currentTotal: total);
            total += bytes.Length;
            if (total > options.MaxTotalUncompressedBytes)
                throw new ConversionException($"ODF 解压总大小超过 {options.MaxTotalUncompressedBytes} 上限，无法转换。");

            if (name == "content.xml") content = LoadXml(bytes);
            else if (name == "styles.xml") styles = LoadXml(bytes);
            else if (name.StartsWith("Pictures/", StringComparison.OrdinalIgnoreCase))
                pictures[name] = bytes;
        }

        if (content is null) throw new ConversionException("ODF 包缺少 content.xml。");
        return new OdfPackage(content, styles ?? new XDocument(), options, warnings, pictures);
    }

    private static void ValidatePath(string fullName)
    {
        if (fullName.StartsWith('/') || fullName.StartsWith('\\') ||
            fullName.Contains("..", StringComparison.Ordinal) ||
            fullName.Contains('\\') ||
            (fullName.Length >= 2 && char.IsLetter(fullName[0]) && fullName[1] == ':'))
            throw new ConversionException("ODF 包包含不安全的条目路径。");
    }

    private static byte[] ReadEntry(ZipArchiveEntry entry, long maxBytes, ConversionOptions options,
        WarningSink warnings, bool countTowardTotal, long currentTotal = 0)
    {
        if (entry.Length > maxBytes || (countTowardTotal && currentTotal + entry.Length > options.MaxTotalUncompressedBytes))
            throw new ConversionException($"ODF 条目 {entry.FullName} 解压大小超过安全上限。");
        using var stream = entry.Open();
        using var ms = new MemoryStream();
        byte[] chunk = new byte[81920];
        long read = 0;
        int n;
        while ((n = stream.Read(chunk, 0, chunk.Length)) > 0)
        {
            read += n;
            if (read > maxBytes || (countTowardTotal && currentTotal + read > options.MaxTotalUncompressedBytes))
                throw new ConversionException($"ODF 条目 {entry.FullName} 解压大小超过安全上限。");
            ms.Write(chunk, 0, n);
        }
        return ms.ToArray();
    }

    private static XDocument LoadXml(byte[] bytes)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreWhitespace = true,
        };
        using var reader = XmlReader.Create(new MemoryStream(bytes, writable: false), settings);
        return XDocument.Load(reader);
    }

    /// <summary>解析图片引用（href 为包内路径），仅返回可直接嵌入 PDF 的 JPEG/PNG。</summary>
    public PdfImageSource? ResolveImage(string? href)
    {
        if (string.IsNullOrWhiteSpace(href)) return null;
        string path = href.Trim();
        if (path.StartsWith("http:", StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith("https:", StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith("file:", StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            Warnings.Add("已跳过 ODF 外部或内联图片引用：" + path.Split(';')[0]);
            return null;
        }
        path = path.TrimStart('.', '/');
        if (!Pictures.TryGetValue(path, out byte[]? bytes))
        {
            Warnings.Add("ODF 图片资源缺失：" + path);
            return null;
        }
        PdfImageSource? image = PdfImageSource.TryCreate(bytes);
        if (image is null)
        {
            if (Options.ImageFallback == ImageFallbackPolicy.Throw)
                throw new ConversionException($"ODF 图片 {path} 不是可直接嵌入的 JPEG/PNG。");
            Warnings.Add("ODF 图片格式不支持，已按回退策略跳过：" + path);
        }
        return image;
    }
}

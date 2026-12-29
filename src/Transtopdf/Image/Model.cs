namespace Transtopdf.Image;

/// <summary>图片转换的去重告警收集器（与其它格式模块同形，各自 internal 保持项目间零耦合）。</summary>
internal sealed class WarningSink
{
    private readonly List<string> _items = new();
    private readonly HashSet<string> _seen = new(StringComparer.Ordinal);

    public IReadOnlyList<string> Items => _items;

    public void Add(string message)
    {
        if (_seen.Add(message)) _items.Add(message);
    }
}

/// <summary>图片输入字节读取（带上限，防超大文件占满内存）。</summary>
internal static class ImageInput
{
    /// <summary>单张图片字节上限（100 MB）。</summary>
    public const int MaxImageBytes = 100 * 1024 * 1024;

    public static byte[] Read(Stream input)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        using var buffer = new MemoryStream();
        byte[] chunk = new byte[81920];
        int read;
        while ((read = input.Read(chunk, 0, chunk.Length)) > 0)
        {
            if (buffer.Length + read > MaxImageBytes)
                throw new Core.ConversionException(
                    $"单张图片超过 {MaxImageBytes / (1024 * 1024)} MB 上限，已拒绝转换。");
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    public static byte[] ReadFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("图片路径不能为空。", nameof(path));
        using var stream = File.OpenRead(path);
        return Read(stream);
    }
}

using System.Globalization;

namespace Transtopdf.Core;

/// <summary>
/// 按 OOXML 字体家族名解析本机字体文件与 TTC face 索引，并复用 HarfBuzz 整形 face。
/// 每次转换创建一个实例，不跨调用共享状态。
/// </summary>
internal sealed class FontResolver : IDisposable
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    // 常见中英文字体家族名 → 候选文件名（按优先级排列，含粗体变体）
    private static readonly Dictionary<string, string[]> KnownFonts = new(StringComparer.OrdinalIgnoreCase)
    {
        ["SimHei"] = new[] { "simhei.ttf" },
        ["黑体"] = new[] { "simhei.ttf" },
        ["SimSun"] = new[] { "simsun.ttc", "simsunb.ttf" },
        ["宋体"] = new[] { "simsun.ttc", "simsunb.ttf" },
        ["NSimSun"] = new[] { "simsun.ttc" },
        ["Microsoft YaHei"] = new[] { "msyh.ttc", "msyhbd.ttc" },
        ["微软雅黑"] = new[] { "msyh.ttc", "msyhbd.ttc" },
        ["KaiTi"] = new[] { "simkai.ttf" },
        ["楷体"] = new[] { "simkai.ttf" },
        ["FangSong"] = new[] { "simfang.ttf" },
        ["仿宋"] = new[] { "simfang.ttf" },
        ["DengXian"] = new[] { "Deng.ttf", "Dengb.ttf" },
        ["等线"] = new[] { "Deng.ttf", "Dengb.ttf" },
        ["Arial"] = new[] { "arial.ttf", "arialbd.ttf" },
        ["Times New Roman"] = new[] { "times.ttf", "timesbd.ttf" },
        ["Calibri"] = new[] { "calibri.ttf", "calibrib.ttf" },
        ["Cambria"] = new[] { "cambria.ttc", "cambriab.ttf" },
        ["Segoe UI"] = new[] { "segoeui.ttf", "segoeuib.ttf" },
        ["Courier New"] = new[] { "cour.ttf", "courbd.ttf" },
        ["Georgia"] = new[] { "georgia.ttf", "georgiab.ttf" },
        ["Verdana"] = new[] { "verdana.ttf", "verdanab.ttf" },
    };

    private static readonly string[] LastResortFiles =
        { "simhei.ttf", "msyh.ttc", "simsun.ttc", "arial.ttf" };

    private readonly ConversionOptions _options;
    private readonly List<string> _directories;
    private readonly Dictionary<string, FontSource> _cache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<FontSource, HarfBuzzNative.HarfBuzzFace> _faces = new();
    private readonly Dictionary<FontSource, int> _upem = new();
    private bool _disposed;

    public FontResolver(ConversionOptions options)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _directories = new List<string>();
        if (options.FontDirectories is not null)
        {
            foreach (string dir in options.FontDirectories)
            {
                if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir) && !_directories.Contains(dir))
                    _directories.Add(dir);
            }
        }

        string windowsFonts = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (Directory.Exists(windowsFonts) && !_directories.Contains(windowsFonts))
            _directories.Add(windowsFonts);

        string linuxFonts = "/usr/share/fonts";
        if (Directory.Exists(linuxFonts) && !_directories.Contains(linuxFonts))
            _directories.Add(linuxFonts);
    }

    /// <summary>解析字体；找不到时按 FontFallbacks 与系统兜底字体回退，全部失败才抛异常。</summary>
    public FontSource Resolve(string? familyName, bool bold = false, bool italic = false)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        string normalized = Normalize(familyName);
        string key = normalized + "|" + (bold ? "B" : "") + (italic ? "I" : "");
        if (_cache.TryGetValue(key, out FontSource? existing))
            return existing;

        var candidates = new List<string>();
        AddCandidateNames(candidates, normalized, bold);
        if (!string.IsNullOrEmpty(Normalize(_options.DefaultFontFamily)))
            AddCandidateNames(candidates, Normalize(_options.DefaultFontFamily), bold);
        if (_options.FontFallbacks is not null)
        {
            foreach (string fallback in _options.FontFallbacks)
                AddCandidateNames(candidates, Normalize(fallback), bold);
        }
        foreach (string last in LastResortFiles)
            if (!candidates.Contains(last, StringComparer.OrdinalIgnoreCase))
                candidates.Add(last);

        foreach (string fileName in candidates)
        {
            FontSource? found = TryFind(fileName, normalized, bold, italic);
            if (found is not null)
            {
                _cache[key] = found;
                return found;
            }
        }

        throw new ConversionException(
            "未找到可用字体，请通过 ConversionOptions.FontDirectories 指定字体目录。");
    }

    /// <summary>用 HarfBuzz 整形文本，返回 GID 与设计单位 advance。</summary>
    public IReadOnlyList<ShapedGlyph> Shape(string text, FontSource font)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (!_faces.TryGetValue(font, out HarfBuzzNative.HarfBuzzFace? face))
        {
            face = new HarfBuzzNative.HarfBuzzFace(font.Data, font.FaceIndex);
            _faces[font] = face;
        }
        return face.Shape(text);
    }

    /// <summary>字形序列在指定字号下的总宽度（point）。</summary>
    public double MeasureWidth(IReadOnlyList<ShapedGlyph> glyphs, FontSource font, double fontSize)
    {
        if (!_upem.TryGetValue(font, out int upem))
        {
            upem = TrueTypeFont.Parse(font.Data, font.FaceIndex).UnitsPerEm;
            _upem[font] = upem;
        }
        if (upem <= 0) upem = 1000;

        double units = 0;
        foreach (var glyph in glyphs)
            units += glyph.XAdvance;
        return units * fontSize / upem;
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        foreach (var face in _faces.Values)
            face.Dispose();
        _faces.Clear();
    }

    private static string Normalize(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return "";
        string s = name.Trim().Trim('"', '\'');
        // 去掉 "SimHei (Body)" 等装饰后缀
        int paren = s.IndexOf('(');
        if (paren > 0) s = s[..paren].Trim();
        return s.Replace(" ", "", StringComparison.Ordinal);
    }

    private static void AddCandidateNames(List<string> output, string normalized, bool bold)
    {
        if (normalized.Length == 0) return;

        if (KnownFonts.TryGetValue(normalized, out string[]? mapped))
        {
            // 粗体优先选粗体文件，否则选常规文件
            IEnumerable<string> ordered = bold
                ? mapped.OrderByDescending(f => f.Contains("bd", StringComparison.OrdinalIgnoreCase) || f.Contains("b.", StringComparison.OrdinalIgnoreCase))
                : mapped.OrderBy(f => f.Contains("bd", StringComparison.OrdinalIgnoreCase) || f.Contains("b.", StringComparison.OrdinalIgnoreCase));
            foreach (string f in ordered)
                if (!output.Contains(f, StringComparer.OrdinalIgnoreCase))
                    output.Add(f);
            return;
        }

        foreach (string ext in new[] { ".ttf", ".ttc", ".otf" })
        {
            string f = normalized + ext;
            if (!output.Contains(f, StringComparer.OrdinalIgnoreCase))
                output.Add(f);
        }
    }

    private FontSource? TryFind(string fileName, string requestedFamily, bool bold, bool italic)
    {
        foreach (string dir in _directories)
        {
            string path = Path.Combine(dir, fileName);
            if (!File.Exists(path)) continue;

            byte[] data = File.ReadAllBytes(path);
            int faceIndex = SelectFace(data, requestedFamily, fileName);
            string family = requestedFamily.Length > 0 ? requestedFamily : Path.GetFileNameWithoutExtension(fileName);
            return new FontSource(family, data, faceIndex, bold, italic);
        }
        return null;
    }

    private static int SelectFace(byte[] data, string requestedFamily, string fileName)
    {
        // TTC 中按 PostScript 名匹配请求字体；匹配不到使用 face 0
        if (data.Length < 4 || data[0] != 't' || data[1] != 't' || data[2] != 'c' || data[3] != 'f')
            return 0;

        int count = Math.Min(32, (int)ReadUInt32BE(data, 8));
        for (int i = 0; i < count; i++)
        {
            try
            {
                var font = TrueTypeFont.Parse(data, i);
                string ps = Normalize(font.PostScriptName);
                if (requestedFamily.Length > 0 &&
                    (ps.Contains(requestedFamily, StringComparison.OrdinalIgnoreCase) ||
                     requestedFamily.Contains(ps, StringComparison.OrdinalIgnoreCase)))
                    return i;
            }
            catch (ConversionException)
            {
                // 跳过无法解析的 face
            }
        }
        return 0;
    }

    private static uint ReadUInt32BE(byte[] data, int offset)
        => ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16)
         | ((uint)data[offset + 2] << 8) | data[offset + 3];
}

namespace Transtopdf.Core;

/// <summary>
/// 按 OOXML 字体家族名解析本机字体文件与 TTC face 索引，并复用 HarfBuzz 整形 face。
/// 每次转换创建一个实例，不跨调用共享状态。
/// 字体家族名先经 <see cref="Normalize"/> 规范化（去引号、去装饰后缀、去空格），
/// 再查内置映射（含常规/粗体/斜体/粗斜体四个变体文件）或按同名字体文件匹配。
/// </summary>
internal sealed class FontResolver : IDisposable
{
    /// <summary>同一家族四个字重的字体文件名；缺失的变体会回落到常规文件。</summary>
    private sealed record FontVariants(string Regular, string? Bold = null, string? Italic = null, string? BoldItalic = null);

    // 键必须是 Normalize 后的形式（全小写、无空格，中文名保持原样），比较忽略大小写。
    private static readonly Dictionary<string, FontVariants> KnownFonts = new(StringComparer.OrdinalIgnoreCase)
    {
        ["simhei"] = new("simhei.ttf"),
        ["黑体"] = new("simhei.ttf"),
        ["simsun"] = new("simsun.ttc"),
        ["宋体"] = new("simsun.ttc"),
        ["nsimsun"] = new("simsun.ttc"),
        ["microsoftyahei"] = new("msyh.ttc", "msyhbd.ttc"),
        ["微软雅黑"] = new("msyh.ttc", "msyhbd.ttc"),
        ["microsoftyaheiui"] = new("msyh.ttc", "msyhbd.ttc"),
        ["kaiti"] = new("simkai.ttf"),
        ["楷体"] = new("simkai.ttf"),
        ["fangsong"] = new("simfang.ttf"),
        ["仿宋"] = new("simfang.ttf"),
        ["dengxian"] = new("Deng.ttf", "Dengb.ttf"),
        ["等线"] = new("Deng.ttf", "Dengb.ttf"),
        ["arial"] = new("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
        ["timesnewroman"] = new("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
        ["calibri"] = new("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
        ["calibrilight"] = new("calibril.ttf", "calibril.ttf", "calibrili.ttf", "calibrili.ttf"),
        ["cambria"] = new("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf"),
        ["cambriamath"] = new("cambria.ttc"),
        ["segoeui"] = new("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
        ["couriernew"] = new("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"),
        ["consolas"] = new("consola.ttf", "consolab.ttf", "consolai.ttf", "consolaz.ttf"),
        ["georgia"] = new("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
        ["verdana"] = new("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
        ["tahoma"] = new("tahoma.ttf", "tahomabd.ttf"),
        ["trebuchetms"] = new("trebuc.ttf", "trebucbd.ttf", "trebucit.ttf", "trebucbi.ttf"),
        ["lucidaconsole"] = new("lucon.ttf"),
        ["candara"] = new("Candara.ttf", "Candarab.ttf", "Candarai.ttf", "Candaraz.ttf"),
        ["corbel"] = new("corbel.ttf", "corbelb.ttf", "corbeli.ttf", "corbelz.ttf"),
        ["constantia"] = new("constan.ttf", "constanb.ttf", "constani.ttf", "constanz.ttf"),
        ["palatinolinotype"] = new("pala.ttf", "palab.ttf", "palai.ttf", "palabi.ttf"),
        ["comicsansms"] = new("comic.ttf", "comicbd.ttf", "comici.ttf", "comicz.ttf"),
    };

    private static readonly string[] LastResortFiles =
        { "simhei.ttf", "msyh.ttc", "simsun.ttc", "arial.ttf" };

    private static readonly string[] LastResortFamilies =
        { "SimHei", "Microsoft YaHei", "SimSun" };

    private static readonly string[] FontExtensions = { ".ttf", ".ttc", ".otf" };

    private readonly ConversionOptions _options;
    private readonly List<string> _directories;
    private readonly Dictionary<string, FontSource> _cache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<FontSource, HarfBuzzNative.HarfBuzzFace> _faces = new();
    private readonly Dictionary<FontSource, int> _upem = new();
    private readonly Dictionary<FontSource, (double Ascent, double Descent)> _verticalMetrics = new();
    private readonly Dictionary<string, bool> _cjkSupport = new(StringComparer.Ordinal);
    private readonly Dictionary<string, FontSource> _cjkFallback = new(StringComparer.Ordinal);
    private List<string>? _directoryFontFiles;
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
        AddFamilyCandidates(candidates, normalized, bold, italic);
        string defaultFamily = Normalize(_options.DefaultFontFamily);
        if (defaultFamily.Length > 0)
            AddFamilyCandidates(candidates, defaultFamily, bold, italic);
        if (_options.FontFallbacks is not null)
        {
            foreach (string fallback in _options.FontFallbacks)
                AddFamilyCandidates(candidates, Normalize(fallback), bold, italic);
        }
        foreach (string last in LastResortFiles)
        {
            if (!candidates.Contains(last, StringComparer.OrdinalIgnoreCase))
                candidates.Add(last);
        }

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

    /// <summary>
    /// 按脚本解析字体：东亚字符若目标字体缺少中文字形（如 Arial/Calibri 用于中文），
    /// 按「默认字体 → FontFallbacks → 系统 CJK 兜底（SimHei / 微软雅黑 / 宋体）」回退，
    /// 避免中文落到 .notdef（GID 0）。西文及其他字符直接使用目标字体。
    /// </summary>
    public FontSource ResolveForScript(string? familyName, bool bold, bool italic, bool eastAsian)
    {
        FontSource font = Resolve(familyName, bold, italic);
        if (!eastAsian || SupportsCjk(font))
            return font;
        return ResolveCjkFallback(bold, italic);
    }

    /// <summary>目标字体是否包含常用中文字形（以「中」的整形结果是否为 .notdef 判定，结果按字体缓存）。</summary>
    public bool SupportsCjk(FontSource font)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_cjkSupport.TryGetValue(font.Key, out bool cached))
            return cached;
        var glyphs = Shape("中", font);
        bool ok = glyphs.Count > 0 && glyphs[0].GlyphId != 0;
        _cjkSupport[font.Key] = ok;
        return ok;
    }

    /// <summary>返回 CJK 回退链中第一个支持中文的字体（同一字重/斜体组合下结果缓存）。</summary>
    public FontSource ResolveCjkFallback(bool bold, bool italic)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        string key = (bold ? "B" : "") + (italic ? "I" : "");
        if (_cjkFallback.TryGetValue(key, out FontSource? cached))
            return cached;

        var names = new List<string>();
        if (!string.IsNullOrWhiteSpace(_options.DefaultFontFamily))
            names.Add(_options.DefaultFontFamily);
        if (_options.FontFallbacks is not null)
        {
            foreach (string fallback in _options.FontFallbacks)
                if (!string.IsNullOrWhiteSpace(fallback)) names.Add(fallback);
        }
        names.AddRange(LastResortFamilies);

        foreach (string name in names)
        {
            FontSource candidate = Resolve(name, bold, italic);
            if (SupportsCjk(candidate))
            {
                _cjkFallback[key] = candidate;
                return candidate;
            }
        }

        throw new ConversionException(
            "未找到支持中文的字体，请通过 ConversionOptions.FontDirectories 指定字体目录。");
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
            // 仅需 head.unitsPerEm，无需解析 cmap（大字体可省去数万条映射的构建开销）
            upem = TrueTypeFont.Parse(font.Data, font.FaceIndex, requireCmap: false).UnitsPerEm;
            _upem[font] = upem;
        }
        if (upem <= 0) upem = 1000;

        double units = 0;
        foreach (var glyph in glyphs)
            units += glyph.XAdvance;
        return units * fontSize / upem;
    }

    /// <summary>
    /// 字体纵向度量（相对字号的比例，升部/降部均为正值）。取自 hhea 的 ascender/descender：
    /// 布局引擎按 <c>行高 = (行高 - (升部+降部)×字号) / 2 + 升部×字号</c> 计算基线，
    /// 与 WPS/Word 在行距放大或网格吸附后「上下均分额外行距」的基线位置一致。
    /// </summary>
    public (double Ascent, double Descent) GetVerticalMetrics(FontSource font)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_verticalMetrics.TryGetValue(font, out var metrics))
            return metrics;
        metrics = (0.86, 0.14);
        try
        {
            var parsed = TrueTypeFont.Parse(font.Data, font.FaceIndex, requireCmap: false);
            if (parsed.UnitsPerEm > 0)
            {
                double ascent = Math.Abs((double)parsed.Ascent) / parsed.UnitsPerEm;
                double descent = Math.Abs((double)parsed.Descent) / parsed.UnitsPerEm;
                if (ascent > 0.1 && ascent < 2.0 && descent >= 0 && descent < 2.0 && ascent + descent > 0.5)
                    metrics = (ascent, descent);
            }
        }
        catch (Exception)
        {
            // 字体缺少 hhea 或格式异常时回落到常见中文/西文字体的经验比例，不中断排版
        }
        _verticalMetrics[font] = metrics;
        return metrics;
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

    /// <summary>把家族名展开为按优先级排列的候选字体文件名（含粗/斜体变体与目录内同名文件）。</summary>
    private void AddFamilyCandidates(List<string> output, string normalized, bool bold, bool italic)
    {
        if (normalized.Length == 0) return;

        if (KnownFonts.TryGetValue(normalized, out FontVariants? variants))
        {
            string? selected = (bold, italic) switch
            {
                (true, true) => variants.BoldItalic ?? variants.Bold ?? variants.Italic ?? variants.Regular,
                (true, false) => variants.Bold ?? variants.Regular,
                (false, true) => variants.Italic ?? variants.Regular,
                _ => variants.Regular,
            };
            AddUnique(output, selected);
            foreach (string? file in new[] { variants.Regular, variants.Bold, variants.Italic, variants.BoldItalic })
                if (!string.IsNullOrEmpty(file)) AddUnique(output, file);
            return;
        }

        foreach (string ext in FontExtensions)
            AddUnique(output, normalized + ext);

        // 未知家族：目录里若有文件名（去空格/忽略大小写）与家族名一致的字体文件则使用它，
        // 便于 FontDirectories 中的自定义字体只按文件名即可命中。
        foreach (string file in GetDirectoryFontFiles())
        {
            if (string.Equals(Normalize(Path.GetFileNameWithoutExtension(file)), normalized, StringComparison.OrdinalIgnoreCase))
                AddUnique(output, file);
        }
    }

    private static void AddUnique(List<string> output, string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName)) return;
        if (!output.Contains(fileName, StringComparer.OrdinalIgnoreCase))
            output.Add(fileName);
    }

    private List<string> GetDirectoryFontFiles()
    {
        if (_directoryFontFiles is not null) return _directoryFontFiles;
        var files = new List<string>();
        foreach (string dir in _directories)
        {
            try
            {
                foreach (string path in Directory.EnumerateFiles(dir))
                {
                    string ext = Path.GetExtension(path);
                    if (ext.Equals(".ttf", StringComparison.OrdinalIgnoreCase) ||
                        ext.Equals(".ttc", StringComparison.OrdinalIgnoreCase) ||
                        ext.Equals(".otf", StringComparison.OrdinalIgnoreCase))
                        files.Add(Path.GetFileName(path));
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // 无法访问的字体目录直接跳过，不影响其余目录的字体查找
            }
        }
        _directoryFontFiles = files;
        return files;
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
            // 请求斜体但选中的文件本身不是斜体（如 SimHei / SimSun 没有斜体变体）时标记合成斜体，
            // 由 PDF 写入器做文本矩阵斜切；字体自身带斜体（ariali.ttf 等）或未请求斜体则不需要。
            bool syntheticItalic = italic && !HasItalicGlyphs(data, faceIndex);
            return new FontSource(family, data, faceIndex, bold, italic, syntheticItalic);
        }
        return null;
    }

    /// <summary>
    /// 字体文件是否自带斜体字形：优先看 head/OS/2 样式位，兼看 PostScript 名的 Italic/Oblique 后缀
    /// （少数开源斜体只体现在命名而漏写样式位）。
    /// </summary>
    private static bool HasItalicGlyphs(byte[] data, int faceIndex)
    {
        TrueTypeFont parsed = TrueTypeFont.Parse(data, faceIndex, requireCmap: false);
        if (parsed.IsItalic) return true;
        return parsed.PostScriptName.Contains("Italic", StringComparison.OrdinalIgnoreCase) ||
               parsed.PostScriptName.Contains("Oblique", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// TTC 中选 face：先按 PostScript 名称精确匹配（避免 NSimSun 被 SimSun 或反之误配），
    /// 再做包含匹配，全部不中时用 face 0（如「宋体」「微软雅黑」中文家族名落到对应首 face）。
    /// </summary>
    private static int SelectFace(byte[] data, string requestedFamily, string fileName)
    {
        if (data.Length < 4 || data[0] != 't' || data[1] != 't' || data[2] != 'c' || data[3] != 'f')
            return 0;
        if (requestedFamily.Length == 0) return 0;

        int count = Math.Min(32, (int)ReadUInt32BE(data, 8));
        var names = new string[count];
        for (int i = 0; i < count; i++)
        {
            try
            {
                names[i] = Normalize(TrueTypeFont.Parse(data, i, requireCmap: false).PostScriptName);
            }
            catch (ConversionException)
            {
                names[i] = "";
            }
        }

        for (int i = 0; i < count; i++)
            if (names[i].Length > 0 && names[i].Equals(requestedFamily, StringComparison.OrdinalIgnoreCase))
                return i;

        for (int i = 0; i < count; i++)
        {
            string ps = names[i];
            if (ps.Length == 0) continue;
            if (ps.Contains(requestedFamily, StringComparison.OrdinalIgnoreCase) ||
                requestedFamily.Contains(ps, StringComparison.OrdinalIgnoreCase))
                return i;
        }
        return 0;
    }

    private static uint ReadUInt32BE(byte[] data, int offset)
        => ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16)
         | ((uint)data[offset + 2] << 8) | data[offset + 3];
}

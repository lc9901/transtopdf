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

    /// <summary>
    /// 常见中文别名字体 → 本机可用家族名。Windows 未随系统附带华文系列/方正小标宋/GB2312 变体时，
    /// 按字体形态就近回退（华文仿宋→仿宋、华文楷体→楷体、方正小标宋简体→宋体），
    /// 避免所有未知中文字体一律落到默认黑体。优先级低于原名命中，高于默认字体与兜底链。
    /// </summary>
    private static readonly Dictionary<string, string> FamilyAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["华文仿宋"] = "仿宋",
        ["stfangsong"] = "fangsong",
        ["仿宋_gb2312"] = "仿宋",
        ["fangsong_gb2312"] = "fangsong",
        ["华文楷体"] = "楷体",
        ["stkaiti"] = "kaiti",
        ["楷体_gb2312"] = "楷体",
        ["kaiti_gb2312"] = "kaiti",
        ["华文中宋"] = "宋体",
        ["stzhongsong"] = "simsun",
        ["华文黑体"] = "黑体",
        ["stheiti"] = "simhei",
        ["华文细黑"] = "黑体",
        ["stxihei"] = "simhei",
        ["方正小标宋简体"] = "宋体",
        ["fzxiaobiaosong"] = "simsun",
        ["新宋体"] = "宋体",
        ["等线light"] = "等线",
    };

    /// <summary>
    /// 已知字体家族的自然行高比例 =（hhea ascender − descender + lineGap）/ unitsPerEm，用于文档网格的
    /// 单倍行高吸附。请求字体缺失、按别名字体替代时（如 华文仿宋 → 仿宋）仍按请求家族的度量计算，
    /// 否则会与 WPS/Word 的行高不一致：华文仿宋 STFangsong 为 (986+315)/1000 = 1.301，12pt 自然行高
    /// 15.612pt 刚超过 15.6pt 网格间距，1.5 倍行距吸附为 2 格 31.2pt（WPS 实测）；替代字体仿宋
    /// simfang.ttf 的比例 1.141 只有 13.7pt，会误落 1 格。
    /// </summary>
    private static readonly Dictionary<string, double> KnownFamilyLineRatios = new(StringComparer.OrdinalIgnoreCase)
    {
        ["华文仿宋"] = 1.301,
        ["stfangsong"] = 1.301,
    };

    private static readonly string[] LastResortFiles =
        { "simhei.ttf", "msyh.ttc", "simsun.ttc", "arial.ttf" };

    private static readonly string[] LastResortFamilies =
        { "SimHei", "Microsoft YaHei", "SimSun" };

    private static readonly string[] FontExtensions = { ".ttf", ".ttc", ".otf" };

    /// <summary>符号解析结果：Font 为实际排版的字体，Text 为实际排版的文本（原始 PUA 字符或映射后的 Unicode 字符）。</summary>
    public readonly record struct SymbolResolution(FontSource Font, string Text);

    /// <summary>w:sym@w:font 规范化后的键 → 系统符号字体文件名（Windows 自带 wingding.ttf/symbol.ttf 等）。</summary>
    private static readonly Dictionary<string, string> SymbolFontFiles = new(StringComparer.OrdinalIgnoreCase)
    {
        ["wingdings"] = "wingding.ttf",
        ["wingdings2"] = "wingding2.ttf",
        ["wingdings3"] = "wingding3.ttf",
        ["webdings"] = "webdings.ttf",
        ["symbol"] = "symbol.ttf",
    };

    /// <summary>
    /// 符号字体在本机缺失时的 Unicode 等价映射（字体内码低 8 位 → Unicode 码位）。
    /// 数据来自 Unicode 官方 Wingdings/Wingdings 2 映射；覆盖文档中最常见的复选框、勾叉与方框。
    /// </summary>
    private static readonly Dictionary<string, Dictionary<int, int>> SymbolUnicodeMappings =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["wingdings2"] = new()
            {
                [0x4F] = 0x1F5F4, // 手写体叉
                [0x50] = 0x2713,  // ✓
                [0x51] = 0x1F5F5, // 带手写叉的方框
                [0x52] = 0x2611,  // ☑ 带勾方框
                [0x53] = 0x2612,  // ☒ 带叉方框
                [0x54] = 0x2612,  // 粗体带叉方框
                [0x55] = 0x2BBE,  // ⮾
                [0x56] = 0x2BBF,  // ⮿
                [0x57] = 0x29B8,  // ⦸
                [0x58] = 0x29B8,
                [0xA0] = 0x25A0,  // ■
                [0xA1] = 0x25FC,  // ◼
                [0xA2] = 0x2B1B,  // ⬛
                [0xA3] = 0x2B1C,  // ⬜ 大方框（WPS 常见的未勾选复选框）
                [0xA4] = 0x1F791,
                [0xA5] = 0x1F792,
                [0xA6] = 0x1F793,
                [0xA7] = 0x1F794,
                [0xA8] = 0x25A3,  // ▣
            },
            ["wingdings"] = new()
            {
                [0x6F] = 0x25A1,  // □
                [0xA8] = 0x25FB,  // ◻
                [0xFB] = 0x1F5F6,
                [0xFC] = 0x2714,  // ✔
                [0xFD] = 0x1F5F7,
                [0xFE] = 0x1F5F9, // 🗹 带粗勾的方框
            },
        };

    /// <summary>
    /// 符号字体缺失时承载 Unicode 等价字符的候选字体（按优先级）：
    /// Windows 的 Segoe UI Symbol / MS Gothic、跨平台的 DejaVu Sans、Arial Unicode MS。
    /// </summary>
    private static readonly string[] SymbolFallbackFiles =
        { "seguisym.ttf", "msgothic.ttc", "seguiemj.ttf", "DejaVuSans.ttf", "arialuni.ttf" };

    /// <summary>文档 fontTable.xml 的 w:altName 别名（每次转换注入，无跨调用共享状态）。</summary>
    private readonly Dictionary<string, string> _aliases = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, FontSource?> _fontFileCache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, SymbolResolution?> _symbolCache = new(StringComparer.Ordinal);
    private readonly Dictionary<string, bool> _glyphSupport = new(StringComparer.Ordinal);

    private readonly ConversionOptions _options;
    private readonly List<string> _directories;
    private readonly Dictionary<string, FontSource> _cache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<FontSource, HarfBuzzNative.HarfBuzzFace> _faces = new();
    private readonly Dictionary<FontSource, int> _upem = new();
    private readonly Dictionary<FontSource, (double Ascent, double Descent)> _verticalMetrics = new();
    private readonly Dictionary<FontSource, double> _lineHeightRatios = new();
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

    /// <summary>注册本次转换的文档字体别名（word/fontTable.xml 的 w:altName），优先于内置别名表。</summary>
    public void RegisterAliases(IReadOnlyDictionary<string, string>? aliases)
    {
        if (aliases is null) return;
        foreach (var (name, alt) in aliases)
        {
            string key = Normalize(name);
            string value = Normalize(alt);
            if (key.Length > 0 && value.Length > 0 &&
                !string.Equals(key, value, StringComparison.OrdinalIgnoreCase))
                _aliases[key] = value;
        }
    }

    /// <summary>解析字体；找不到时按字体别名 → FontFallbacks 与系统兜底字体回退，全部失败才抛异常。</summary>
    public FontSource Resolve(string? familyName, bool bold = false, bool italic = false)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        string normalized = Normalize(familyName);
        string key = normalized + "|" + (bold ? "B" : "") + (italic ? "I" : "");
        if (_cache.TryGetValue(key, out FontSource? existing))
            return existing;

        var candidates = new List<string>();
        AddFamilyCandidates(candidates, normalized, bold, italic);
        // 本机若实际安装了原名字体则上面的候选已命中；否则按别名（fontTable altName / 内置映射）就近回退
        string? alias = _aliases.TryGetValue(normalized, out string? registered) ? registered
            : FamilyAliases.TryGetValue(normalized, out string? builtin) ? builtin : null;
        if (alias is not null && !string.Equals(alias, normalized, StringComparison.OrdinalIgnoreCase))
            AddFamilyCandidates(candidates, alias, bold, italic);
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

    /// <summary>
    /// 解析 Word 符号（w:sym 的字体与码位）：
    /// ① 对应符号字体（Wingdings / Wingdings 2 / Symbol 等）在本机存在且含该字形时，直接以 PUA 码位排版；
    /// ② 字体缺失（WPS 文档常见的 Wingdings 2 复选框在未装 Office 的机器上即如此）时，
    ///    按内置映射表转为 Unicode 等价字符（如 F0A3→⬜、F052→☑），再选第一个带该字形的系统符号字体；
    /// ③ 都不行返回 null，由调用方告警并跳过，不静默丢字、也不渲染 .notdef 方块。
    /// </summary>
    public SymbolResolution? ResolveSymbol(string? fontName, int codePoint)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        string normalized = Normalize(fontName);
        string key = normalized + "|" + codePoint.ToString("X", System.Globalization.CultureInfo.InvariantCulture);
        if (_symbolCache.TryGetValue(key, out SymbolResolution? cached))
            return cached;

        SymbolResolution? result = ResolveSymbolCore(normalized, codePoint);
        _symbolCache[key] = result;
        return result;
    }

    private SymbolResolution? ResolveSymbolCore(string normalizedFont, int codePoint)
    {
        if (codePoint < 0 || codePoint > 0x10FFFF) return null;

        // ① 本机有对应符号字体：直接用原 PUA 码位（字形与 Word/WPS 完全一致）
        if (normalizedFont.Length > 0 && SymbolFontFiles.TryGetValue(normalizedFont, out string? symbolFile))
        {
            FontSource? symbolFont = TryLoadFontFile(symbolFile, normalizedFont);
            if (symbolFont is not null && SupportsCodePoint(symbolFont, codePoint))
                return new SymbolResolution(symbolFont, char.ConvertFromUtf32(codePoint));
        }

        // ② 符号字体缺失：仅 PUA 码位（0xF000-0xF0FF，Word 写 w:sym 时固定加 F0 前缀）
        //    可经映射表转 Unicode 等价字符；非 PUA 码位没有可信等价关系，直接放弃，避免把普通字母当符号输出
        if (codePoint < 0xF000 || codePoint > 0xF0FF) return null;
        if (!SymbolUnicodeMappings.TryGetValue(normalizedFont, out var table) ||
            !table.TryGetValue(codePoint & 0xFF, out int unicode))
            return null;
        if (unicode < 0 || unicode > 0x10FFFF) return null;

        foreach (string file in SymbolFallbackFiles)
        {
            FontSource? candidate = TryLoadFontFile(file, "Symbol");
            if (candidate is not null && SupportsCodePoint(candidate, unicode))
                return new SymbolResolution(candidate, char.ConvertFromUtf32(unicode));
        }
        return null;
    }

    /// <summary>字体是否含指定码位的字形（整形后首字形 GID 非 0）；结果按字体与码位缓存。</summary>
    public bool SupportsCodePoint(FontSource font, int codePoint)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        string key = font.Key + "|" + codePoint.ToString("X", System.Globalization.CultureInfo.InvariantCulture);
        if (_glyphSupport.TryGetValue(key, out bool cached))
            return cached;
        bool ok = false;
        try
        {
            var glyphs = Shape(char.ConvertFromUtf32(codePoint), font);
            ok = glyphs.Count > 0 && glyphs[0].GlyphId != 0;
        }
        catch (ConversionException)
        {
            ok = false;
        }
        _glyphSupport[key] = ok;
        return ok;
    }

    /// <summary>按文件名在本机字体目录加载字体（粗体/斜体均为常规，不做样式合成）；找不到返回 null。</summary>
    private FontSource? TryLoadFontFile(string fileName, string familyName)
    {
        if (_fontFileCache.TryGetValue(fileName, out FontSource? cached))
            return cached;

        FontSource? found = null;
        foreach (string dir in _directories)
        {
            string path = Path.Combine(dir, fileName);
            if (!File.Exists(path))
            {
                // Linux 区分大小写：在目录列表里按不区分大小写匹配
                string? match = GetDirectoryFontFiles()
                    .FirstOrDefault(f => string.Equals(f, fileName, StringComparison.OrdinalIgnoreCase));
                if (match is null) continue;
                path = Path.Combine(dir, match);
                if (!File.Exists(path)) continue;
            }
            try
            {
                found = new FontSource(familyName, File.ReadAllBytes(path), 0);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                found = null;
            }
            break;
        }
        _fontFileCache[fileName] = found;
        return found;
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

    /// <summary>
    /// 字体的自然单倍行高比例（相对字号）：取自 hhea 的 ascender − descender + lineGap，
    /// 即 WPS/Word 文档网格「单倍行高」的字体自然高度（宋体/黑体/仿宋为 1.141，微软雅黑 1.320）。
    /// 文档网格下行高 = ceil(字号 × 比例 / linePitch) × linePitch；请求字体缺失但命中
    /// <see cref="KnownFamilyLineRatios"/> 时以请求家族度量为准。解析失败回落 1.2。
    /// </summary>
    public double GetLineHeightRatio(FontSource font)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_lineHeightRatios.TryGetValue(font, out double cached))
            return cached;
        double ratio = 1.2;
        if (KnownFamilyLineRatios.TryGetValue(Normalize(font.FamilyName), out double known))
        {
            ratio = known;
        }
        else
        {
            try
            {
                var parsed = TrueTypeFont.Parse(font.Data, font.FaceIndex, requireCmap: false);
                if (parsed.UnitsPerEm > 0)
                {
                    double natural = Math.Abs((double)parsed.Ascent) + Math.Abs((double)parsed.Descent) +
                                     Math.Abs((double)parsed.LineGap);
                    double candidate = natural / parsed.UnitsPerEm;
                    if (candidate > 0.5 && candidate < 2.5) ratio = candidate;
                }
            }
            catch (Exception)
            {
                // hhea 缺失或损坏时回落 1.2em 经验值，不中断排版
            }
        }
        _lineHeightRatios[font] = ratio;
        return ratio;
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
        // 家族名会拼成字体文件名参与查找，剔除路径分隔符以防不可信 docx 的字体名穿越字体目录。
        return s.Replace(" ", "", StringComparison.Ordinal)
                .Replace("/", "", StringComparison.Ordinal)
                .Replace("\\", "", StringComparison.Ordinal)
                .Replace(":", "", StringComparison.Ordinal);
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
            // 请求粗体但选中的文件本身不是粗体（SimHei / SimSun 等没有粗体变体文件）时标记合成粗体，
            // 由 PDF 写入器以文本渲染模式 2（填充+描边）加粗；字体自带粗体（msyhbd / arialbd 等）不叠加。
            bool syntheticBold = bold && !HasBoldGlyphs(data, faceIndex);
            return new FontSource(family, data, faceIndex, bold, italic, syntheticItalic, syntheticBold);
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
    /// 字体文件是否自带粗体字形：看 head.macStyle / OS/2.fsSelection 的粗体位，兼看 PostScript 名含 Bold/Heavy/Black。
    /// 样式位是权威依据（msyhbd.ttc / arialbd.ttf / Dengb.ttf 均带 bit），名称仅作补充。
    /// </summary>
    private static bool HasBoldGlyphs(byte[] data, int faceIndex)
    {
        TrueTypeFont parsed = TrueTypeFont.Parse(data, faceIndex, requireCmap: false);
        if (parsed.IsBold) return true;
        string ps = parsed.PostScriptName;
        return ps.Contains("Bold", StringComparison.OrdinalIgnoreCase) ||
               ps.Contains("Heavy", StringComparison.OrdinalIgnoreCase) ||
               ps.EndsWith("Black", StringComparison.OrdinalIgnoreCase);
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

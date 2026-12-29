using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Transtopdf.Core;

namespace Transtopdf.Pptx;

/// <summary>主题字体条目（majorFont / minorFont），含按脚本（Hans/Hant/Jpan 等）细分的字体。</summary>
internal sealed record FontSchemeEntry(
    string? Latin,
    string? EastAsian,
    string? ComplexScript,
    IReadOnlyDictionary<string, string> ScriptFonts);

internal sealed class ThemeModel
{
    public Dictionary<string, PdfColor> SchemeColors { get; } = new(StringComparer.Ordinal);
    public FontSchemeEntry Major { get; set; } = EmptyFontEntry;
    public FontSchemeEntry Minor { get; set; } = EmptyFontEntry;
    public List<XElement> BgFillStyles { get; } = new();
    public List<XElement> FillStyles { get; } = new();
    public List<XElement> LineStyles { get; } = new();

    public static FontSchemeEntry EmptyFontEntry { get; } =
        new(null, null, null, new Dictionary<string, string>(StringComparer.Ordinal));
}

internal sealed class PlaceholderIndex
{
    private readonly Dictionary<(string Type, int Idx), XElement> _byTypeAndIdx = new();
    private readonly Dictionary<int, XElement> _byIdx = new();

    public void Add(XElement sp)
    {
        var ph = sp.Element(PptxParser.P + "nvSpPr")?.Element(PptxParser.P + "nvPr")?.Element(PptxParser.P + "ph");
        if (ph is null) return;
        string type = PptxParser.Attr(ph, "type") ?? string.Empty;
        int idx = (int)PptxParser.AttrDouble(ph, "idx");
        _byTypeAndIdx.TryAdd((type, idx), sp);
        _byIdx.TryAdd(idx, sp);
    }

    public XElement? Find(string? type, int idx)
    {
        string t = type ?? string.Empty;
        if (t.Length > 0 && _byTypeAndIdx.TryGetValue((t, idx), out var exact)) return exact;
        return _byIdx.GetValueOrDefault(idx);
    }
}

internal sealed class MasterModel
{
    public XElement? ColorMapElement { get; set; }
    public XElement? Background { get; init; }
    public PlaceholderIndex Placeholders { get; } = new();
    public XElement? TextStyles { get; init; }
}

internal sealed class LayoutModel
{
    public XElement? ColorMapOverride { get; init; }
    public XElement? Background { get; init; }
    public PlaceholderIndex Placeholders { get; } = new();
    public string? Type { get; init; }
}

/// <summary>
/// 主题、母版、版式与单页样式解析上下文（2.2）。
/// 仅做 OOXML 取值与继承解析，不做几何测量；颜色/字体最终由 LayoutEngine 交给 FontResolver / PdfWriter。
/// </summary>
internal sealed class StyleContext
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    /// <summary>无 theme1.xml 时的兜底主题色（Office 默认主题）。</summary>
    private static readonly Dictionary<string, PdfColor> DefaultSchemeColors = new(StringComparer.Ordinal)
    {
        ["dk1"] = new(0x00, 0x00, 0x00),
        ["lt1"] = new(0xFF, 0xFF, 0xFF),
        ["dk2"] = new(0x44, 0x54, 0x6A),
        ["lt2"] = new(0xE7, 0xE6, 0xE6),
        ["accent1"] = new(0x44, 0x72, 0xC4),
        ["accent2"] = new(0xED, 0x7D, 0x31),
        ["accent3"] = new(0xA5, 0xA5, 0xA5),
        ["accent4"] = new(0xFF, 0xC0, 0x00),
        ["accent5"] = new(0x5B, 0x9B, 0xD5),
        ["accent6"] = new(0x70, 0xAD, 0x47),
        ["hlink"] = new(0x05, 0x63, 0xC1),
        ["folHlink"] = new(0x95, 0x4F, 0x72),
    };

    public ThemeModel Theme { get; }
    public MasterModel? Master { get; }
    public LayoutModel? Layout { get; }
    public Dictionary<string, string> ColorMap { get; } = new(StringComparer.Ordinal);

    private StyleContext(ThemeModel theme, MasterModel? master, LayoutModel? layout, XElement? slideColorMapOvr, WarningSink warnings)
    {
        Theme = theme;
        Master = master;
        Layout = layout;

        ColorMap["dk1"] = "dk1";
        ColorMap["lt1"] = "lt1";
        ColorMap["dk2"] = "dk2";
        ColorMap["lt2"] = "lt2";
        ColorMap["accent1"] = "accent1";
        ColorMap["accent2"] = "accent2";
        ColorMap["accent3"] = "accent3";
        ColorMap["accent4"] = "accent4";
        ColorMap["accent5"] = "accent5";
        ColorMap["accent6"] = "accent6";
        ColorMap["hlink"] = "hlink";
        ColorMap["folHlink"] = "folHlink";
        ColorMap["tx1"] = "dk1";
        ColorMap["bg1"] = "lt1";
        ColorMap["tx2"] = "dk2";
        ColorMap["bg2"] = "lt2";

        ApplyColorMap(master?.ColorMapElement);
        ApplyColorMap(layout?.ColorMapOverride?.Element(PptxParser.A + "overrideClrMapping"));
        ApplyColorMap(slideColorMapOvr?.Element(PptxParser.A + "overrideClrMapping"));
    }

    public static StyleContext Create(SlidePart slidePart, WarningSink warnings)
    {
        var layoutPart = slidePart.SlideLayoutPart;
        var masterPart = layoutPart?.SlideMasterPart;
        var themePart = masterPart?.ThemePart;

        var theme = ParseTheme(PptxParser.LoadPart(themePart)?.Root, warnings);
        var master = ParseMaster(PptxParser.LoadPart(masterPart)?.Root);
        var layout = ParseLayout(PptxParser.LoadPart(layoutPart)?.Root);
        var slideRoot = PptxParser.LoadPart(slidePart)?.Root;
        var slideClrMapOvr = slideRoot?.Element(PptxParser.P + "clrMapOvr");

        return new StyleContext(theme, master, layout, slideClrMapOvr, warnings);
    }

    private void ApplyColorMap(XElement? mapElement)
    {
        if (mapElement is null) return;
        foreach (var attr in mapElement.Attributes())
            ColorMap[attr.Name.LocalName] = attr.Value;
    }

    // ---------------- 主题 / 母版 / 版式解析 ----------------

    private static ThemeModel ParseTheme(XElement? root, WarningSink warnings)
    {
        var theme = new ThemeModel();
        var A = PptxParser.A;
        if (root is null || root.Name != A + "theme")
        {
            foreach (var pair in DefaultSchemeColors)
                theme.SchemeColors[pair.Key] = pair.Value;
            warnings.Add("未找到主题部件（a:theme），主题颜色按内置 Office 默认主题近似。");
            return theme;
        }

        var elements = root.Element(A + "themeElements");
        var clrScheme = elements?.Element(A + "clrScheme");
        if (clrScheme is not null)
        {
            foreach (var slot in clrScheme.Elements())
            {
                var color = ParseBaseColor(slot.Elements().FirstOrDefault());
                if (color is not null) theme.SchemeColors[slot.Name.LocalName] = color.Value;
            }
        }
        foreach (var pair in DefaultSchemeColors)
            theme.SchemeColors.TryAdd(pair.Key, pair.Value);

        var fontScheme = elements?.Element(A + "fontScheme");
        theme.Major = ParseFontEntry(fontScheme?.Element(A + "majorFont"));
        theme.Minor = ParseFontEntry(fontScheme?.Element(A + "minorFont"));

        var fmtScheme = elements?.Element(A + "fmtScheme");
        theme.BgFillStyles.AddRange(fmtScheme?.Element(A + "bgFillStyleLst")?.Elements() ?? Enumerable.Empty<XElement>());
        theme.FillStyles.AddRange(fmtScheme?.Element(A + "fillStyleLst")?.Elements() ?? Enumerable.Empty<XElement>());
        theme.LineStyles.AddRange(fmtScheme?.Element(A + "lnStyleLst")?.Elements() ?? Enumerable.Empty<XElement>());
        return theme;
    }

    private static FontSchemeEntry ParseFontEntry(XElement? entry)
    {
        var A = PptxParser.A;
        if (entry is null) return ThemeModel.EmptyFontEntry;
        var scripts = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var font in entry.Elements(A + "font"))
        {
            string? script = PptxParser.Attr(font, "script");
            string? typeface = PptxParser.Attr(font, "typeface");
            if (!string.IsNullOrWhiteSpace(script) && !string.IsNullOrWhiteSpace(typeface))
                scripts[script] = typeface.Trim();
        }
        return new FontSchemeEntry(
            CleanFont(PptxParser.Attr(entry.Element(A + "latin"), "typeface")),
            CleanFont(PptxParser.Attr(entry.Element(A + "ea"), "typeface")),
            CleanFont(PptxParser.Attr(entry.Element(A + "cs"), "typeface")),
            scripts);
    }

    private static string? CleanFont(string? typeface)
        => string.IsNullOrWhiteSpace(typeface) ? null : typeface.Trim();

    private static MasterModel? ParseMaster(XElement? root)
    {
        var P = PptxParser.P;
        if (root is null || root.Name != P + "sldMaster") return null;
        var master = new MasterModel
        {
            Background = root.Element(P + "cSld")?.Element(P + "bg"),
            TextStyles = root.Element(P + "txStyles"),
        };
        master.ColorMapElement = root.Element(P + "clrMap");
        IndexPlaceholders(master.Placeholders, root.Element(P + "cSld")?.Element(P + "spTree"));
        return master;
    }

    private static LayoutModel? ParseLayout(XElement? root)
    {
        var P = PptxParser.P;
        if (root is null || root.Name != P + "sldLayout") return null;
        var layout = new LayoutModel
        {
            ColorMapOverride = root.Element(P + "clrMapOvr"),
            Background = root.Element(P + "cSld")?.Element(P + "bg"),
            Type = PptxParser.Attr(root, "type"),
        };
        IndexPlaceholders(layout.Placeholders, root.Element(P + "cSld")?.Element(P + "spTree"));
        return layout;
    }

    private static void IndexPlaceholders(PlaceholderIndex index, XElement? spTree)
    {
        if (spTree is null) return;
        foreach (var sp in spTree.Elements(PptxParser.P + "sp"))
            index.Add(sp);
    }

    // ---------------- 颜色与字体解析 ----------------

    private static PdfColor? ParseBaseColor(XElement? element)
    {
        var A = PptxParser.A;
        if (element is null) return null;
        if (element.Name == A + "srgbClr")
            return PptxParser.ParseHexColor(PptxParser.Attr(element, "val"));
        if (element.Name == A + "sysClr")
            return PptxParser.ParseHexColor(PptxParser.Attr(element, "lastClr"));
        if (element.Name == A + "prstClr" && PptxParser.PresetColors.TryGetValue(PptxParser.Attr(element, "val") ?? "", out var preset))
            return preset;
        return null;
    }

    /// <summary>解析颜色元素，含 p:clrMap 映射与 tint/shade/lumMod/lumOff/satMod/satOff 变换。</summary>
    public PdfColor? ResolveColor(XElement? colorElement, WarningSink warnings)
    {
        var A = PptxParser.A;
        if (colorElement is null) return null;

        if (colorElement.Elements().Any(e => e.Name == A + "alpha" || e.Name == A + "alphaMod" ||
                e.Name == A + "alphaModFix"))
            warnings.Add("颜色透明度（a:alpha）暂不支持，按不透明绘制。");

        PdfColor? baseColor;
        if (colorElement.Name == A + "schemeClr")
        {
            string val = PptxParser.Attr(colorElement, "val") ?? "";
            string slot = ColorMap.GetValueOrDefault(val, val);
            if (Theme.SchemeColors.TryGetValue(slot, out var scheme))
                baseColor = scheme;
            else if (DefaultSchemeColors.TryGetValue(slot, out var fallback))
                baseColor = fallback;
            else
            {
                warnings.Add($"未知主题色 {val}，已按黑色绘制。");
                baseColor = PdfColor.Black;
            }
            if (colorElement.Elements().Any(e => e.Name == A + "scrgbClr" || e.Name == A + "hslClr"))
                warnings.Add("颜色空间 scrgbClr/hslClr 暂不支持，已忽略。");
        }
        else if (colorElement.Name == A + "scrgbClr" || colorElement.Name == A + "hslClr")
        {
            warnings.Add("颜色空间 scrgbClr/hslClr 暂不支持，已忽略。");
            return null;
        }
        else
        {
            baseColor = ParseBaseColor(colorElement);
        }

        if (baseColor is null) return null;
        return ApplyTransforms(baseColor.Value, colorElement);
    }

    private static PdfColor ApplyTransforms(PdfColor color, XElement colorElement)
    {
        double r = color.R, g = color.G, b = color.B;
        double lumMod = 1, lumOff = 0, satMod = 1, satOff = 0;
        bool hslNeeded = false;
        foreach (var child in colorElement.Elements())
        {
            double v = PptxParser.AttrDouble(child, "val") / 100000.0;
            switch (child.Name.LocalName)
            {
                case "tint":
                    r += (255 - r) * v; g += (255 - g) * v; b += (255 - b) * v;
                    break;
                case "shade":
                    r *= v; g *= v; b *= v;
                    break;
                case "lumMod":
                    lumMod *= v; hslNeeded = true; break;
                case "lumOff":
                    lumOff += v; hslNeeded = true; break;
                case "satMod":
                    satMod *= v; hslNeeded = true; break;
                case "satOff":
                    satOff += v; hslNeeded = true; break;
            }
        }
        if (hslNeeded)
        {
            RgbToHsl(r / 255.0, g / 255.0, b / 255.0, out double h, out double s, out double l);
            l = Math.Clamp(l * lumMod + lumOff, 0, 1);
            s = Math.Clamp(s * satMod + satOff, 0, 1);
            HslToRgb(h, s, l, out r, out g, out b);
            r *= 255; g *= 255; b *= 255;
        }
        return new PdfColor(
            (byte)Math.Clamp((int)Math.Round(r), 0, 255),
            (byte)Math.Clamp((int)Math.Round(g), 0, 255),
            (byte)Math.Clamp((int)Math.Round(b), 0, 255));
    }

    private static void RgbToHsl(double r, double g, double b, out double h, out double s, out double l)
    {
        double max = Math.Max(r, Math.Max(g, b));
        double min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2;
        double d = max - min;
        if (d < 1e-9) { h = 0; s = 0; return; }
        s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        if (max == r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
        else if (max == g) h = ((b - r) / d + 2) / 6;
        else h = ((r - g) / d + 4) / 6;
    }

    private static void HslToRgb(double h, double s, double l, out double r, out double g, out double b)
    {
        if (s < 1e-9) { r = g = b = l; return; }
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        double p = 2 * l - q;
        r = HueToRgb(p, q, h + 1.0 / 3);
        g = HueToRgb(p, q, h);
        b = HueToRgb(p, q, h - 1.0 / 3);
    }

    private static double HueToRgb(double p, double q, double t)
    {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1.0 / 6) return p + (q - p) * 6 * t;
        if (t < 1.0 / 2) return q;
        if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
        return p;
    }

    /// <summary>解析 +mj-lt / +mn-ea 等主题字体引用；非主题字体原样返回。</summary>
    public string? ResolveThemeFont(string? typeface, bool eastAsian, WarningSink warnings)
    {
        string? t = CleanFont(typeface);
        if (t is null || !t.StartsWith('+')) return t;
        FontSchemeEntry entry;
        string? result;
        switch (t)
        {
            case "+mj-lt": entry = Theme.Major; result = entry.Latin; break;
            case "+mn-lt": entry = Theme.Minor; result = entry.Latin; break;
            case "+mj-ea": entry = Theme.Major; result = entry.EastAsian; break;
            case "+mn-ea": entry = Theme.Minor; result = entry.EastAsian; break;
            case "+mj-cs": entry = Theme.Major; result = entry.ComplexScript; break;
            case "+mn-cs": entry = Theme.Minor; result = entry.ComplexScript; break;
            default:
                warnings.Add($"未知主题字体引用 {t}，已回落默认字体。");
                return null;
        }
        if (eastAsian && string.IsNullOrWhiteSpace(result))
            result = entry.ScriptFonts.GetValueOrDefault("Hans")
                ?? entry.ScriptFonts.GetValueOrDefault("Hant")
                ?? entry.ScriptFonts.GetValueOrDefault("Jpan");
        return CleanFont(result);
    }

    // ---------------- 占位符与背景继承 ----------------

    public XElement? FindPlaceholder(string? type, int idx)
        => Layout?.Placeholders.Find(type, idx) ?? Master?.Placeholders.Find(type, idx);

    public static (string Type, int Idx) ReadPlaceholder(XElement? sp)
    {
        var ph = sp?.Element(PptxParser.P + "nvSpPr")?.Element(PptxParser.P + "nvPr")?.Element(PptxParser.P + "ph");
        if (ph is null) return (string.Empty, -1);
        return (PptxParser.Attr(ph, "type") ?? string.Empty, (int)PptxParser.AttrDouble(ph, "idx"));
    }

    public BackgroundModel? ResolveBackground(XElement? slideBg,
        Func<string?, PdfImageSource?> resolveImage, WarningSink warnings)
    {
        foreach (var bg in new[] { slideBg, Layout?.Background, Master?.Background })
        {
            if (bg is null) continue;
            var result = ParseBackgroundElement(bg, resolveImage, warnings);
            if (result is not null) return result;
            if (bg.Element(PptxParser.P + "bgPr")?.Element(PptxParser.A + "noFill") is not null) return null;
        }
        return null;
    }

    private BackgroundModel? ParseBackgroundElement(XElement bg,
        Func<string?, PdfImageSource?> resolveImage, WarningSink warnings)
    {
        var P = PptxParser.P;
        var A = PptxParser.A;
        var bgPr = bg.Element(P + "bgPr");
        if (bgPr is not null)
        {
            var solid = bgPr.Element(A + "solidFill");
            if (solid is not null)
            {
                var color = ResolveColor(solid.Elements().FirstOrDefault(), warnings);
                return color is null ? null : new BackgroundModel { SolidColor = color };
            }
            if (bgPr.Element(A + "noFill") is not null) return null;
            var grad = bgPr.Element(A + "gradFill");
            if (grad is not null)
            {
                var color = ResolveColor(grad.Element(A + "gsLst")?.Elements(A + "gs").FirstOrDefault()?.Elements().FirstOrDefault(), warnings);
                if (color is not null) warnings.Add("渐变填充（gradFill）按首个色标纯色近似。");
                return color is null ? null : new BackgroundModel { SolidColor = color };
            }
            var blip = bgPr.Element(A + "blipFill");
            if (blip is not null)
            {
                var image = resolveImage(PptxParser.Attr(blip.Element(A + "blip"), PptxParser.R + "embed"));
                if (image is not null) return new BackgroundModel { Image = image };
                warnings.Add("幻灯片背景图片无法嵌入（格式不支持或缺少关系），已忽略背景。");
                return null;
            }
        }

        var bgRef = bg.Element(P + "bgRef");
        if (bgRef is not null)
        {
            double rawIdx = PptxParser.AttrDouble(bgRef, "idx");
            int idx = (int)(rawIdx >= 1000 ? rawIdx - 1000 : rawIdx);
            var refColorElement = bgRef.Elements().FirstOrDefault();
            var refColor = ResolveColor(refColorElement, warnings);
            if (idx >= 1 && idx <= Theme.BgFillStyles.Count)
            {
                var style = Theme.BgFillStyles[idx - 1];
                var styleSolid = style.Element(A + "solidFill");
                if (styleSolid is not null)
                    return new BackgroundModel { SolidColor = refColor ?? ResolveColor(styleSolid.Elements().FirstOrDefault(), warnings) };
                var styleGrad = style.Element(A + "gradFill");
                if (styleGrad is not null)
                {
                    var gradColor = ResolveColor(styleGrad.Element(A + "gsLst")?.Elements(A + "gs").FirstOrDefault()?.Elements().FirstOrDefault(), warnings);
                    warnings.Add("渐变填充（gradFill）按首个色标纯色近似。");
                    return gradColor is null ? null : new BackgroundModel { SolidColor = gradColor };
                }
                var styleBlip = style.Element(A + "blipFill");
                if (styleBlip is not null)
                {
                    var image = resolveImage(PptxParser.Attr(styleBlip.Element(A + "blip"), PptxParser.R + "embed"));
                    if (image is not null) return new BackgroundModel { Image = image };
                }
            }
            if (refColor is not null)
            {
                warnings.Add("背景样式引用（p:bgRef）未匹配主题填充样式，按引用色近似。");
                return new BackgroundModel { SolidColor = refColor };
            }
        }
        return null;
    }

    /// <summary>按占位符类别选取母版 p:txStyles 中的样式元素。</summary>
    public XElement? GetTextStyle(string placeholderType)
    {
        string styleName = placeholderType switch
        {
            "title" or "ctrTitle" => "titleStyle",
            "body" or "subTitle" or "obj" or "tbl" or "chart" or "dgm" or "clipArt" or "media" => "bodyStyle",
            _ => "otherStyle",
        };
        return Master?.TextStyles?.Element(PptxParser.P + styleName);
    }

    /// <summary>按 p:style 的 fillRef / lnRef / fontRef 解析主题样式索引对应的元素与着色。</summary>
    public (XElement? StyleElement, PdfColor? Color) ResolveStyleReference(XElement? reference,
        IReadOnlyList<XElement> styleList, WarningSink warnings)
    {
        if (reference is null) return (null, null);
        int idx = (int)PptxParser.AttrDouble(reference, "idx");
        XElement? element = idx >= 1 && idx <= styleList.Count ? styleList[idx - 1] : null;
        var color = ResolveColor(reference.Elements().FirstOrDefault(), warnings);
        return (element, color);
    }
}

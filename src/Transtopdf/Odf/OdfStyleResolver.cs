using System.Xml.Linq;
using Transtopdf.Core;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>
/// ODF 自动样式与命名样式解析：沿 style:parent-style-name 链合并（防环），
/// 统一换算长度为 PDF point，解析页面布局与字体家族名。
/// </summary>
internal sealed class OdfStyleResolver
{
    private readonly Dictionary<string, XElement> _styles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _fontFaces = new(StringComparer.Ordinal);
    private readonly XDocument _content;
    private readonly XDocument _stylesDoc;

    public OdfStyleResolver(XDocument content, XDocument stylesDoc)
    {
        _content = content;
        _stylesDoc = stylesDoc;

        foreach (var doc in new[] { stylesDoc, content })
        {
            foreach (var face in doc.Descendants(Style + "font-face"))
            {
                string? name = face.Attr(Style, "name");
                string? family = face.Attr(Svg, "font-family");
                if (!string.IsNullOrEmpty(name) && !string.IsNullOrEmpty(family))
                    _fontFaces[name] = family.Trim('"', '\'');
            }
            foreach (var style in doc.Descendants(Style + "style"))
            {
                string? name = style.Attr(Style, "name");
                if (!string.IsNullOrEmpty(name)) _styles[name] = style; // 自动样式（content.xml）覆盖命名样式
            }
        }
    }

    public OdfStyle Resolve(string? styleName, string family)
    {
        var chain = new List<XElement>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? current = styleName;
        while (!string.IsNullOrEmpty(current) && seen.Add(current))
        {
            if (!_styles.TryGetValue(current, out XElement? element)) break;
            if (element.Attr(Style, "family") is string f && f != family && f != "paragraph" &&
                f != "drawing-page" && family != "drawing-page" && family != "paragraph")
            {
                // 家族不匹配时允许 text/paragraph/drawing-page 通用继承（draw:fill-color 等图形属性共用）
                if (f != "text") break;
            }
            chain.Add(element);
            current = element.Attr(Style, "parent-style-name");
        }
        chain.Reverse();

        var result = new OdfStyle();
        foreach (var element in chain) Apply(element, result);
        return result;
    }

    private void Apply(XElement style, OdfStyle s)
    {
        ApplyText(style.Element(Style + "text-properties"), s);
        ApplyParagraph(style.Element(Style + "paragraph-properties"), s);
        ApplyGraphic(style.Element(Style + "graphic-properties"), s);
        ApplyGraphic(style.Element(Style + "drawing-page-properties"), s);
        ApplyGraphic(style.Element(Style + "table-cell-properties"), s);
        ApplyGraphic(style.Element(Style + "table-column-properties"), s);
        ApplyGraphic(style.Element(Style + "table-row-properties"), s);
    }

    private void ApplyText(XElement? p, OdfStyle s)
    {
        if (p is null) return;
        double? size = ParseLength(FirstAttr(p, Fo, "font-size", "font-size-asian"));
        if (size is > 0) s.FontSize = size;
        string? weight = FirstAttr(p, Fo, "font-weight", "font-weight-asian");
        if (!string.IsNullOrWhiteSpace(weight))
            s.Bold = weight.Equals("bold", StringComparison.OrdinalIgnoreCase) ||
                     (double.TryParse(weight, out double w) && w >= 600);
        string? italic = FirstAttr(p, Fo, "font-style", "font-style-asian");
        if (!string.IsNullOrWhiteSpace(italic))
            s.Italic = italic.Equals("italic", StringComparison.OrdinalIgnoreCase) ||
                       italic.Equals("oblique", StringComparison.OrdinalIgnoreCase);
        PdfColor? color = OdfUnits.ParseColor(p.Attr(Fo, "color"));
        if (color is not null) s.Color = color;
        string? fontName = FirstAttr(p, Style, "font-name", "font-name-asian");
        if (!string.IsNullOrEmpty(fontName) && _fontFaces.TryGetValue(fontName, out string? family))
            s.FontFamily = family;
        else if (p.Attr(Fo, "font-family") is string ff)
            s.FontFamily = ff.Trim('"', '\'');
    }

    private void ApplyParagraph(XElement? p, OdfStyle s)
    {
        if (p is null) return;
        s.TextAlign ??= p.Attr(Fo, "text-align");
        SetIfPresent(ParseLength(p.Attr(Fo, "margin-left")), v => s.MarginLeft = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "margin-right")), v => s.MarginRight = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "margin-top")), v => s.MarginTop = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "margin-bottom")), v => s.MarginBottom = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "text-indent")), v => s.TextIndent = v);
        string? lineHeight = p.Attr(Fo, "line-height");
        if (!string.IsNullOrWhiteSpace(lineHeight) && lineHeight.EndsWith('%'))
        {
            if (double.TryParse(lineHeight[..^1], System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double pct))
            {
                s.LineHeight = pct / 100.0;
                s.LineHeightIsMultiple = true;
            }
        }
        else
        {
            SetIfPresent(ParseLength(lineHeight), v => s.LineHeight = v);
            s.LineHeightIsMultiple = false;
        }
        PdfColor? bg = OdfUnits.ParseColor(p.Attr(Fo, "background-color"));
        if (bg is not null) s.Background = bg;
    }

    private void ApplyGraphic(XElement? p, OdfStyle s)
    {
        if (p is null) return;
        PdfColor? bg = OdfUnits.ParseColor(p.Attr(Fo, "background-color"));
        if (bg is null && p.Attr(Draw, "fill") == "solid")
            bg = OdfUnits.ParseColor(p.Attr(Draw, "fill-color"));
        if (bg is not null) s.Background = bg;
        string? border = FirstAttr(p, Fo, "border", "border-left", "border-top", "border-bottom", "border-right");
        if (!string.IsNullOrWhiteSpace(border))
        {
            foreach (var token in border.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (token.Contains("solid", StringComparison.OrdinalIgnoreCase) ||
                    token.Contains("double", StringComparison.OrdinalIgnoreCase))
                {
                    double w = OdfUnits.ToPoints(token);
                    if (w > 0) s.BorderWidth = w;
                }
                PdfColor? c = OdfUnits.ParseColor(token);
                if (c is not null) s.BorderColor = c;
            }
            s.BorderWidth ??= 0.5;
            s.BorderColor ??= new PdfColor(180, 186, 196);
        }
        // ODF 图形边框使用 svg:stroke-color / svg:stroke-width（单元格则用 fo:border）
        s.BorderColor ??= OdfUnits.ParseColor(p.Attr(Svg, "stroke-color"));
        double strokeWidth = OdfUnits.ToPoints(p.Attr(Svg, "stroke-width"));
        if (strokeWidth > 0) s.BorderWidth = strokeWidth;
        s.VerticalAlign ??= p.Attr(Style, "vertical-align");
        SetIfPresent(ParseLength(p.Attr(Fo, "padding-left")), v => s.PaddingLeft = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "padding-right")), v => s.PaddingRight = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "padding-top")), v => s.PaddingTop = v);
        SetIfPresent(ParseLength(p.Attr(Fo, "padding-bottom")), v => s.PaddingBottom = v);
        SetIfPresent(ParseLength(FirstAttr(p, Style, "column-width")), v => s.ColumnWidth = v);
        SetIfPresent(ParseLength(FirstAttr(p, Style, "row-height", "min-row-height")), v => s.RowHeight = v);
    }

    public OdfPageLayout GetPageLayout(string? masterPageName)
    {
        var master = FindMasterPage(masterPageName);
        string? layoutName = master?.Attr(Style, "page-layout-name");
        XElement? layout = layoutName is null ? null :
            _content.Descendants(Style + "page-layout").FirstOrDefault(e => e.Attr(Style, "name") == layoutName) ??
            _stylesDoc.Descendants(Style + "page-layout").FirstOrDefault(e => e.Attr(Style, "name") == layoutName);
        var props = layout?.Element(Style + "page-layout-properties");
        if (props is null) return OdfPageLayout.A4;

        double width = ParseLength(props.Attr(Fo, "page-width")) ?? OdfPageLayout.A4.Width;
        double height = ParseLength(props.Attr(Fo, "page-height")) ?? OdfPageLayout.A4.Height;
        if (width < 72 || height < 72 || width > 5000 || height > 5000) return OdfPageLayout.A4;
        string? orientation = props.Attr(Style, "print-orientation");
        if (orientation == "landscape" && width < height) (width, height) = (height, width);
        if (orientation == "portrait" && width > height) (width, height) = (height, width);

        return new OdfPageLayout(
            width, height,
            ParseLength(props.Attr(Fo, "margin-left")) ?? OdfPageLayout.A4.MarginLeft,
            ParseLength(props.Attr(Fo, "margin-right")) ?? OdfPageLayout.A4.MarginRight,
            ParseLength(props.Attr(Fo, "margin-top")) ?? OdfPageLayout.A4.MarginTop,
            ParseLength(props.Attr(Fo, "margin-bottom")) ?? OdfPageLayout.A4.MarginBottom);
    }

    public XElement? FindMasterPage(string? name)
    {
        var masters = _stylesDoc.Descendants(Style + "master-page").ToList();
        if (masters.Count == 0) return null;
        if (!string.IsNullOrEmpty(name))
        {
            var found = masters.FirstOrDefault(m => m.Attr(Style, "name") == name);
            if (found is not null) return found;
        }
        return masters[0];
    }

    private static double? ParseLength(string? raw)
    {
        double v = OdfUnits.ToPoints(raw);
        return string.IsNullOrWhiteSpace(raw) ? null : v;
    }

    private static string? FirstAttr(XElement element, XNamespace ns, params string[] names)
    {
        foreach (string name in names)
        {
            string? value = element.Attribute(ns + name)?.Value;
            if (!string.IsNullOrEmpty(value)) return value;
        }
        return null;
    }

    private static void SetIfPresent(double? value, Action<double> set)
    {
        if (value.HasValue) set(value.Value);
    }
}

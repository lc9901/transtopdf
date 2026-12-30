using System.Text;
using System.Xml.Linq;
using Transtopdf.Core;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>ODF 行内内容解析：text:span、text:a、text:s、text:tab、text:line-break 与样式继承。</summary>
internal static class OdfInlineParser
{
    public const int MaxDepth = 16;

    public static OdfStyle Merge(OdfStyle baseStyle, OdfStyle delta)
    {
        var s = baseStyle.Clone();
        if (delta.FontFamily is not null) s.FontFamily = delta.FontFamily;
        if (delta.FontSize.HasValue) s.FontSize = delta.FontSize;
        if (delta.Bold) s.Bold = true;
        if (delta.Italic) s.Italic = true;
        if (delta.Color is not null) s.Color = delta.Color;
        if (delta.Background is not null) s.Background = delta.Background;
        if (delta.BorderColor is not null) s.BorderColor = delta.BorderColor;
        if (delta.BorderWidth.HasValue) s.BorderWidth = delta.BorderWidth;
        if (delta.TextAlign is not null) s.TextAlign = delta.TextAlign;
        if (delta.VerticalAlign is not null) s.VerticalAlign = delta.VerticalAlign;
        if (delta.MarginLeft.HasValue) s.MarginLeft = delta.MarginLeft;
        if (delta.MarginRight.HasValue) s.MarginRight = delta.MarginRight;
        if (delta.MarginTop.HasValue) s.MarginTop = delta.MarginTop;
        if (delta.MarginBottom.HasValue) s.MarginBottom = delta.MarginBottom;
        if (delta.PaddingLeft.HasValue) s.PaddingLeft = delta.PaddingLeft;
        if (delta.PaddingRight.HasValue) s.PaddingRight = delta.PaddingRight;
        if (delta.PaddingTop.HasValue) s.PaddingTop = delta.PaddingTop;
        if (delta.PaddingBottom.HasValue) s.PaddingBottom = delta.PaddingBottom;
        if (delta.TextIndent.HasValue) s.TextIndent = delta.TextIndent;
        if (delta.LineHeight.HasValue) { s.LineHeight = delta.LineHeight; s.LineHeightIsMultiple = delta.LineHeightIsMultiple; }
        return s;
    }

    public static void Parse(XElement container, OdfStyleResolver styles, OdfStyle baseStyle,
        List<OdfRun> runs, string? linkUri = null, int depth = 0)
    {
        if (depth > MaxDepth) return;
        foreach (var node in container.Nodes())
        {
            if (node is XText text)
            {
                string clean = Clean(text.Value);
                if (clean.Length > 0) runs.Add(new OdfRun(clean, baseStyle.Clone(), linkUri));
                continue;
            }
            if (node is not XElement element) continue;

            if (element.Name == Text + "s")
            {
                int count = Math.Min(64, element.IntAttr(Text, "c", 1));
                runs.Add(new OdfRun(new string(' ', count), baseStyle.Clone(), linkUri));
            }
            else if (element.Name == Text + "tab")
            {
                runs.Add(new OdfRun("    ", baseStyle.Clone(), linkUri));
            }
            else if (element.Name == Text + "line-break")
            {
                runs.Add(new OdfRun("\n", baseStyle.Clone(), linkUri));
            }
            else if (element.Name == Text + "span")
            {
                OdfStyle spanStyle = Merge(baseStyle, styles.Resolve(element.Attr(Text, "style-name"), "text"));
                Parse(element, styles, spanStyle, runs, linkUri, depth + 1);
            }
            else if (element.Name == Text + "a")
            {
                string? href = element.Attr(Xlink, "href");
                string? nextLink = linkUri;
                if (href is not null && LinkUriPolicy.TryNormalize(href, out string normalized))
                    nextLink = normalized;
                Parse(element, styles, baseStyle, runs, nextLink, depth + 1);
            }
            else if (element.Name == Text + "page-number" || element.Name == Text + "page-count")
            {
                // 字段由布局层替换，此处先放占位标记（不会直接输出到 PDF）
                runs.Add(new OdfRun("\uE000" + (element.Name == Text + "page-number" ? "page" : "count") + "\uE001",
                    baseStyle.Clone(), linkUri));
            }
            else
            {
                Parse(element, styles, baseStyle, runs, linkUri, depth + 1);
            }
        }
    }

    /// <summary>把字段占位符替换为实际页码/总页数文本。</summary>
    public static List<OdfRun> ResolveFields(List<OdfRun> runs, int pageNumber, int pageCount)
    {
        var result = new List<OdfRun>(runs.Count);
        foreach (var run in runs)
        {
            if (!run.Text.Contains('\uE000'))
            {
                result.Add(run);
                continue;
            }
            string text = run.Text
                .Replace("\uE000page\uE001", pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Replace("\uE000count\uE001", pageCount.ToString(System.Globalization.CultureInfo.InvariantCulture));
            text = text.Replace("\uE000", string.Empty).Replace("\uE001", string.Empty);
            result.Add(new OdfRun(text, run.Style, run.LinkUri));
        }
        return result;
    }

    private static string Clean(string text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c == '\n' || c == '\t' || c >= 0x20 && c != 0x7F) sb.Append(c);
        }
        return sb.ToString();
    }
}

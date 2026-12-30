using System.Xml.Linq;
using Transtopdf.Core;
using Transtopdf.PlainText;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>ODT（OpenDocument Text）解析：正文块流、标题大纲、列表、表格、帧/图片、页眉页脚。</summary>
internal static class OdtParser
{
    public const int MaxBlocks = 100_000;

    public static OdfDocument Parse(OdfPackage package)
    {
        var doc = new OdfDocument { MimeType = "application/vnd.oasis.opendocument.text" };
        var styles = package.StyleResolver;
        var warnings = package.Warnings;
        var master = styles.FindMasterPage(null);
        doc.PageLayout = styles.GetPageLayout(master?.Attr(Style, "name"));

        if (master is not null)
        {
            ParseHeaderFooter(master.Element(Style + "header"), styles, doc.Header);
            ParseHeaderFooter(master.Element(Style + "footer"), styles, doc.Footer);
        }

        XElement? body = package.Content.Root?.Element(Office + "body")?.Element(Office + "text");
        if (body is null) throw new ConversionException("ODT 缺少 office:body/office:text。");
        ParseBlocks(body, package, doc, styles, warnings, depth: 0);
        return doc;
    }

    private static void ParseBlocks(XElement container, OdfPackage package, OdfDocument doc,
        OdfStyleResolver styles, WarningSink warnings, int depth)
    {
        if (depth > 16)
        {
            warnings.Add("ODT 嵌套层级过深，已停止递归。");
            return;
        }
        foreach (var element in container.Elements())
        {
            if (doc.Blocks.Count >= MaxBlocks)
            {
                warnings.Add("ODT 段落块超过安全上限，已截断。");
                return;
            }
            if (element.Name == Text + "p" || element.Name == Text + "h")
            {
                doc.Blocks.Add(new OdfParagraphBlock(ParseParagraph(element, styles)));
                // ODT 内联图片/文本框是段落的子元素，按文档顺序提取为后续块绘制
                foreach (var frameEl in element.Descendants())
                {
                    if (frameEl.Name != Draw + "frame" && frameEl.Name != Draw + "custom-shape") continue;
                    OdfFrame? inlineFrame = ParseFrame(frameEl, package, styles, warnings);
                    if (inlineFrame is not null) doc.Blocks.Add(new OdfFrameBlock(inlineFrame));
                }
            }
            else if (element.Name == Text + "list")
            {
                ParseList(element, doc, styles, depth + 1);
            }
            else if (element.Name == Table + "table")
            {
                if (element.Attr(Table, "print") == "false") continue;
                doc.Blocks.Add(new OdfTableBlock(OdfTableParser.Parse(element, styles, warnings)));
            }
            else if (element.Name == Draw + "frame" || element.Name == Draw + "custom-shape")
            {
                OdfFrame? frame = ParseFrame(element, package, styles, warnings);
                if (frame is not null) doc.Blocks.Add(new OdfFrameBlock(frame));
            }
            else if (element.Name == Text + "section" || element.Name == Text + "header" ||
                     element.Name == Text + "footer")
            {
                ParseBlocks(element, package, doc, styles, warnings, depth + 1);
            }
        }
    }

    private static OdfParagraph ParseParagraph(XElement element, OdfStyleResolver styles)
    {
        bool heading = element.Name == Text + "h";
        int outline = heading ? Math.Clamp(element.IntAttr(Text, "outline-level", 1), 1, 9) : 0;
        OdfStyle style = styles.Resolve(element.Attr(Text, "style-name"), "paragraph");
        if (outline > 0 && style.FontSize is null)
        {
            style.FontSize = outline switch { 1 => 18.0, 2 => 15.0, 3 => 13.0, _ => 11.5 };
            style.Bold = true;
        }
        var para = new OdfParagraph { Style = style, OutlineLevel = outline };
        OdfInlineParser.Parse(element, styles, style, para.Runs);
        return para;
    }

    private static void ParseList(XElement list, OdfDocument doc, OdfStyleResolver styles, int depth)
    {
        if (depth > 8) return;
        int index = Math.Max(1, list.IntAttr(Text, "start-value", 1));
        bool ordered = list.Attr(Text, "style-name")?.Contains("Number", StringComparison.OrdinalIgnoreCase) == true;
        foreach (var item in list.Elements(Text + "list-item"))
        {
            foreach (var child in item.Elements())
            {
                if (child.Name == Text + "list")
                {
                    ParseList(child, doc, styles, depth + 1);
                    continue;
                }
                if (child.Name != Text + "p" && child.Name != Text + "h") continue;
                var para = ParseParagraph(child, styles);
                para.ListMarker = ordered ? $"{index}. " : (depth % 2 == 1 ? "• " : "– ");
                double indent = 18.0 * depth;
                para.Style.MarginLeft = (para.Style.MarginLeft ?? 0) + indent;
                para.Style.TextIndent = -12.0;
                doc.Blocks.Add(new OdfParagraphBlock(para));
                index++;
            }
        }
    }

    private static OdfFrame? ParseFrame(XElement element, OdfPackage package, OdfStyleResolver styles,
        WarningSink warnings)
    {
        var frame = new OdfFrame();
        string? styleName = element.Attr(Draw, "style-name") ?? element.Attr(Text, "style-name");
        frame.Style = styles.Resolve(styleName, "graphic");
        double? x = ParseNullableLength(element.Attr(Svg, "x"));
        double? y = ParseNullableLength(element.Attr(Svg, "y"));
        frame.IsAbsolute = x.HasValue && y.HasValue;
        frame.X = x ?? 0;
        frame.Y = y ?? 0;
        frame.Width = ParseNullableLength(element.Attr(Svg, "width")) ?? 0;
        frame.Height = ParseNullableLength(element.Attr(Svg, "height")) ?? 0;
        frame.ZIndex = element.IntAttr(Draw, "z-index", 0);

        XElement? image = element.Descendants(Draw + "image").FirstOrDefault();
        if (image is not null)
        {
            frame.ShapeKind = "image";
            frame.Image = package.ResolveImage(image.Attr(Xlink, "href"));
            if (frame.Image is null) return null;
            if (frame.Width <= 0 || frame.Height <= 0)
            {
                double scale = 72.0 / 96.0;
                frame.Width = frame.Image.PixelWidth * scale;
                frame.Height = frame.Image.PixelHeight * scale;
            }
            return frame;
        }

        XElement? textBox = element.Descendants(Draw + "text-box").FirstOrDefault();
        if (textBox is not null)
        {
            frame.ShapeKind = "text-box";
            foreach (var p in textBox.Elements(Text + "p"))
                frame.Paragraphs.Add(ParseParagraph(p, styles));
            return frame;
        }

        var shape = element.Descendants().FirstOrDefault(e =>
            e.Name == Draw + "rect" || e.Name == Draw + "ellipse" || e.Name == Draw + "custom-shape");
        if (shape is not null)
        {
            frame.ShapeKind = shape.Name == Draw + "rect" ? "rect" : "approximated-shape";
            if (frame.ShapeKind == "approximated-shape")
                warnings.Add("ODT 非矩形形状按外接矩形近似。");
            foreach (var p in shape.Elements(Text + "p"))
                frame.Paragraphs.Add(ParseParagraph(p, styles));
            return frame;
        }
        return null;
    }

    private static void ParseHeaderFooter(XElement? container, OdfStyleResolver styles, OdfHeaderFooter target)
    {
        if (container is null) return;
        foreach (var p in container.Descendants(Text + "p"))
        {
            var para = ParseParagraph(p, styles);
            string? align = para.Style.TextAlign;
            if (align == "center") target.Center.Add(para);
            else if (align is "end" or "right") target.Right.Add(para);
            else target.Left.Add(para);
        }
    }

    private static double? ParseNullableLength(string? raw)
        => string.IsNullOrWhiteSpace(raw) ? null : OdfUnits.ToPoints(raw);
}

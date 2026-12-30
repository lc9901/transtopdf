using System.Xml.Linq;
using Transtopdf.Core;
using Transtopdf.PlainText;
using static Transtopdf.Odf.OdfNs;

namespace Transtopdf.Odf;

/// <summary>ODP（OpenDocument Presentation）解析：页面尺寸、母版/页背景、形状/文本框/图片与层序。</summary>
internal static class OdpParser
{
    public const int MaxSlides = 1_000;

    public static OdfDocument Parse(OdfPackage package)
    {
        var doc = new OdfDocument { MimeType = OdfPipeline.MimePresentation };
        var styles = package.StyleResolver;
        var warnings = package.Warnings;
        XElement? master = styles.FindMasterPage(null);
        string? layoutName = master?.Attr(Style, "page-layout-name");
        bool hasLayout = layoutName is not null &&
            (package.Styles.Descendants(Style + "page-layout").Any(e => e.Attr(Style, "name") == layoutName) ||
             package.Content.Descendants(Style + "page-layout").Any(e => e.Attr(Style, "name") == layoutName));
        doc.PageLayout = hasLayout ? styles.GetPageLayout(layoutName) : OdfPageLayout.DefaultSlide;

        PdfColor? masterBg = ResolveDrawingPageBackground(master?.Attr(Draw, "style-name"), styles);

        XElement? presentation = package.Content.Root?.Element(Office + "body")?.Element(Office + "presentation");
        if (presentation is null) throw new ConversionException("ODP 缺少 office:body/office:presentation。");

        foreach (var pageEl in presentation.Elements(Draw + "page"))
        {
            if (doc.Slides.Count >= MaxSlides)
            {
                warnings.Add("ODP 幻灯片数量超过安全上限，已截断。");
                break;
            }
            var slide = new OdfSlide
            {
                Name = pageEl.Attr(Draw, "name") ?? string.Empty,
                Hidden = pageEl.Attr(Presentation, "visibility") == "hidden",
                Background = ResolveDrawingPageBackground(pageEl.Attr(Draw, "style-name"), styles) ?? masterBg,
            };
            int seq = 0;
            foreach (var child in pageEl.Elements())
            {
                OdfFrame? frame = ParseShape(child, package, styles, warnings, ref seq);
                if (frame is not null) slide.Frames.Add(frame);
            }
            // draw:z-index 升序，缺省按文档顺序
            var ordered = slide.Frames.Select((f, i) => (f, i))
                .OrderBy(x => x.f.ZIndex == 0 ? int.MaxValue : x.f.ZIndex)
                .ThenBy(x => x.i)
                .Select(x => x.f).ToList();
            slide.Frames.Clear();
            slide.Frames.AddRange(ordered);
            doc.Slides.Add(slide);
        }
        return doc;
    }

    private static PdfColor? ResolveDrawingPageBackground(string? styleName, OdfStyleResolver styles)
        => string.IsNullOrEmpty(styleName) ? null : styles.Resolve(styleName, "graphic").Background;

    private static OdfFrame? ParseShape(XElement element, OdfPackage package, OdfStyleResolver styles,
        WarningSink warnings, ref int seq)
    {
        string name = element.Name.LocalName;
        if (name is not ("frame" or "custom-shape" or "rect" or "ellipse" or "line" or "connector" or "g"))
            return null;

        if (name == "g")
        {
            foreach (var child in element.Elements())
                ParseShape(child, package, styles, warnings, ref seq);
            return null;
        }

        var frame = new OdfFrame
        {
            ShapeKind = name,
            ZIndex = element.IntAttr(Draw, "z-index", 0),
            Style = styles.Resolve(element.Attr(Draw, "style-name"), "graphic"),
        };
        if (frame.ZIndex == 0) frame.ZIndex = ++seq;
        frame.X = OdfUnits.ToPoints(element.Attr(Svg, "x"));
        frame.Y = OdfUnits.ToPoints(element.Attr(Svg, "y"));
        frame.Width = OdfUnits.ToPoints(element.Attr(Svg, "width"));
        frame.Height = OdfUnits.ToPoints(element.Attr(Svg, "height"));
        if (name is "line" or "connector")
        {
            frame.EndX = OdfUnits.ToPoints(element.Attr(Svg, "x2"));
            frame.EndY = OdfUnits.ToPoints(element.Attr(Svg, "y2"));
            return frame;
        }

        XElement? image = element.Descendants(Draw + "image").FirstOrDefault();
        if (image is not null)
        {
            frame.Image = package.ResolveImage(image.Attr(Xlink, "href"));
            if (frame.Image is null) return null;
            return frame;
        }

        var textContainer = element.Descendants(Draw + "text-box").FirstOrDefault() ?? element;
        foreach (var p in textContainer.Descendants(Text + "p"))
        {
            var para = new OdfParagraph
            {
                Style = OdfInlineParser.Merge(frame.Style, styles.Resolve(p.Attr(Text, "style-name"), "paragraph")),
            };
            OdfInlineParser.Parse(p, styles, para.Style, para.Runs);
            frame.Paragraphs.Add(para);
        }
        if (name is "ellipse" or "custom-shape")
            warnings.Add("ODP 非矩形形状按外接矩形近似。");
        return frame;
    }
}

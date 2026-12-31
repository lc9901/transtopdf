using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Transtopdf.Core;

namespace Transtopdf.Docx;

/// <summary>单个 OOXML part 的解析上下文：统一携带默认制表位与资源解析委托。</summary>
internal sealed class ParseContext
{
    public double DefaultTabStop { get; init; } = 36;
    public Func<string, PdfImageSource?>? ResolveImage { get; init; }
    /// <summary>把 r:id 解析为通过协议白名单校验的外部链接；不合法或缺失返回 null。</summary>
    public Func<string, string?>? ResolveHyperlink { get; init; }
    /// <summary>主题字体（解析 w:rFonts 的 asciiTheme / eastAsiaTheme 等主题引用）；缺失时为 null。</summary>
    public ThemeFonts? Theme { get; init; }
}

internal static partial class DocxParser
{
    internal static List<BlockNode> ParseBlocks(XElement container, ParseContext ctx)
    {
        var blocks = new List<BlockNode>();
        foreach (var child in container.Elements())
        {
            if (child.Name == W + "p")
                blocks.Add(ParseParagraph(child, ctx));
            else if (child.Name == W + "tbl")
                blocks.Add(ParseTable(child, ctx));
            else if (child.Name == W + "sdt")
            {
                var content = child.Element(W + "sdtContent");
                if (content is not null)
                    blocks.AddRange(ParseBlocks(content, ctx));
            }
            else if (child.Name == MC + "AlternateContent")
            {
                var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
                if (chosen is not null)
                    blocks.AddRange(ParseBlocks(chosen, ctx));
            }
            else if (child.Name == W + "customXml")
            {
                blocks.AddRange(ParseBlocks(child, ctx));
            }
        }
        return blocks;
    }

    private static ParagraphNode ParseParagraph(XElement p, ParseContext ctx)
    {
        var props = new ParagraphProperties { DefaultTabStop = ctx.DefaultTabStop };
        var pPr = p.Element(W + "pPr");
        if (pPr is not null) ApplyParagraphXml(props, pPr);

        var inlines = new List<InlineNode>();
        var fieldStack = new Stack<FieldState>();
        ReadInlineChildren(p, props, inlines, fieldStack, ctx);
        // 跨段落域（如目录 TOC 域：begin/separate 在首条，end 在末条之后）：
        // 段落结束时仍未闭合的域，其已展开的结果内容按本段普通内容渲染，直接摊平到本段行内流
        while (fieldStack.Count > 0)
        {
            var state = fieldStack.Pop();
            if (state.InResult) inlines.AddRange(state.Cached);
        }
        return new ParagraphNode(props, inlines);
    }

    private sealed class FieldState
    {
        public StringBuilder Instruction { get; } = new();
        public List<InlineNode> Cached { get; } = new();
        public bool InResult { get; set; }
    }

    private static void ReadInlineChildren(
        XElement container,
        ParagraphProperties paragraphProperties,
        List<InlineNode> output,
        Stack<FieldState> fieldStack,
        ParseContext ctx)
    {
        foreach (var child in container.Elements())
        {
            if (child.Name == W + "pPr" || child.Name == W + "sectPr" ||
                child.Name == W + "bookmarkEnd" ||
                child.Name == W + "proofErr" || child.Name == W + "permStart" || child.Name == W + "permEnd")
                continue;

            // 书签起点：记录内部链接锚点位置（不产生可见内容）
            if (child.Name == W + "bookmarkStart")
            {
                string? name = Attr(child, "name");
                if (!string.IsNullOrWhiteSpace(name))
                    AppendInline(output, fieldStack, new BookmarkNode(name));
                continue;
            }

            // 修订：接受插入，忽略删除
            if (child.Name == W + "del" || child.Name == W + "moveFrom") continue;
            if (child.Name == W + "ins" || child.Name == W + "moveTo")
            {
                ReadInlineChildren(child, paragraphProperties, output, fieldStack, ctx);
                continue;
            }

            if (child.Name == W + "fldChar")
            {
                HandleFieldChar(Attr(child, "fldCharType") ?? "", output, fieldStack);
                continue;
            }

            if (child.Name == W + "instrText")
            {
                if (fieldStack.Count > 0 && !fieldStack.Peek().InResult)
                    fieldStack.Peek().Instruction.Append(child.Value);
                continue;
            }

            if (child.Name == W + "fldSimple")
            {
                string instr = Attr(child, "instr") ?? "";
                var cached = new List<InlineNode>();
                var nested = new Stack<FieldState>();
                ReadInlineChildren(child, paragraphProperties, cached, nested, ctx);
                AppendInline(output, fieldStack, new FieldNode(instr.Trim(), cached));
                continue;
            }

            if (child.Name == W + "sdt")
            {
                var content = child.Element(W + "sdtContent");
                if (content is not null)
                    ReadInlineChildren(content, paragraphProperties, output, fieldStack, ctx);
                continue;
            }

            if (child.Name == MC + "AlternateContent")
            {
                // 硬事实：只能取一份，优先 mc:Choice
                var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
                if (chosen is not null)
                    ReadInlineChildren(chosen, paragraphProperties, output, fieldStack, ctx);
                continue;
            }

            if (child.Name == W + "hyperlink")
            {
                string? rId = Attr(child, R + "id");
                string? uri = string.IsNullOrEmpty(rId) ? null : ctx.ResolveHyperlink?.Invoke(rId);
                string? anchor = Attr(child, "anchor");
                if (string.IsNullOrWhiteSpace(anchor)) anchor = null;

                if (uri is null && anchor is null)
                {
                    // 无有效目标（或协议被白名单拒绝）：保留文字，不生成链接
                    ReadInlineChildren(child, paragraphProperties, output, fieldStack, ctx);
                }
                else
                {
                    // 子内容独立于外层域栈收集，再整体包裹成 HyperlinkNode
                    var children = new List<InlineNode>();
                    ReadInlineChildren(child, paragraphProperties, children, new Stack<FieldState>(), ctx);
                    AppendInline(output, fieldStack, new HyperlinkNode(uri, anchor, children));
                }
                continue;
            }

            if (child.Name == W + "smartTag" || child.Name == W + "customXml")
            {
                ReadInlineChildren(child, paragraphProperties, output, fieldStack, ctx);
                continue;
            }

            if (child.Name == W + "r")
            {
                ReadRun(child, output, fieldStack, ctx);
                continue;
            }

            // 其余未知元素（如 m:oMath、w:object 等）按占位处理，确保不静默丢失
            AppendInline(output, fieldStack, new UnsupportedObjectNode(child.Name.LocalName));
        }
    }

    private static void AppendInline(List<InlineNode> output, Stack<FieldState> fieldStack, InlineNode node)
    {
        if (fieldStack.Count == 0)
            output.Add(node);
        else if (fieldStack.Peek().InResult)
            fieldStack.Peek().Cached.Add(node);
    }

    /// <summary>
    /// 处理域控制字符（w:fldChar，位于 w:r 内）：begin 压栈、separate 进入结果区、end 出栈并生成 FieldNode。
    /// </summary>
    private static void HandleFieldChar(string type, List<InlineNode> output, Stack<FieldState> fieldStack)
    {
        if (type == "begin")
        {
            fieldStack.Push(new FieldState());
        }
        else if (type == "separate" && fieldStack.Count > 0)
        {
            fieldStack.Peek().InResult = true;
        }
        else if (type == "end" && fieldStack.Count > 0)
        {
            var state = fieldStack.Pop();
            AppendInline(output, fieldStack, new FieldNode(state.Instruction.ToString().Trim(), state.Cached));
        }
    }

    /// <summary>
    /// 读取一个 run 的子元素：域控制字符（w:fldChar / w:instrText）与普通内容按文档顺序处理，
    /// 使域指令、域结果与嵌套域（如 HYPERLINK 内嵌 PAGEREF）都能正确进入各自的域状态。
    /// </summary>
    private static void ReadRun(XElement r, List<InlineNode> output, Stack<FieldState> fieldStack, ParseContext ctx)
    {
        var props = new RunProperties();
        var rPr = r.Element(W + "rPr");
        if (rPr is not null) ApplyRunXml(props, rPr, ctx.Theme);

        foreach (var child in r.Elements())
        {
            if (child.Name == W + "rPr" || child.Name == W + "rPrChange") continue;
            if (child.Name == W + "fldChar")
            {
                HandleFieldChar(Attr(child, "fldCharType") ?? "", output, fieldStack);
                continue;
            }
            if (child.Name == W + "instrText")
            {
                if (fieldStack.Count > 0 && !fieldStack.Peek().InResult)
                    fieldStack.Peek().Instruction.Append(child.Value);
                continue;
            }
            foreach (var inline in ParseRunContent(child, props, ctx))
                AppendInline(output, fieldStack, inline);
        }
    }

    private static List<InlineNode> ParseRunContent(XElement child, RunProperties props, ParseContext ctx)
    {
        var result = new List<InlineNode>();
        if (child.Name == W + "t")
            result.Add(new RunNode(props, child.Value));
        else if (child.Name == W + "tab")
            result.Add(new TabNode(props));
        else if (child.Name == W + "br")
        {
            string? breakType = Attr(child, "type");
            result.Add(new BreakNode(props,
                PageBreak: breakType == "page",
                ColumnBreak: breakType == "column"));
        }
        else if (child.Name == W + "cr")
            result.Add(new BreakNode(props, false));
        else if (child.Name == W + "noBreakHyphen")
            result.Add(new RunNode(props, "-"));
        else if (child.Name == W + "softHyphen")
            result.Add(new RunNode(props, "\u00AD"));
        else if (child.Name == W + "footnoteReference" || child.Name == W + "endnoteReference")
        {
            bool isEndnote = child.Name == W + "endnoteReference";
            if (int.TryParse(Attr(child, "id"), NumberStyles.Integer, Inv, out int noteId) && noteId > 0)
                result.Add(new NoteReferenceNode(noteId, isEndnote, props));
        }
        else if (child.Name == W + "footnoteRef" || child.Name == W + "endnoteRef")
        {
            result.Add(new NoteMarkerNode(child.Name == W + "endnoteRef", props));
        }
        else if (child.Name == W + "sym")
        {
            // 符号字符（Wingdings / Wingdings 2 的复选框等）：w:char 为 4 位十六进制码位，w:font 为符号字体名
            string? symbolFont = Attr(child, "font");
            string? hex = Attr(child, "char");
            if (!string.IsNullOrWhiteSpace(symbolFont) && !string.IsNullOrWhiteSpace(hex) &&
                int.TryParse(hex, NumberStyles.HexNumber, Inv, out int symbolCode) && symbolCode > 0)
                result.Add(new SymbolNode(symbolFont, symbolCode, props));
        }
        else if (child.Name == W + "drawing")
            result.AddRange(ParseDrawing(child, ctx));
        else if (child.Name == W + "pict")
            result.AddRange(ParseVmlPict(child, ctx));
        else if (child.Name == W + "object")
            result.Add(new UnsupportedObjectNode("object"));
        else if (child.Name == MC + "AlternateContent")
        {
            // 硬事实：只能取一份，优先 mc:Choice；沿用外层 run 的字符属性解析其中的内容
            var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
            if (chosen is not null)
            {
                foreach (var nested in chosen.Elements())
                {
                    if (nested.Name == W + "rPr" || nested.Name == W + "rPrChange") continue;
                    if (nested.Name == W + "r")
                    {
                        var nestedProps = new RunProperties();
                        var nestedRPr = nested.Element(W + "rPr");
                        if (nestedRPr is not null) ApplyRunXml(nestedProps, nestedRPr, ctx.Theme);
                        foreach (var inner in nested.Elements())
                        {
                            if (inner.Name == W + "rPr" || inner.Name == W + "rPrChange") continue;
                            result.AddRange(ParseRunContent(inner, nestedProps, ctx));
                        }
                        continue;
                    }
                    result.AddRange(ParseRunContent(nested, props, ctx));
                }
            }
        }
        return result;
    }

    private static List<InlineNode> ParseDrawing(XElement drawing, ParseContext ctx)
    {
        var result = new List<InlineNode>();
        foreach (var container in drawing.Elements())
        {
            if (container.Name != WP + "inline" && container.Name != WP + "anchor") continue;
            bool isFloating = container.Name == WP + "anchor";
            double w = EmuToPt(Attr(container.Element(WP + "extent"), "cx"));
            double h = EmuToPt(Attr(container.Element(WP + "extent"), "cy"));
            AnchorPosition? anchor = isFloating ? ParseAnchor(container) : null;

            // DrawingML 文本框：wps:wsp > wps:txbx > w:txbxContent，内容走完整块级解析递归
            var txbxContent = container.Descendants(WPS + "txbx").Select(t => t.Element(W + "txbxContent"))
                .FirstOrDefault(c => c is not null);
            if (txbxContent is not null)
            {
                if (w <= 0) w = 144;
                if (h <= 0) h = 72;
                var (fill, stroke, strokeWidth) = ParseDrawingShapeStyle(container);
                var (l, t, r, b) = ParseTextBoxInsets(container);
                var blocks = ParseBlocks(txbxContent, ctx);
                result.Add(new TextBoxNode(w, h, l, t, r, b, fill, stroke, strokeWidth,
                    isFloating ? anchor : null, blocks, AutoFit: IsAutoFitShape(container)));
                continue;
            }

            var blip = container.Descendants(A + "blip").FirstOrDefault();
            string? rId = blip is null ? null : Attr(blip, R + "embed") ?? Attr(blip, R + "link");
            PdfImageSource? image = ctx.ResolveImage is null ? null : ctx.ResolveImage(rId ?? "");
            if (image is null)
            {
                result.Add(new UnsupportedObjectNode(isFloating ? "anchor" : "drawing"));
                continue;
            }

            if (w <= 0 || h <= 0)
            {
                double ratio = (double)image.PixelWidth / Math.Max(1, image.PixelHeight);
                h = 144;
                w = h * ratio;
            }
            ImageCrop? crop = null;
            var srcRect = container.Descendants(A + "srcRect").FirstOrDefault();
            if (srcRect is not null) crop = ParseSrcRect(srcRect);
            result.Add(new ImageNode(image, w, h, isFloating, crop, isFloating ? anchor : null));
        }
        if (result.Count == 0)
            result.Add(new UnsupportedObjectNode("drawing"));
        return result;
    }

    /// <summary>
    /// 解析 wp:anchor 的 positionH/positionV、环绕方式（wrapNone/wrapSquare/wrapTight/wrapThrough/wrapTopAndBottom）、
    /// 四周环绕间距（distT/distB/distL/distR，EMU）、behindDoc 与 relativeHeight；偏移为 EMU 转 pt，对齐优先于偏移。
    /// </summary>
    private static AnchorPosition? ParseAnchor(XElement anchor)
    {
        var h = anchor.Element(WP + "positionH");
        var v = anchor.Element(WP + "positionV");
        if (h is null && v is null) return null;

        static double OffsetOf(XElement? axis)
        {
            string? raw = axis?.Element(WP + "posOffset")?.Value;
            return double.TryParse(raw, NumberStyles.Float, Inv, out double emu) ? emu / 12700.0 : 0;
        }

        static string? AlignOf(XElement? axis)
        {
            string? raw = axis?.Element(WP + "align")?.Value;
            return string.IsNullOrWhiteSpace(raw) ? null : raw.Trim();
        }

        // 环绕方式与间距：wrapSquare 等元素上的 dist* 优先于 wp:anchor 的同名属性
        string wrapMode = "none";
        double distL = EmuToPt(Attr(anchor, "distL"));
        double distT = EmuToPt(Attr(anchor, "distT"));
        double distR = EmuToPt(Attr(anchor, "distR"));
        double distB = EmuToPt(Attr(anchor, "distB"));
        var wrap = anchor.Element(WP + "wrapSquare") ?? anchor.Element(WP + "wrapTight")
            ?? anchor.Element(WP + "wrapThrough") ?? anchor.Element(WP + "wrapTopAndBottom");
        if (wrap is not null)
        {
            wrapMode = wrap.Name.LocalName switch
            {
                "wrapSquare" => "square",
                "wrapTight" => "tight",
                "wrapThrough" => "through",
                "wrapTopAndBottom" => "topAndBottom",
                _ => "none",
            };
            if (wrap.Attribute("distL") is not null) distL = EmuToPt(Attr(wrap, "distL"));
            if (wrap.Attribute("distT") is not null) distT = EmuToPt(Attr(wrap, "distT"));
            if (wrap.Attribute("distR") is not null) distR = EmuToPt(Attr(wrap, "distR"));
            if (wrap.Attribute("distB") is not null) distB = EmuToPt(Attr(wrap, "distB"));
        }

        string? behindRaw = Attr(anchor, "behindDoc");
        bool behind = behindRaw is "1" or "true" or "on";
        int.TryParse(Attr(anchor, "relativeHeight"), NumberStyles.Integer, Inv, out int relativeHeight);

        return new AnchorPosition(
            Attr(h, "relativeFrom"),
            OffsetOf(h),
            AlignOf(h),
            Attr(v, "relativeFrom"),
            OffsetOf(v),
            AlignOf(v),
            wrapMode,
            Math.Max(0, distL),
            Math.Max(0, distT),
            Math.Max(0, distR),
            Math.Max(0, distB),
            behind,
            relativeHeight);
    }

    /// <summary>DrawingML 文本框填充/描边：读取 wps:spPr 的 a:solidFill / a:ln，无显式声明时为无填充无描边。</summary>
    private static (PdfColor? Fill, PdfColor? Stroke, double StrokeWidth) ParseDrawingShapeStyle(XElement container)
    {
        var spPr = container.Descendants(WPS + "spPr").FirstOrDefault();
        if (spPr is null) return (null, null, 0);

        PdfColor? fill = spPr.Element(A + "noFill") is not null ? null : ParseSolidFill(spPr);
        PdfColor? stroke = null;
        double strokeWidth = 0;
        var ln = spPr.Element(A + "ln");
        if (ln is not null)
        {
            if (double.TryParse(Attr(ln, "w"), NumberStyles.Float, Inv, out double wEmu))
                strokeWidth = wEmu / 12700.0;
            if (ln.Element(A + "noFill") is null)
                stroke = ParseSolidFill(ln);
        }
        return (fill, stroke, strokeWidth);
    }

    private static PdfColor? ParseSolidFill(XElement parent)
    {
        var color = parent.Element(A + "solidFill")?.Element(A + "srgbClr");
        return ParseHexColor(Attr(color, "val"));
    }

    /// <summary>文本框内边距（EMU）：缺省采用 Word 默认值 左右 7.2pt、上下 3.6pt。</summary>
    private static (double Left, double Top, double Right, double Bottom) ParseTextBoxInsets(XElement container)
    {
        const double defaultLr = 7.2;
        const double defaultTb = 3.6;
        var bodyPr = container.Descendants(WPS + "bodyPr").FirstOrDefault();
        double Resolve(string attr, double fallback)
            => bodyPr is null ? fallback
                : double.TryParse(Attr(bodyPr, attr), NumberStyles.Float, Inv, out double emu) ? emu / 12700.0 : fallback;
        return (Resolve("lIns", defaultLr), Resolve("tIns", defaultTb),
            Resolve("rIns", defaultLr), Resolve("bIns", defaultTb));
    }

    /// <summary>a:srcRect 的 l/t/r/b 为非负整型千分比（100000 = 100%），换算为 0..1 比例。</summary>
    private static ImageCrop? ParseSrcRect(XElement srcRect)
    {
        double l = ParseThousandthPercent(Attr(srcRect, "l"));
        double t = ParseThousandthPercent(Attr(srcRect, "t"));
        double r = ParseThousandthPercent(Attr(srcRect, "r"));
        double b = ParseThousandthPercent(Attr(srcRect, "b"));
        var crop = new ImageCrop(l, t, r, b);
        return crop.IsValid && !crop.IsEmpty ? crop : null;
    }

    private static double ParseThousandthPercent(string? value)
        => double.TryParse(value, NumberStyles.Float, Inv, out double v) ? Math.Clamp(v / 100000.0, 0, 1) : 0;

    /// <summary>VML 裁剪属性支持小数比例、百分比与 1/65536 定点（后缀 f）。</summary>
    private static ImageCrop? ParseVmlCrop(XElement imagedata)
    {
        double l = ParseVmlFraction(Attr(imagedata, "cropleft"));
        double t = ParseVmlFraction(Attr(imagedata, "croptop"));
        double r = ParseVmlFraction(Attr(imagedata, "cropright"));
        double b = ParseVmlFraction(Attr(imagedata, "cropbottom"));
        var crop = new ImageCrop(l, t, r, b);
        return crop.IsValid && !crop.IsEmpty ? crop : null;
    }

    private static double ParseVmlFraction(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return 0;
        string s = raw.Trim();
        if (s.EndsWith('%') && double.TryParse(s[..^1], NumberStyles.Float, Inv, out double pct))
            return Math.Clamp(pct / 100.0, 0, 1);
        if (s.EndsWith('f') && double.TryParse(s[..^1], NumberStyles.Float, Inv, out double fixedPoint))
            return Math.Clamp(fixedPoint / 65536.0, 0, 1);
        return double.TryParse(s, NumberStyles.Float, Inv, out double v) ? Math.Clamp(v, 0, 1) : 0;
    }

    private static List<InlineNode> ParseVmlPict(XElement pict, ParseContext ctx)
    {
        // VML 文本框：v:shape/v:rect 等 > v:textbox > w:txbxContent，内部同样是完整块级内容流
        var textbox = pict.Descendants(V + "textbox").FirstOrDefault();
        var txbxContent = textbox?.Element(W + "txbxContent");
        if (textbox is not null && txbxContent is not null)
        {
            var boxShape = textbox.Ancestors().FirstOrDefault(e => e.Name.Namespace == V);
            return new List<InlineNode> { ParseVmlTextBox(boxShape, textbox, txbxContent, ctx) };
        }

        var shape = pict.Descendants().FirstOrDefault(e => e.Name.Namespace == V && e.Element(V + "imagedata") is not null)
            ?? pict.Descendants(V + "shape").FirstOrDefault();
        var imagedata = shape?.Element(V + "imagedata") ?? pict.Descendants(V + "imagedata").FirstOrDefault();
        string? rId = imagedata is null ? null : Attr(imagedata, R + "id");
        PdfImageSource? image = ctx.ResolveImage is null ? null : ctx.ResolveImage(rId ?? "");
        if (image is null)
            return new List<InlineNode> { new UnsupportedObjectNode("pict") };

        string? style = Attr(shape, "style");
        double w = ParseVmlStyleLength(style, "width");
        double h = ParseVmlStyleLength(style, "height");
        if (w <= 0) w = ParseVmlLength(Attr(shape, "w"));
        if (h <= 0) h = ParseVmlLength(Attr(shape, "h"));
        if (w <= 0 || h <= 0)
        {
            double ratio = (double)image.PixelWidth / Math.Max(1, image.PixelHeight);
            if (h <= 0) h = 144;
            if (w <= 0) w = h * ratio;
        }
        ImageCrop? vmlCrop = imagedata is null ? null : ParseVmlCrop(imagedata);
        return new List<InlineNode> { new ImageNode(image, w, h, false, vmlCrop) };
    }

    private static TextBoxNode ParseVmlTextBox(XElement? shape, XElement textbox, XElement content, ParseContext ctx)
    {
        string? style = Attr(shape, "style");
        double w = ParseVmlStyleLength(style, "width");
        double h = ParseVmlStyleLength(style, "height");
        if (w <= 0) w = ParseVmlLength(Attr(shape, "w"));
        if (h <= 0) h = ParseVmlLength(Attr(shape, "h"));
        if (w <= 0) w = 144;
        if (h <= 0) h = 72;

        AnchorPosition? anchor = null;
        if (string.Equals(ParseVmlStyleValue(style, "position"), "absolute", StringComparison.OrdinalIgnoreCase))
        {
            double offsetX = ParseVmlStyleLength(style, "margin-left");
            if (ParseVmlStyleValue(style, "margin-left") is null) offsetX = ParseVmlStyleLength(style, "left");
            double offsetY = ParseVmlStyleLength(style, "margin-top");
            if (ParseVmlStyleValue(style, "margin-top") is null) offsetY = ParseVmlStyleLength(style, "top");
            // VML 并行属性：环绕方式、z-index（负值表示置于文字下方）与环绕间距
            string wrapMode = ParseVmlStyleValue(style, "mso-wrap-style")?.Trim().ToLowerInvariant() switch
            {
                "square" => "square",
                "tight" => "tight",
                "through" => "through",
                "top-and-bottom" or "topandbottom" => "topAndBottom",
                _ => "none",
            };
            double.TryParse(ParseVmlStyleValue(style, "z-index"), NumberStyles.Float, Inv, out double zIndex);
            anchor = new AnchorPosition(
                MapVmlHorizontalRelative(ParseVmlStyleValue(style, "mso-position-horizontal-relative")),
                offsetX,
                null,
                MapVmlVerticalRelative(ParseVmlStyleValue(style, "mso-position-vertical-relative")),
                offsetY,
                null,
                wrapMode,
                Math.Max(0, ParseVmlStyleLength(style, "mso-wrap-distance-left")),
                Math.Max(0, ParseVmlStyleLength(style, "mso-wrap-distance-top")),
                Math.Max(0, ParseVmlStyleLength(style, "mso-wrap-distance-right")),
                Math.Max(0, ParseVmlStyleLength(style, "mso-wrap-distance-bottom")),
                zIndex < 0,
                (int)Math.Round(zIndex));
        }

        PdfColor? fill = null;
        if (!string.Equals(Attr(shape, "filled"), "f", StringComparison.OrdinalIgnoreCase))
            fill = ParseVmlColor(Attr(shape, "fillcolor"));
        PdfColor? stroke = null;
        double strokeWidth = 0;
        if (!string.Equals(Attr(shape, "stroked"), "f", StringComparison.OrdinalIgnoreCase))
        {
            stroke = ParseVmlColor(Attr(shape, "strokecolor"));
            if (stroke is not null)
            {
                strokeWidth = ParseVmlLength(Attr(shape, "strokeweight"));
                if (strokeWidth <= 0) strokeWidth = 0.75;
            }
        }

        var (l, t, r, b) = ParseVmlTextBoxInsets(Attr(textbox, "inset"));
        bool autoFit = string.Equals(ParseVmlStyleValue(Attr(textbox, "style"), "mso-fit-shape-to-text"), "t",
            StringComparison.OrdinalIgnoreCase);
        return new TextBoxNode(w, h, l, t, r, b, fill, stroke, strokeWidth, anchor, ParseBlocks(content, ctx),
            AutoFit: autoFit);
    }

    /// <summary>DrawingML 文本框是否随内容收缩（wps:bodyPr 下的 a:spAutoFit）。</summary>
    private static bool IsAutoFitShape(XElement container)
        => container.Descendants(A + "spAutoFit").Any();

    /// <summary>VML 相对基准名映射到与 DrawingML 一致的内部名称。</summary>
    private static string MapVmlHorizontalRelative(string? raw) => raw?.Trim().ToLowerInvariant() switch
    {
        "page" => "page",
        "margin" or "leftmargin" or "rightmargin" or "insidemargin" or "outsidemargin" => "margin",
        "char" or "character" or "text" => "character",
        _ => "column",
    };

    private static string MapVmlVerticalRelative(string? raw) => raw?.Trim().ToLowerInvariant() switch
    {
        "page" => "page",
        "margin" or "topmargin" or "bottommargin" or "insidemargin" or "outsidemargin" => "margin",
        "line" or "text" => "line",
        _ => "paragraph",
    };

    private static PdfColor? ParseVmlColor(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        string s = raw.Trim();
        if (s.StartsWith('#')) s = s[1..];
        if (s.Length == 6 && s.All(Uri.IsHexDigit)) return ParseHexColor(s);
        return s.ToLowerInvariant() switch
        {
            "white" => PdfColor.White,
            "black" => PdfColor.Black,
            "red" => new PdfColor(255, 0, 0),
            "blue" => new PdfColor(0, 0, 255),
            "green" => new PdfColor(0, 128, 0),
            "yellow" => new PdfColor(255, 255, 0),
            "gray" or "grey" => new PdfColor(128, 128, 128),
            "silver" => new PdfColor(192, 192, 192),
            _ => null,
        };
    }

    /// <summary>VML textbox 的 inset 为「左,上,右,下」，缺省采用 Word 默认 7.2pt / 3.6pt。</summary>
    private static (double Left, double Top, double Right, double Bottom) ParseVmlTextBoxInsets(string? inset)
    {
        if (string.IsNullOrWhiteSpace(inset)) return (7.2, 3.6, 7.2, 3.6);
        string[] parts = inset.Split(',', StringSplitOptions.TrimEntries);
        double At(int index, double fallback)
            => index < parts.Length && parts[index].Length > 0 ? ParseVmlLength(parts[index]) : fallback;
        return (At(0, 7.2), At(1, 3.6), At(2, 7.2), At(3, 3.6));
    }

    /// <summary>解析带单位的长度（如 72pt、1.5in、0.5cm），无单位按 pt 处理。</summary>
    private static double ParseVmlLength(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return 0;
        string s = raw.Trim();
        int i = 0;
        while (i < s.Length && (char.IsDigit(s[i]) || s[i] is '.' or '-' or '+')) i++;
        if (i == 0) return 0;
        if (!double.TryParse(s[..i], NumberStyles.Float, Inv, out double value)) return 0;
        return ParseVmlUnit(s[i..].Trim(), value);
    }

    private static double EmuToPt(string? emu)
        => double.TryParse(emu, NumberStyles.Float, Inv, out double v) ? v / 12700.0 : 0;

    private static double ParseVmlStyleLength(string? style, string key)
    {
        string? value = ParseVmlStyleValue(style, key);
        return value is null ? 0 : ParseVmlLength(value);
    }

    private static string? ParseVmlStyleValue(string? style, string key)
    {
        if (string.IsNullOrWhiteSpace(style)) return null;
        foreach (string part in style.Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            int colon = part.IndexOf(':');
            if (colon < 0) continue;
            if (!string.Equals(part[..colon].Trim(), key, StringComparison.OrdinalIgnoreCase)) continue;
            return part[(colon + 1)..].Trim();
        }
        return null;
    }

    private static double ParseVmlUnit(string raw, double value)
    {
        string unit = new string(raw.Where(char.IsLetter).ToArray()).ToLowerInvariant();
        return unit switch
        {
            "in" => value * 72.0,
            "cm" => value * 72.0 / 2.54,
            "mm" => value * 72.0 / 25.4,
            "px" => value * 0.75,
            "pc" => value * 12.0,
            _ => value, // pt 或无单位
        };
    }

    private static TableNode ParseTable(XElement tbl, ParseContext ctx)
    {
        var props = new TableProperties();
        var tblPr = tbl.Element(W + "tblPr");
        if (tblPr is not null)
        {
            props.StyleId = Attr(tblPr.Element(W + "tblStyle"), "val");
            props.Width = TwipsToPt(Attr(tblPr.Element(W + "tblW"), "w"));
            props.LeftIndent = TwipsToPt(Attr(tblPr.Element(W + "tblInd"), "w"));
            if (tblPr.Element(W + "tblBorders") is { } borders)
                ApplyBorders(props.Borders, borders);
            if (tblPr.Element(W + "tblCellMar") is { } mar)
            {
                if (Attr(mar.Element(W + "left"), "w") is { } l) props.CellMarginLeft = TwipsToPt(l);
                if (Attr(mar.Element(W + "right"), "w") is { } rr) props.CellMarginRight = TwipsToPt(rr);
                if (Attr(mar.Element(W + "top"), "w") is { } t) props.CellMarginTop = TwipsToPt(t);
                if (Attr(mar.Element(W + "bottom"), "w") is { } b) props.CellMarginBottom = TwipsToPt(b);
            }
        }

        var grid = tbl.Element(W + "tblGrid");
        if (grid is not null)
            props.ColumnWidths = grid.Elements(W + "gridCol")
                .Select(c => TwipsToPt(Attr(c, "w")))
                .ToArray();

        var rows = new List<TableRowNode>();
        foreach (var tr in tbl.Elements(W + "tr"))
        {
            var row = new TableRowNode();
            if (tr.Element(W + "trPr") is { } trPr)
            {
                row.IsHeader = DocxParser.ReadOnOff(trPr.Element(W + "tblHeader"));
                row.CantSplit = DocxParser.ReadOnOff(trPr.Element(W + "cantSplit"));
                if (trPr.Element(W + "trHeight") is { } h)
                {
                    row.Height = TwipsToPt(Attr(h, "val"));
                    row.HeightExact = Attr(h, "hRule") == "exact";
                }
            }
            foreach (var tc in tr.Elements(W + "tc"))
                row.Cells.Add(ParseTableCell(tc, ctx));
            rows.Add(row);
        }
        return new TableNode(props, rows);
    }

    private static TableCellNode ParseTableCell(XElement tc, ParseContext ctx)
    {
        var cell = new TableCellNode();
        var tcPr = tc.Element(W + "tcPr");
        if (tcPr is not null)
        {
            if (Attr(tcPr.Element(W + "gridSpan"), "val") is { } span &&
                int.TryParse(span, NumberStyles.Integer, Inv, out int s) && s > 0)
                cell.GridSpan = s;
            var vMerge = tcPr.Element(W + "vMerge");
            if (vMerge is not null && Attr(vMerge, "val") != "restart")
                cell.IsVMergeContinue = true;
            // w:vAlign 决定内容在行高内的垂直位置（WPS 对 center 单元格在行高内垂直居中，缺省 top）
            string? vAlign = Attr(tcPr.Element(W + "vAlign"), "val");
            if (vAlign is not null)
            {
                cell.VerticalAlign = vAlign.ToLowerInvariant() switch
                {
                    "center" => TableCellVerticalAlign.Center,
                    "bottom" => TableCellVerticalAlign.Bottom,
                    _ => TableCellVerticalAlign.Top,
                };
            }
            if (tcPr.Element(W + "tcW") is { } tcW &&
                double.TryParse(Attr(tcW, "w"), NumberStyles.Float, Inv, out double w))
                cell.Width = w / 20.0;
            if (tcPr.Element(W + "shd") is { } shd)
                cell.Shading = ParseHexColor(Attr(shd, "fill"));
            if (tcPr.Element(W + "tcBorders") is { } borders)
            {
                cell.Borders = new TableBorders();
                ApplyBorders(cell.Borders, borders);
            }
            if (tcPr.Element(W + "tcMar") is { } mar)
            {
                if (Attr(mar.Element(W + "left"), "w") is { } l) cell.MarginLeft = TwipsToPt(l);
                if (Attr(mar.Element(W + "right"), "w") is { } rr) cell.MarginRight = TwipsToPt(rr);
                if (Attr(mar.Element(W + "top"), "w") is { } t) cell.MarginTop = TwipsToPt(t);
                if (Attr(mar.Element(W + "bottom"), "w") is { } b) cell.MarginBottom = TwipsToPt(b);
            }
        }
        cell.Blocks = ParseBlocks(tc, ctx);
        return cell;
    }

    private static void ApplyBorders(TableBorders target, XElement borders)
    {
        // 未出现的边保持 null：单元格未声明的边必须回落表级边框，不能用「无边框」覆盖。
        if (borders.Element(W + "top") is { } top) target.Top = ParseBorder(top);
        if (borders.Element(W + "bottom") is { } bottom) target.Bottom = ParseBorder(bottom);
        if (borders.Element(W + "left") is { } left) target.Left = ParseBorder(left);
        if (borders.Element(W + "right") is { } right) target.Right = ParseBorder(right);
        if (borders.Element(W + "insideH") is { } insideH) target.InsideH = ParseBorder(insideH);
        if (borders.Element(W + "insideV") is { } insideV) target.InsideV = ParseBorder(insideV);
    }

    private static BorderInfo ParseBorder(XElement element)
    {
        string val = Attr(element, "val") ?? "single";
        if (val == "none" || val == "nil") return new BorderInfo(false, PdfColor.Black, 0.5);
        double width = double.TryParse(Attr(element, "sz"), NumberStyles.Float, Inv, out double sz)
            ? Math.Max(0.25, sz / 8.0) : 0.5;
        var color = ParseHexColor(Attr(element, "color")) ?? PdfColor.Black;
        return new BorderInfo(true, color, width);
    }
}

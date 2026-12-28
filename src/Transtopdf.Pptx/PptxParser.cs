using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Transtopdf.Core;

namespace Transtopdf.Pptx;

/// <summary>
/// PPTX 包解析入口：先做 ZIP 安全校验，再通过 OpenXmlPart 关系读取各部件，
/// 产出与几何无关的演示文稿 IR（2.1 范围：sldSz、幻灯片顺序、背景、p:sp/p:pic/p:cxnSp、基础文本）。
/// 主题色在本阶段按内置 Office 默认主题近似并告警；主题/版式/母版继承在 2.2 实现。
/// </summary>
internal static class PptxParser
{
    internal static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    internal static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    internal static readonly XNamespace DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    private const double EmuPerPoint = 12700.0;
    private const double DefaultWidthPt = 720;
    private const double DefaultHeightPt = 540;
    private const double DefaultInsetLrEmu = 91440;
    private const double DefaultInsetTbEmu = 45720;
    private const double DefaultLineWidthEmu = 9525; // 0.75 pt

    /// <summary>主题色表：2.1 未解析 theme1.xml，先按 Office 默认主题取值（2.2 接入真实主题）。</summary>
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
        // 映射色（tx1/bg1/tx2/bg2）在未解析 master clrMap 前按默认映射指向 dk1/lt1/dk2/lt2
        ["tx1"] = new(0x00, 0x00, 0x00),
        ["bg1"] = new(0xFF, 0xFF, 0xFF),
        ["tx2"] = new(0x44, 0x54, 0x6A),
        ["bg2"] = new(0xE7, 0xE6, 0xE6),
    };

    private static readonly Dictionary<string, PdfColor> PresetColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["black"] = new(0x00, 0x00, 0x00),
        ["white"] = new(0xFF, 0xFF, 0xFF),
        ["red"] = new(0xFF, 0x00, 0x00),
        ["green"] = new(0x00, 0x80, 0x00),
        ["blue"] = new(0x00, 0x00, 0xFF),
        ["yellow"] = new(0xFF, 0xFF, 0x00),
        ["orange"] = new(0xFF, 0xA5, 0x00),
        ["purple"] = new(0x80, 0x00, 0x80),
        ["cyan"] = new(0x00, 0xFF, 0xFF),
        ["magenta"] = new(0xFF, 0x00, 0xFF),
        ["gray"] = new(0x80, 0x80, 0x80),
        ["grey"] = new(0x80, 0x80, 0x80),
        ["silver"] = new(0xC0, 0xC0, 0xC0),
        ["darkBlue"] = new(0x00, 0x00, 0x8B),
        ["darkRed"] = new(0x8B, 0x00, 0x00),
        ["darkGreen"] = new(0x00, 0x64, 0x00),
    };

    public static PresentationModel Parse(Stream pptx, ConversionOptions options, WarningSink warnings)
    {
        if (pptx is null) throw new ArgumentNullException(nameof(pptx));
        if (options is null) throw new ArgumentNullException(nameof(options));

        byte[] packageBytes = ReadBounded(pptx, options);
        ValidateZip(packageBytes, options);

        using var ms = new MemoryStream(packageBytes, writable: false);
        using var package = PresentationDocument.Open(ms, false);
        var presentationPart = package.PresentationPart
            ?? throw new ConversionException("PPTX 缺少演示文稿部件 ppt/presentation.xml。");
        var presRoot = LoadPart(presentationPart)?.Root;
        if (presRoot is null || presRoot.Name != P + "presentation")
            throw new ConversionException("PPTX 演示文稿部件为空或格式无效。");

        double width = DefaultWidthPt;
        double height = DefaultHeightPt;
        var sldSz = presRoot.Element(P + "sldSz");
        if (sldSz is not null)
        {
            double cx = AttrDouble(sldSz, "cx");
            double cy = AttrDouble(sldSz, "cy");
            if (cx > 0 && cy > 0)
            {
                width = cx / EmuPerPoint;
                height = cy / EmuPerPoint;
            }
            else
            {
                warnings.Add("PPTX 幻灯片尺寸（p:sldSz）无效，已按 10×7.5 英寸页面处理。");
            }
        }

        var model = new PresentationModel { Width = width, Height = height };
        var slideIdList = presRoot.Element(P + "sldIdLst");
        if (slideIdList is not null)
        {
            foreach (var sldId in slideIdList.Elements(P + "sldId"))
            {
                string? rId = Attr(sldId, R + "id");
                if (string.IsNullOrEmpty(rId))
                {
                    warnings.Add("幻灯片引用缺少 r:id，已跳过。");
                    continue;
                }

                SlidePart? slidePart = null;
                try
                {
                    slidePart = presentationPart.GetPartById(rId) as SlidePart;
                }
                catch (Exception ex) when (ex is ArgumentOutOfRangeException or KeyNotFoundException or InvalidOperationException)
                {
                    slidePart = null;
                }

                if (slidePart is null)
                {
                    warnings.Add($"无法解析幻灯片关系（r:id={rId}），已跳过。");
                    continue;
                }

                var slide = ParseSlide(slidePart, options, warnings);
                if (slide is not null)
                    model.Slides.Add(slide);
            }
        }

        if (model.Slides.Count == 0)
            throw new ConversionException("PPTX 不包含可导出的幻灯片。");
        return model;
    }

    private static SlideModel? ParseSlide(SlidePart part, ConversionOptions options, WarningSink warnings)
    {
        var root = LoadPart(part)?.Root;
        if (root is null || root.Name != P + "sld")
        {
            warnings.Add("幻灯片部件为空或格式无效，已跳过。");
            return null;
        }

        // 隐藏幻灯片按 PowerPoint 打印默认行为跳过
        if (Attr(root, "show") == "0")
        {
            warnings.Add("已跳过隐藏幻灯片（p:sld@show=\"0\"）。");
            return null;
        }

        var imageCache = new Dictionary<string, PdfImageSource?>(StringComparer.Ordinal);
        long maxImageBytes = Math.Max(1024, Math.Min(options.MaxUncompressedEntryBytes, options.MaxTotalUncompressedBytes));

        PdfImageSource? ResolveImage(string? rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            if (imageCache.TryGetValue(rId, out var cached)) return cached;
            PdfImageSource? result = null;
            try
            {
                foreach (var pair in part.Parts)
                {
                    if (pair.RelationshipId != rId) continue;
                    if (pair.OpenXmlPart is ImagePart imagePart)
                    {
                        using var stream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
                        result = PdfImageSource.TryCreate(ReadBounded(stream, maxImageBytes));
                    }
                    break;
                }
            }
            catch (ConversionException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new ConversionException("读取幻灯片图片失败。", ex);
            }
            imageCache[rId] = result;
            return result;
        }

        var cSld = root.Element(P + "cSld");
        var slide = new SlideModel
        {
            Name = Attr(cSld?.Element(P + "nvGrpSpPr")?.Element(P + "cNvPr"), "name") ?? "Slide",
            Background = ParseBackground(cSld?.Element(P + "bg"), ResolveImage, warnings),
        };

        var spTree = cSld?.Element(P + "spTree");
        if (spTree is null)
        {
            warnings.Add("幻灯片缺少 p:spTree，按空白幻灯片处理。");
            return slide;
        }

        foreach (var child in spTree.Elements())
        {
            if (child.Name == P + "sp")
            {
                var shape = ParseShape(child, warnings);
                if (shape is not null) slide.Shapes.Add(shape);
            }
            else if (child.Name == P + "pic")
            {
                var picture = ParsePicture(child, ResolveImage, options, warnings);
                if (picture is not null) slide.Shapes.Add(picture);
            }
            else if (child.Name == P + "cxnSp")
            {
                var connector = ParseConnector(child, warnings);
                if (connector is not null) slide.Shapes.Add(connector);
            }
            else if (child.Name == P + "grpSp")
            {
                warnings.Add("组合形状（p:grpSp）在 2.1 暂不支持（2.3 实现坐标变换），已跳过。");
            }
            else if (child.Name == P + "graphicFrame")
            {
                var placeholder = ParseGraphicFramePlaceholder(child, options, warnings);
                if (placeholder is not null) slide.Shapes.Add(placeholder);
            }
            // nvGrpSpPr / grpSpPr / extLst 等非图形节点忽略
        }

        return slide;
    }

    // ---------------- 背景 ----------------

    private static BackgroundModel? ParseBackground(XElement? bg, Func<string?, PdfImageSource?> resolveImage, WarningSink warnings)
    {
        if (bg is null) return null;

        var bgPr = bg.Element(P + "bgPr");
        if (bgPr is not null)
        {
            var solid = bgPr.Element(A + "solidFill");
            if (solid is not null)
            {
                var color = ParseSolidFill(solid, warnings);
                return color is null ? null : new BackgroundModel { SolidColor = color };
            }

            if (bgPr.Element(A + "noFill") is not null) return null;

            var grad = bgPr.Element(A + "gradFill");
            if (grad is not null)
            {
                var color = ParseGradientFirstStop(grad, warnings);
                return color is null ? null : new BackgroundModel { SolidColor = color };
            }

            var blip = bgPr.Element(A + "blipFill");
            if (blip is not null)
            {
                var image = resolveImage(Attr(blip.Element(A + "blip"), R + "embed"));
                if (image is not null) return new BackgroundModel { Image = image };
                warnings.Add("幻灯片背景图片无法嵌入（格式不支持或缺少关系），已忽略背景。");
                return null;
            }
        }

        var bgRef = bg.Element(P + "bgRef");
        if (bgRef is not null)
        {
            var color = ParseColor(bgRef.Elements().FirstOrDefault(), warnings);
            warnings.Add("背景样式引用（p:bgRef）在 2.1 按引用色近似，未读取主题填充样式。");
            return color is null ? null : new BackgroundModel { SolidColor = color };
        }

        return null;
    }

    // ---------------- 形状 ----------------

    private static ShapeNode? ParseShape(XElement sp, WarningSink warnings)
    {
        string name = Attr(sp.Element(P + "nvSpPr")?.Element(P + "cNvPr"), "name") ?? "Shape";
        var spPr = sp.Element(P + "spPr");
        var xfrm = spPr?.Element(A + "xfrm");
        if (spPr is null || xfrm is null)
        {
            warnings.Add("形状缺少 a:xfrm（占位符版式继承在 2.2 实现），已跳过。");
            return null;
        }
        if (!TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV))
        {
            warnings.Add("形状变换（a:xfrm）缺少有效偏移或尺寸，已跳过。");
            return null;
        }

        var prstGeom = spPr.Element(A + "prstGeom");
        var custGeom = spPr.Element(A + "custGeom");
        PresetGeometryKind kind;
        string? presetName = null;
        if (prstGeom is not null)
        {
            presetName = Attr(prstGeom, "prst") ?? "";
            kind = presetName switch
            {
                "rect" => PresetGeometryKind.Rectangle,
                "roundRect" => PresetGeometryKind.RoundRectangle,
                "ellipse" => PresetGeometryKind.Ellipse,
                "line" => PresetGeometryKind.Line,
                _ => PresetGeometryKind.Other,
            };
        }
        else if (custGeom is not null)
        {
            presetName = "custom";
            kind = PresetGeometryKind.Other;
        }
        else
        {
            warnings.Add("形状缺少几何定义（prstGeom/custGeom），已跳过。");
            return null;
        }

        // 直线几何允许单轴尺寸为 0（水平/垂直线），其余几何要求宽高为正
        if (kind == PresetGeometryKind.Line ? w <= 0 && h <= 0 : w <= 0 || h <= 0)
        {
            warnings.Add("形状尺寸无效（宽或高不为正），已跳过。");
            return null;
        }

        var fill = ParseFill(spPr, warnings);
        LineModel? line = null;
        var ln = spPr.Element(A + "ln");
        if (ln is not null)
            line = ParseLine(ln, warnings);
        else if (kind == PresetGeometryKind.Line)
            line = new LineModel(PdfColor.Black, DefaultLineWidthEmu / EmuPerPoint);

        TextBodyModel? text = null;
        var txBody = sp.Element(P + "txBody");
        if (txBody is not null)
            text = ParseTextBody(txBody, warnings);

        return new AutoShapeNode
        {
            Name = name,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            RotationDegrees = rot,
            FlipH = flipH,
            FlipV = flipV,
            Geometry = kind,
            PresetName = presetName,
            Fill = fill,
            Line = line,
            Text = text,
        };
    }

    private static ShapeNode? ParsePicture(XElement pic, Func<string?, PdfImageSource?> resolveImage,
        ConversionOptions options, WarningSink warnings)
    {
        string name = Attr(pic.Element(P + "nvPicPr")?.Element(P + "cNvPr"), "name") ?? "Picture";
        var spPr = pic.Element(P + "spPr");
        var xfrm = spPr?.Element(A + "xfrm");
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV))
        {
            warnings.Add("图片缺少有效的 a:xfrm，已跳过。");
            return null;
        }
        if (w <= 0 || h <= 0)
        {
            warnings.Add("图片尺寸无效（宽或高不为正），已跳过。");
            return null;
        }

        var blipFill = pic.Element(P + "blipFill");
        string? embedId = Attr(blipFill?.Element(A + "blip"), R + "embed");
        if (string.IsNullOrEmpty(embedId))
        {
            warnings.Add("幻灯片图片缺少内嵌关系（a:blip@r:embed），已跳过。");
            return null;
        }

        ImageCrop? crop = null;
        var srcRect = blipFill?.Element(A + "srcRect");
        if (srcRect is not null)
        {
            // a:srcRect 四边为千分比百分数（100000 = 100%）
            double l = AttrDouble(srcRect, "l") / 100000.0;
            double t = AttrDouble(srcRect, "t") / 100000.0;
            double r = AttrDouble(srcRect, "r") / 100000.0;
            double b = AttrDouble(srcRect, "b") / 100000.0;
            var candidate = new ImageCrop(l, t, r, b);
            if (candidate.IsEmpty)
            {
                // 无需裁剪
            }
            else if (l < 0 || t < 0 || r < 0 || b < 0)
            {
                warnings.Add("图片裁剪包含负值（向外扩展），2.1 暂不支持，已忽略裁剪。");
            }
            else if (candidate.IsValid)
            {
                crop = candidate;
            }
            else
            {
                warnings.Add("图片裁剪区域无效，已忽略裁剪。");
            }
        }

        var image = resolveImage(embedId);
        if (image is not null)
        {
            return new PictureNode
            {
                Name = name,
                X = x, Y = y, Width = w, Height = h,
                RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
                Image = image,
                Crop = crop,
            };
        }

        return HandleUnsupported("picture", name, x, y, w, h, rot, flipH, flipV, options, warnings);
    }

    private static ShapeNode? ParseConnector(XElement cxn, WarningSink warnings)
    {
        string name = Attr(cxn.Element(P + "nvCxnSpPr")?.Element(P + "cNvPr"), "name") ?? "Connector";
        var spPr = cxn.Element(P + "spPr");
        var xfrm = spPr?.Element(A + "xfrm");
        if (spPr is null || xfrm is null || !TryReadTransform(xfrm, out double x, out double y,
                out double w, out double h, out double rot, out bool flipH, out bool flipV))
        {
            warnings.Add("连接符缺少有效的 a:xfrm，已跳过。");
            return null;
        }
        if (w <= 0 && h <= 0)
        {
            warnings.Add("连接符尺寸无效，已跳过。");
            return null;
        }

        var ln = spPr.Element(A + "ln");
        LineModel? line = ln is null
            ? new LineModel(PdfColor.Black, DefaultLineWidthEmu / EmuPerPoint)
            : ParseLine(ln, warnings);
        if (line is null)
            return null; // a:ln 显式 noFill，按无描边处理（但仍需告知？直接跳过即可）

        return new ConnectorNode
        {
            Name = name,
            X = x, Y = y, Width = w, Height = h,
            RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
            Line = line,
        };
    }

    private static ShapeNode? ParseGraphicFramePlaceholder(XElement frame, ConversionOptions options, WarningSink warnings)
    {
        string name = Attr(frame.Element(P + "nvGraphicFramePr")?.Element(P + "cNvPr"), "name") ?? "GraphicFrame";
        string kind;
        if (frame.Descendants(A + "tbl").Any()) kind = "table";
        else if (frame.Descendants(C + "chart").Any()) kind = "chart";
        else if (frame.Descendants(DGM + "relIds").Any() || frame.Descendants().Any(e => e.Name.Namespace == DGM)) kind = "smartArt";
        else if (frame.Descendants(P + "oleObj").Any()) kind = "ole";
        else kind = "graphicFrame";

        if (kind == "table")
        {
            warnings.Add("表格（a:tbl）在 2.1 暂不支持（2.3 实现），已跳过。");
            return null;
        }

        var xfrm = frame.Element(P + "xfrm");
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV) || w <= 0 || h <= 0)
        {
            return HandleUnsupported(kind, name, 0, 0, 0, 0, 0, false, false, options, warnings);
        }
        return HandleUnsupported(kind, name, x, y, w, h, rot, flipH, flipV, options, warnings);
    }

    private static ShapeNode? HandleUnsupported(string kind, string name, double x, double y, double w, double h,
        double rot, bool flipH, bool flipV, ConversionOptions options, WarningSink warnings)
    {
        switch (options.ImageFallback)
        {
            case ImageFallbackPolicy.Throw:
                throw new ConversionException($"幻灯片包含暂不支持的对象类型：{kind}。");
            case ImageFallbackPolicy.SkipWithWarning:
                warnings.Add($"已跳过暂不支持的对象：{kind}。");
                return null;
            default:
                warnings.Add($"已以占位框替代暂不支持的对象：{kind}。");
                return new PlaceholderNode
                {
                    Kind = kind,
                    Name = name,
                    X = x, Y = y, Width = w, Height = h,
                    RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
                };
        }
    }

    private static bool TryReadTransform(XElement xfrm, out double x, out double y, out double w, out double h,
        out double rotation, out bool flipH, out bool flipV)
    {
        var off = xfrm.Element(A + "off");
        var ext = xfrm.Element(A + "ext");
        x = EmuToPt(AttrDouble(off, "x"));
        y = EmuToPt(AttrDouble(off, "y"));
        w = EmuToPt(AttrDouble(ext, "cx"));
        h = EmuToPt(AttrDouble(ext, "cy"));
        rotation = AttrDouble(xfrm, "rot") / 60000.0; // 1/60000 度，正值为顺时针
        flipH = Attr(xfrm, "flipH") is "1" or "true";
        flipV = Attr(xfrm, "flipV") is "1" or "true";
        return off is not null && ext is not null && w >= 0 && h >= 0;
    }

    // ---------------- 填充、线条与颜色 ----------------

    private static FillModel ParseFill(XElement spPr, WarningSink warnings)
    {
        var solid = spPr.Element(A + "solidFill");
        if (solid is not null)
        {
            var color = ParseSolidFill(solid, warnings);
            return color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
        }
        if (spPr.Element(A + "noFill") is not null) return FillModel.None;
        var grad = spPr.Element(A + "gradFill");
        if (grad is not null)
        {
            var color = ParseGradientFirstStop(grad, warnings);
            return color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
        }
        if (spPr.Element(A + "blipFill") is not null)
        {
            warnings.Add("形状图片填充（blipFill）在 2.1 暂不支持，已忽略填充。");
            return FillModel.None;
        }
        if (spPr.Element(A + "pattFill") is not null)
        {
            warnings.Add("图案填充（pattFill）在 2.1 暂不支持，已忽略填充。");
            return FillModel.None;
        }
        return FillModel.None;
    }

    private static PdfColor? ParseGradientFirstStop(XElement gradFill, WarningSink warnings)
    {
        var stop = gradFill.Element(A + "gsLst")?.Elements(A + "gs").FirstOrDefault();
        var color = ParseColor(stop?.Elements().FirstOrDefault(), warnings);
        if (color is not null)
            warnings.Add("渐变填充（gradFill）在 2.1 按首个色标纯色近似（2.3 实现完整渐变）。");
        return color;
    }

    private static LineModel? ParseLine(XElement ln, WarningSink warnings)
    {
        if (ln.Element(A + "noFill") is not null) return null;
        double widthEmu = AttrDouble(ln, "w", DefaultLineWidthEmu);
        if (widthEmu <= 0) widthEmu = DefaultLineWidthEmu;
        double width = widthEmu / EmuPerPoint;

        PdfColor? color = null;
        var solid = ln.Element(A + "solidFill");
        if (solid is not null)
            color = ParseSolidFill(solid, warnings);
        var grad = ln.Element(A + "gradFill");
        if (color is null && grad is not null)
            color = ParseGradientFirstStop(grad, warnings);
        return new LineModel(color ?? PdfColor.Black, width);
    }

    private static PdfColor? ParseSolidFill(XElement solidFill, WarningSink warnings)
        => ParseColor(solidFill.Elements().FirstOrDefault(), warnings);

    /// <summary>解析颜色元素（srgbClr / schemeClr / sysClr / prstClr）并忽略透明与明暗变换（告警一次）。</summary>
    private static PdfColor? ParseColor(XElement? colorElement, WarningSink warnings)
    {
        if (colorElement is null) return null;

        if (colorElement.Name == A + "alpha" || colorElement.Element(A + "alpha") is not null ||
            colorElement.Element(A + "alphaMod") is not null)
        {
            warnings.Add("颜色透明度（a:alpha）在 2.1 暂不支持，按不透明绘制。");
        }

        if (colorElement.Name == A + "srgbClr")
        {
            return ParseHexColor(Attr(colorElement, "val"));
        }
        if (colorElement.Name == A + "schemeClr")
        {
            string val = Attr(colorElement, "val") ?? "";
            if (colorElement.Elements().Any(e => e.Name == A + "tint" || e.Name == A + "shade" ||
                e.Name == A + "lumMod" || e.Name == A + "lumOff" || e.Name == A + "satMod" || e.Name == A + "satOff"))
            {
                warnings.Add("主题颜色的明暗/饱和度变换在 2.1 暂不支持，按基色绘制。");
            }
            warnings.Add("主题颜色（schemeClr）在 2.1 按内置 Office 默认主题近似（2.2 读取真实主题）。");
            if (DefaultSchemeColors.TryGetValue(val, out var scheme)) return scheme;
            warnings.Add($"未知主题色 {val}，已按黑色绘制。");
            return PdfColor.Black;
        }
        if (colorElement.Name == A + "sysClr")
        {
            return ParseHexColor(Attr(colorElement, "lastClr")) ?? PdfColor.Black;
        }
        if (colorElement.Name == A + "prstClr")
        {
            string val = Attr(colorElement, "val") ?? "";
            if (PresetColors.TryGetValue(val, out var preset)) return preset;
            warnings.Add($"未知预设颜色 {val}，已忽略。");
            return null;
        }
        if (colorElement.Name == A + "scrgbClr" || colorElement.Name == A + "hslClr")
        {
            warnings.Add("颜色空间 scrgbClr/hslClr 在 2.1 暂不支持，已忽略。");
            return null;
        }
        return null;
    }

    private static PdfColor? ParseHexColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex)) return null;
        string s = hex.Trim();
        if (s.Length != 6) return null;
        if (!byte.TryParse(s.AsSpan(0, 2), NumberStyles.HexNumber, Inv, out byte r) ||
            !byte.TryParse(s.AsSpan(2, 2), NumberStyles.HexNumber, Inv, out byte g) ||
            !byte.TryParse(s.AsSpan(4, 2), NumberStyles.HexNumber, Inv, out byte b))
        {
            return null;
        }
        return new PdfColor(r, g, b);
    }

    // ---------------- 文本 ----------------

    private static TextBodyModel ParseTextBody(XElement txBody, WarningSink warnings)
    {
        var bodyPr = txBody.Element(A + "bodyPr");
        double lIns = EmuToPt(AttrDouble(bodyPr, "lIns", DefaultInsetLrEmu));
        double rIns = EmuToPt(AttrDouble(bodyPr, "rIns", DefaultInsetLrEmu));
        double tIns = EmuToPt(AttrDouble(bodyPr, "tIns", DefaultInsetTbEmu));
        double bIns = EmuToPt(AttrDouble(bodyPr, "bIns", DefaultInsetTbEmu));
        if (lIns < 0) lIns = 0;
        if (rIns < 0) rIns = 0;
        if (tIns < 0) tIns = 0;
        if (bIns < 0) bIns = 0;

        var anchor = Attr(bodyPr, "anchor") switch
        {
            "ctr" => TextAnchor.Middle,
            "b" => TextAnchor.Bottom,
            _ => TextAnchor.Top,
        };
        bool wrap = Attr(bodyPr, "wrap") != "none";

        if (bodyPr?.Element(A + "normAutofit") is not null || bodyPr?.Element(A + "spAutoFit") is not null)
            warnings.Add("文本自动调整（normAutofit/spAutoFit）在 2.1 暂不支持，按原始字号排版。");
        if (Attr(bodyPr, "vert") is { Length: > 0 } vert && vert != "horz")
            warnings.Add("竖排文本（bodyPr@vert）在 2.1 暂不支持，按横排绘制。");

        var body = new TextBodyModel
        {
            LeftInset = lIns,
            TopInset = tIns,
            RightInset = rIns,
            BottomInset = bIns,
            Anchor = anchor,
            Wrap = wrap,
        };

        foreach (var p in txBody.Elements(A + "p"))
            body.Paragraphs.Add(ParseParagraph(p, warnings));

        if (body.Paragraphs.Count == 0)
            body.Paragraphs.Add(new TextParagraph());

        return body;
    }

    private static TextParagraph ParseParagraph(XElement p, WarningSink warnings)
    {
        var pPr = p.Element(A + "pPr");
        var align = Attr(pPr, "algn") switch
        {
            "ctr" => TextAlign.Center,
            "r" => TextAlign.Right,
            "just" or "dist" or "justLow" or "thaiDist" => TextAlign.Justify,
            _ => TextAlign.Left,
        };
        double marginLeft = EmuToPt(AttrDouble(pPr, "marL"));
        double indent = EmuToPt(AttrDouble(pPr, "indent"));

        double lineSpacingMultiplier = 1.0;
        double? lineSpacingExact = null;
        var lnSpc = pPr?.Element(A + "lnSpc");
        if (lnSpc?.Element(A + "spcPct") is { } pct)
        {
            double v = AttrDouble(pct, "val", 100000);
            if (v > 0) lineSpacingMultiplier = v / 100000.0;
        }
        else if (lnSpc?.Element(A + "spcPts") is { } pts)
        {
            double v = AttrDouble(pts, "val");
            if (v > 0) lineSpacingExact = v / 100.0;
        }

        double spaceBefore = ParseSpacing(pPr?.Element(A + "spcBef"), warnings);
        double spaceAfter = ParseSpacing(pPr?.Element(A + "spcAft"), warnings);

        var defaultStyle = ParseRunStyle(p.Element(A + "endParaRPr"), null, warnings);
        var paragraph = new TextParagraph
        {
            Align = align,
            MarginLeft = Math.Max(0, marginLeft),
            Indent = indent,
            SpaceBefore = spaceBefore,
            SpaceAfter = spaceAfter,
            LineSpacingMultiplier = lineSpacingMultiplier <= 0 ? 1.0 : lineSpacingMultiplier,
            LineSpacingExact = lineSpacingExact,
            DefaultStyle = defaultStyle,
        };

        foreach (var child in p.Elements())
        {
            if (child.Name == A + "r" || child.Name == A + "fld")
            {
                string text = string.Concat(child.Elements(A + "t").Select(t => t.Value));
                if (text.Length == 0) continue;
                var style = ParseRunStyle(child.Element(A + "rPr"), defaultStyle, warnings);
                paragraph.Inlines.Add(new TextRun(text, style));
            }
            else if (child.Name == A + "br")
            {
                paragraph.Inlines.Add(new LineBreakInline());
            }
        }
        return paragraph;
    }

    private static double ParseSpacing(XElement? spacing, WarningSink warnings)
    {
        if (spacing is null) return 0;
        if (spacing.Element(A + "spcPts") is { } pts)
        {
            double v = AttrDouble(pts, "val");
            return v > 0 ? v / 100.0 : 0;
        }
        if (spacing.Element(A + "spcPct") is not null)
        {
            warnings.Add("百分比段前/段后间距（spcPct）在 2.1 暂不支持，已按 0 处理。");
        }
        return 0;
    }

    private static TextStyle ParseRunStyle(XElement? rPr, TextStyle? fallback, WarningSink warnings)
    {
        var baseStyle = fallback ?? new TextStyle();
        if (rPr is null)
            return baseStyle;

        double sz = AttrDouble(rPr, "sz");
        double fontSize = sz > 0 ? sz / 100.0 : baseStyle.FontSize;
        bool bold = ParseOnOff(rPr, "b", baseStyle.Bold);
        bool italic = ParseOnOff(rPr, "i", baseStyle.Italic);
        string? u = Attr(rPr, "u");
        bool underline = u is null ? baseStyle.Underline : u != "none";
        string? strike = Attr(rPr, "strike");
        bool strikeThrough = strike is null ? baseStyle.Strike : strike != "noStrike";
        double baseline = AttrDouble(rPr, "baseline") / 100000.0;

        PdfColor? color = null;
        var solid = rPr.Element(A + "solidFill");
        if (solid is not null)
            color = ParseSolidFill(solid, warnings);

        string? latinFont = ParseTypeface(rPr.Element(A + "latin"), warnings);
        string? eaFont = ParseTypeface(rPr.Element(A + "ea"), warnings);
        if (rPr.Element(A + "noFill") is not null)
            warnings.Add("文字无填充（a:noFill）在 2.1 按黑色绘制。");

        return new TextStyle
        {
            LatinFont = latinFont ?? baseStyle.LatinFont,
            EastAsianFont = eaFont ?? baseStyle.EastAsianFont,
            FontSize = fontSize,
            Bold = bold,
            Italic = italic,
            Underline = underline,
            Strike = strikeThrough,
            Color = color ?? baseStyle.Color,
            BaselineFraction = Math.Abs(baseline) > 1e-6 ? baseline : baseStyle.BaselineFraction,
        };
    }

    private static bool ParseOnOff(XElement rPr, string attribute, bool fallback)
    {
        string? value = Attr(rPr, attribute);
        if (value is null) return fallback;
        return value is "1" or "true" or "on";
    }

    private static string? ParseTypeface(XElement? fontElement, WarningSink warnings)
    {
        string? typeface = Attr(fontElement, "typeface");
        if (string.IsNullOrWhiteSpace(typeface)) return null;
        typeface = typeface.Trim();
        if (typeface.StartsWith('+'))
        {
            // +mj-lt / +mn-ea 等主题字体引用需 fontScheme，2.2 解析
            warnings.Add("主题字体引用（+mj-lt/+mn-lt 等）在 2.1 暂不支持，已回落默认字体（2.2 实现）。");
            return null;
        }
        return typeface;
    }

    // ---------------- 基础工具 ----------------

    private static double EmuToPt(double emu) => emu / EmuPerPoint;

    private static string? Attr(XElement? element, string name) => element?.Attribute(name)?.Value;

    private static string? Attr(XElement? element, XName name) => element?.Attribute(name)?.Value;

    private static double AttrDouble(XElement? element, string name, double fallback = 0)
    {
        string? raw = Attr(element, name);
        return double.TryParse(raw, NumberStyles.Float, Inv, out double value) ? value : fallback;
    }

    private static byte[] ReadBounded(Stream input, ConversionOptions options)
        => ReadBounded(input, Math.Max(1024, options.MaxTotalUncompressedBytes));

    private static byte[] ReadBounded(Stream input, long maxBytes)
    {
        using var ms = new MemoryStream();
        byte[] buffer = new byte[81920];
        long total = 0;
        int read;
        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
        {
            total += read;
            if (total > maxBytes)
                throw new ConversionException("PPTX 内容超过允许的最大体积上限。");
            ms.Write(buffer, 0, read);
        }
        return ms.ToArray();
    }

    private static void ValidateZip(byte[] data, ConversionOptions options)
    {
        try
        {
            using var archive = new ZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
            if (archive.Entries.Count > options.MaxZipEntries)
                throw new ConversionException("PPTX ZIP 条目数超过安全上限。");

            long totalUncompressed = 0;
            foreach (var entry in archive.Entries)
            {
                string name = entry.FullName.Replace('\\', '/');
                if (name.StartsWith("/", StringComparison.Ordinal) ||
                    name.Contains("..", StringComparison.Ordinal) ||
                    name.Contains(':'))
                    throw new ConversionException("PPTX ZIP 包含非法条目路径。");
                if (entry.Length > options.MaxUncompressedEntryBytes)
                    throw new ConversionException("PPTX ZIP 单条目解压大小超过安全上限。");
                totalUncompressed += entry.Length;
                if (totalUncompressed > options.MaxTotalUncompressedBytes)
                    throw new ConversionException("PPTX ZIP 总解压大小超过安全上限。");
            }
        }
        catch (InvalidDataException ex)
        {
            throw new ConversionException("PPTX 不是有效的 ZIP/OOXML 包。", ex);
        }
    }

    private static XDocument? LoadPart(OpenXmlPart? part)
    {
        if (part is null) return null;
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = 50_000_000,
        };
        using var reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader);
    }
}

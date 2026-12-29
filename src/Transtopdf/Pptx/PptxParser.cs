using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Transtopdf.Core;

namespace Transtopdf.Pptx;

/// <summary>
/// PPTX 包解析入口：先做 ZIP 安全校验，再通过 OpenXmlPart 关系读取各部件，
/// 产出与几何无关的演示文稿 IR（2.2：theme / master / layout 继承、项目符号、自动调整、超链接）。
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

    internal static readonly Dictionary<string, PdfColor> PresetColors = new(StringComparer.OrdinalIgnoreCase)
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

        var style = StyleContext.Create(part, warnings);
        var layoutPart = part.SlideLayoutPart;
        var masterPart = layoutPart?.SlideMasterPart;
        long maxImageBytes = Math.Max(1024, Math.Min(options.MaxUncompressedEntryBytes, options.MaxTotalUncompressedBytes));
        var imageCache = new Dictionary<string, PdfImageSource?>(StringComparer.Ordinal);

        PdfImageSource? ResolveImage(string? rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            if (imageCache.TryGetValue(rId, out var cached)) return cached;
            PdfImageSource? result = null;
            try
            {
                foreach (var openPart in new OpenXmlPart?[] { part, layoutPart, masterPart })
                {
                    if (openPart is null) continue;
                    foreach (var pair in openPart.Parts)
                    {
                        if (pair.RelationshipId != rId) continue;
                        if (pair.OpenXmlPart is ImagePart imagePart)
                        {
                            using var stream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
                            result = PdfImageSource.TryCreate(ReadBounded(stream, maxImageBytes));
                        }
                        break;
                    }
                    if (result is not null) break;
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

        string? ResolveHyperlink(string? rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            string? raw = part.HyperlinkRelationships.FirstOrDefault(h => h.Id == rId)?.Uri?.OriginalString;
            if (raw is null) return null;
            return LinkUriPolicy.TryNormalize(raw, out string normalized) ? normalized : null;
        }

        var cSld = root.Element(P + "cSld");
        var slide = new SlideModel
        {
            Name = Attr(cSld?.Element(P + "nvGrpSpPr")?.Element(P + "cNvPr"), "name") ?? "Slide",
            Background = style.ResolveBackground(cSld?.Element(P + "bg"), ResolveImage, warnings),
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
                var shape = ParseShape(child, style, ResolveHyperlink, warnings);
                if (shape is not null) slide.Shapes.Add(shape);
            }
            else if (child.Name == P + "pic")
            {
                var picture = ParsePicture(child, style, ResolveImage, ResolveHyperlink, options, warnings);
                if (picture is not null) slide.Shapes.Add(picture);
            }
            else if (child.Name == P + "cxnSp")
            {
                var connector = ParseConnector(child, style, ResolveHyperlink, warnings);
                if (connector is not null) slide.Shapes.Add(connector);
            }
            else if (child.Name == P + "grpSp")
            {
                var group = ParseGroup(child, style, ResolveImage, ResolveHyperlink, options, warnings);
                if (group is not null) slide.Shapes.Add(group);
            }
            else if (child.Name == P + "graphicFrame")
            {
                var frame = ParseGraphicFrame(child, style, ResolveHyperlink, options, warnings);
                if (frame is not null) slide.Shapes.Add(frame);
            }
            // nvGrpSpPr / grpSpPr / extLst 等非图形节点忽略
        }

        return slide;
    }

    // ---------------- 形状 ----------------

    private static ShapeNode? ParseShape(XElement sp, StyleContext style,
        Func<string?, string?> resolveHyperlink, WarningSink warnings)
    {
        var (phType, phIdx) = StyleContext.ReadPlaceholder(sp);
        var placeholder = phIdx >= 0 ? style.FindPlaceholder(phType, phIdx) : null;
        var slideSpPr = sp.Element(P + "spPr");
        var phSpPr = placeholder?.Element(P + "spPr");
        var pStyle = sp.Element(P + "style");

        var xfrm = EffectiveXfrm(slideSpPr?.Element(A + "xfrm"), phSpPr?.Element(A + "xfrm"));
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV))
        {
            warnings.Add("形状缺少有效的 a:xfrm（含占位符继承），已跳过。");
            return null;
        }

        var prstGeom = slideSpPr?.Element(A + "prstGeom") ?? phSpPr?.Element(A + "prstGeom");
        var custGeom = slideSpPr?.Element(A + "custGeom") ?? phSpPr?.Element(A + "custGeom");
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

        var fill = ParseFill(slideSpPr, phSpPr, pStyle, style, warnings);
        LineModel? line = ParseLine(slideSpPr?.Element(A + "ln"), phSpPr?.Element(A + "ln"),
            pStyle?.Element(A + "lnRef"), style, warnings);
        if (line is null && kind == PresetGeometryKind.Line)
            line = new LineModel(PdfColor.Black, DefaultLineWidthEmu / EmuPerPoint);

        TextBodyModel? text = null;
        var txBody = sp.Element(P + "txBody");
        if (txBody is not null || placeholder?.Element(P + "txBody") is not null)
        {
            var phTxBody = placeholder?.Element(P + "txBody");
            var bodyPr = txBody?.Element(A + "bodyPr") ?? phTxBody?.Element(A + "bodyPr");
            var styleLists = new List<XElement?>();
            if (txBody?.Element(A + "lstStyle") is { } ownLst) styleLists.Add(ownLst);
            if (phTxBody?.Element(A + "lstStyle") is { } phLst) styleLists.Add(phLst);
            styleLists.Add(style.GetTextStyle(phType));
            var fontRef = pStyle?.Element(A + "fontRef");
            text = ParseTextBody(txBody ?? phTxBody, bodyPr, styleLists, phType, fontRef, style, resolveHyperlink, warnings);
        }

        string name = Attr(sp.Element(P + "nvSpPr")?.Element(P + "cNvPr"), "name") ?? "Shape";
        string? hyperlink = ResolveCnVHyperlink(sp.Element(P + "nvSpPr")?.Element(P + "cNvPr"), resolveHyperlink);

        return new AutoShapeNode
        {
            Name = name,
            X = x, Y = y, Width = w, Height = h,
            RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
            Hyperlink = hyperlink,
            Geometry = kind,
            PresetName = presetName,
            Fill = fill,
            Line = line,
            Text = text,
        };
    }

    private static XElement? EffectiveXfrm(XElement? slideXfrm, XElement? phXfrm)
    {
        if (slideXfrm is null) return phXfrm;
        if (phXfrm is null) return slideXfrm;
        var merged = new XElement(A + "xfrm");
        foreach (var attr in slideXfrm.Attributes()) merged.SetAttributeValue(attr.Name, attr.Value);
        var sOff = slideXfrm.Element(A + "off");
        var pOff = phXfrm.Element(A + "off");
        var sExt = slideXfrm.Element(A + "ext");
        var pExt = phXfrm.Element(A + "ext");
        merged.Add(new XElement(A + "off",
            new XAttribute("x", sOff?.Attribute("x")?.Value ?? pOff?.Attribute("x")?.Value ?? "0"),
            new XAttribute("y", sOff?.Attribute("y")?.Value ?? pOff?.Attribute("y")?.Value ?? "0")));
        merged.Add(new XElement(A + "ext",
            new XAttribute("cx", sExt?.Attribute("cx")?.Value ?? pExt?.Attribute("cx")?.Value ?? "0"),
            new XAttribute("cy", sExt?.Attribute("cy")?.Value ?? pExt?.Attribute("cy")?.Value ?? "0")));
        return merged;
    }

    private static ShapeNode? ParsePicture(XElement pic, StyleContext style,
        Func<string?, PdfImageSource?> resolveImage, Func<string?, string?> resolveHyperlink,
        ConversionOptions options, WarningSink warnings)
    {
        string name = Attr(pic.Element(P + "nvPicPr")?.Element(P + "cNvPr"), "name") ?? "Picture";
        string? hyperlink = ResolveCnVHyperlink(pic.Element(P + "nvPicPr")?.Element(P + "cNvPr"), resolveHyperlink);
        var (phType, phIdx) = StyleContext.ReadPlaceholder(pic);
        var placeholder = phIdx >= 0 ? style.FindPlaceholder(phType, phIdx) : null;
        var spPr = pic.Element(P + "spPr");
        var xfrm = EffectiveXfrm(spPr?.Element(A + "xfrm"), placeholder?.Element(P + "spPr")?.Element(A + "xfrm"));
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
                warnings.Add("图片裁剪包含负值（向外扩展），暂不支持，已忽略裁剪。");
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
                Hyperlink = hyperlink,
                Image = image,
                Crop = crop,
            };
        }

        return HandleUnsupported("picture", name, x, y, w, h, rot, flipH, flipV, hyperlink, options, warnings);
    }

    private static ShapeNode? ParseConnector(XElement cxn, StyleContext style,
        Func<string?, string?> resolveHyperlink, WarningSink warnings)
    {
        string name = Attr(cxn.Element(P + "nvCxnSpPr")?.Element(P + "cNvPr"), "name") ?? "Connector";
        string? hyperlink = ResolveCnVHyperlink(cxn.Element(P + "nvCxnSpPr")?.Element(P + "cNvPr"), resolveHyperlink);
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
            : ParseLine(ln, null, cxn.Element(P + "style")?.Element(A + "lnRef"), style, warnings);
        if (line is null)
            return null;

        return new ConnectorNode
        {
            Name = name,
            X = x, Y = y, Width = w, Height = h,
            RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
            Hyperlink = hyperlink,
            Line = line,
        };
    }

    private static ShapeNode? ParseGroup(XElement grpSp, StyleContext style,
        Func<string?, PdfImageSource?> resolveImage, Func<string?, string?> resolveHyperlink,
        ConversionOptions options, WarningSink warnings)
    {
        string name = Attr(grpSp.Element(P + "nvGrpSpPr")?.Element(P + "cNvPr"), "name") ?? "Group";
        string? hyperlink = ResolveCnVHyperlink(grpSp.Element(P + "nvGrpSpPr")?.Element(P + "cNvPr"), resolveHyperlink);
        var xfrm = grpSp.Element(P + "grpSpPr")?.Element(A + "xfrm");
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV))
        {
            warnings.Add("组合形状缺少有效的 a:xfrm，已跳过。");
            return null;
        }
        var chOff = xfrm.Element(A + "chOff");
        var chExt = xfrm.Element(A + "chExt");
        double chX = EmuToPt(AttrDouble(chOff, "x"));
        double chY = EmuToPt(AttrDouble(chOff, "y"));
        double chW = EmuToPt(AttrDouble(chExt, "cx"));
        double chH = EmuToPt(AttrDouble(chExt, "cy"));
        var group = new GroupNode
        {
            Name = name,
            X = x, Y = y, Width = w, Height = h,
            RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
            Hyperlink = hyperlink,
            ChildOffsetX = chX, ChildOffsetY = chY,
            ChildExtentWidth = chW, ChildExtentHeight = chH,
        };

        foreach (var child in grpSp.Elements())
        {
            ShapeNode? parsed = child.Name switch
            {
                _ when child.Name == P + "sp" => ParseShape(child, style, resolveHyperlink, warnings),
                _ when child.Name == P + "pic" => ParsePicture(child, style, resolveImage, resolveHyperlink, options, warnings),
                _ when child.Name == P + "cxnSp" => ParseConnector(child, style, resolveHyperlink, warnings),
                _ when child.Name == P + "grpSp" => ParseGroup(child, style, resolveImage, resolveHyperlink, options, warnings),
                _ when child.Name == P + "graphicFrame" => ParseGraphicFrame(child, style, resolveHyperlink, options, warnings),
                _ => null,
            };
            if (parsed is not null) group.Children.Add(parsed);
        }
        return group;
    }

    private static ShapeNode? ParseGraphicFrame(XElement frame, StyleContext style,
        Func<string?, string?> resolveHyperlink, ConversionOptions options, WarningSink warnings)
    {
        string name = Attr(frame.Element(P + "nvGraphicFramePr")?.Element(P + "cNvPr"), "name") ?? "GraphicFrame";
        string? hyperlink = ResolveCnVHyperlink(frame.Element(P + "nvGraphicFramePr")?.Element(P + "cNvPr"), resolveHyperlink);
        var tbl = frame.Descendants(A + "tbl").FirstOrDefault();
        if (tbl is not null)
            return ParseTable(frame, tbl, style, hyperlink, warnings);

        string kind;
        if (frame.Descendants(C + "chart").Any()) kind = "chart";
        else if (frame.Descendants(DGM + "relIds").Any() || frame.Descendants().Any(e => e.Name.Namespace == DGM)) kind = "smartArt";
        else if (frame.Descendants(P + "oleObj").Any()) kind = "ole";
        else kind = "graphicFrame";

        var xfrm = frame.Element(P + "xfrm");
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV) || w <= 0 || h <= 0)
        {
            return HandleUnsupported(kind, name, 0, 0, 0, 0, 0, false, false, hyperlink, options, warnings);
        }
        return HandleUnsupported(kind, name, x, y, w, h, rot, flipH, flipV, hyperlink, options, warnings);
    }

    private static TableNode? ParseTable(XElement frame, XElement tbl, StyleContext style,
        string? hyperlink, WarningSink warnings)
    {
        string name = Attr(frame.Element(P + "nvGraphicFramePr")?.Element(P + "cNvPr"), "name") ?? "Table";
        var xfrm = frame.Element(P + "xfrm");
        if (xfrm is null || !TryReadTransform(xfrm, out double x, out double y, out double w, out double h,
                out double rot, out bool flipH, out bool flipV) || w <= 0 || h <= 0)
        {
            warnings.Add("表格缺少有效的 a:xfrm，已跳过。");
            return null;
        }
        if (tbl.Descendants(A + "tableStyleId").Any())
            warnings.Add("表格样式引用（a:tableStyleId）暂未读取，按单元格直接格式绘制。");

        var table = new TableNode
        {
            Name = name,
            X = x, Y = y, Width = w, Height = h,
            RotationDegrees = rot, FlipH = flipH, FlipV = flipV,
            Hyperlink = hyperlink,
        };
        var tblPr = tbl.Element(A + "tblPr");
        var tableBorders = ParseTableBorders(tblPr, style, warnings);
        foreach (var col in tbl.Element(A + "tblGrid")?.Elements(A + "gridCol") ?? Enumerable.Empty<XElement>())
            table.Columns.Add(new TableColumn(Math.Max(0, EmuToPt(AttrDouble(col, "w")))));
        if (table.Columns.Count == 0)
        {
            warnings.Add("表格缺少列定义（a:tblGrid），已跳过。");
            return null;
        }

        var trElements = tbl.Elements(A + "tr").ToList();
        for (int ri = 0; ri < trElements.Count; ri++)
        {
            var tr = trElements[ri];
            var row = new TableRow { Height = Math.Max(0, EmuToPt(AttrDouble(tr, "h"))) };
            foreach (var tc in tr.Elements(A + "tc"))
            {
                row.Cells.Add(ParseTableCell(tc, table.Columns.Count, trElements.Count, tableBorders,
                    style, hyperlink, warnings));
            }
            table.Rows.Add(row);
        }
        return table;
    }

    private static TableBorders ParseTableBorders(XElement? pr, StyleContext style, WarningSink warnings)
        => new(
            ParseLine(pr?.Element(A + "lnL"), null, null, style, warnings),
            ParseLine(pr?.Element(A + "lnR"), null, null, style, warnings),
            ParseLine(pr?.Element(A + "lnT"), null, null, style, warnings),
            ParseLine(pr?.Element(A + "lnB"), null, null, style, warnings));

    private static TableCell ParseTableCell(XElement tc, int columnCount, int rowCount, TableBorders tableBorders,
        StyleContext style, string? hyperlink, WarningSink warnings)
    {
        var tcPr = tc.Element(A + "tcPr");
        int gridSpan = (int)Math.Clamp(AttrDouble(tc, "gridSpan", 1), 1, columnCount);
        int rowSpan = (int)Math.Clamp(AttrDouble(tc, "rowSpan", 1), 1, rowCount);
        bool hMerge = Attr(tc, "hMerge") is "1" or "true";
        bool vMerge = Attr(tc, "vMerge") is "1" or "true";
        var cellBorders = new TableBorders(
            ParseLine(tcPr?.Element(A + "lnL"), null, null, style, warnings) ?? tableBorders.Left,
            ParseLine(tcPr?.Element(A + "lnR"), null, null, style, warnings) ?? tableBorders.Right,
            ParseLine(tcPr?.Element(A + "lnT"), null, null, style, warnings) ?? tableBorders.Top,
            ParseLine(tcPr?.Element(A + "lnB"), null, null, style, warnings) ?? tableBorders.Bottom);

        TextBodyModel? text = null;
        var txBody = tc.Element(A + "txBody");
        if (txBody is not null)
        {
            var styleLists = new List<XElement?> { txBody.Element(A + "lstStyle"), style.GetTextStyle("other") };
            text = ParseTextBody(txBody, txBody.Element(A + "bodyPr"), styleLists, "other", null,
                style, _ => hyperlink, warnings);
        }
        var anchor = Attr(tcPr, "anchor") switch
        {
            "ctr" => TextAnchor.Middle,
            "b" => TextAnchor.Bottom,
            _ => TextAnchor.Top,
        };
        return new TableCell
        {
            ColumnSpan = gridSpan,
            RowSpan = rowSpan,
            IsMergedContinuation = hMerge || vMerge,
            Fill = ParseFill(tcPr, null, null, style, warnings),
            Borders = cellBorders,
            MarginLeft = EmuToPt(AttrDouble(tcPr, "marL", DefaultInsetLrEmu)),
            MarginRight = EmuToPt(AttrDouble(tcPr, "marR", DefaultInsetLrEmu)),
            MarginTop = EmuToPt(AttrDouble(tcPr, "marT", DefaultInsetTbEmu)),
            MarginBottom = EmuToPt(AttrDouble(tcPr, "marB", DefaultInsetTbEmu)),
            Anchor = anchor,
            Text = text,
        };
    }

    private static string? ResolveCnVHyperlink(XElement? cNvPr, Func<string?, string?> resolveHyperlink)
        => resolveHyperlink(Attr(cNvPr?.Element(A + "hlinkClick"), R + "id"));

    private static ShapeNode? HandleUnsupported(string kind, string name, double x, double y, double w, double h,
        double rot, bool flipH, bool flipV, string? hyperlink, ConversionOptions options, WarningSink warnings)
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
                    Hyperlink = hyperlink,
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

    private static bool TryExplicitFill(XElement? spPr, out FillModel? fill, StyleContext style, WarningSink warnings)
    {
        fill = null;
        if (spPr is null) return false;
        var solid = spPr.Element(A + "solidFill");
        if (solid is not null)
        {
            var color = style.ResolveColor(solid.Elements().FirstOrDefault(), warnings);
            fill = color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
            return true;
        }
        if (spPr.Element(A + "noFill") is not null) { fill = FillModel.None; return true; }
        var grad = spPr.Element(A + "gradFill");
        if (grad is not null)
        {
            var color = ParseGradientFirstStop(grad, style, warnings);
            fill = color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
            return true;
        }
        if (spPr.Element(A + "blipFill") is not null)
        {
            warnings.Add("形状图片填充（blipFill）暂不支持，已忽略填充。");
            fill = FillModel.None;
            return true;
        }
        if (spPr.Element(A + "pattFill") is not null)
        {
            warnings.Add("图案填充（pattFill）暂不支持，已忽略填充。");
            fill = FillModel.None;
            return true;
        }
        return false;
    }

    private static FillModel ParseFill(XElement? spPr, XElement? phSpPr, XElement? pStyle,
        StyleContext style, WarningSink warnings)
    {
        if (TryExplicitFill(spPr, out var fill, style, warnings)) return fill!;
        if (TryExplicitFill(phSpPr, out fill, style, warnings)) return fill!;

        var fillRef = pStyle?.Element(A + "fillRef");
        if (fillRef is null) return FillModel.None;
        if (Attr(fillRef, "idx") == "0") return FillModel.None;
        var (styleEl, refColor) = style.ResolveStyleReference(fillRef, style.Theme.FillStyles, warnings);
        var styleSolid = styleEl?.Element(A + "solidFill");
        if (styleSolid is not null)
        {
            var color = style.ResolveColor(styleSolid.Elements().FirstOrDefault(), warnings) ?? refColor;
            return color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
        }
        var styleGrad = styleEl?.Element(A + "gradFill");
        if (styleGrad is not null)
        {
            var color = refColor ?? ParseGradientFirstStop(styleGrad, style, warnings);
            return color is null ? FillModel.None : new FillModel.SolidFill(color.Value);
        }
        return refColor is null ? FillModel.None : new FillModel.SolidFill(refColor.Value);
    }

    private static PdfColor? ParseGradientFirstStop(XElement gradFill, StyleContext style, WarningSink warnings)
    {
        var stop = gradFill.Element(A + "gsLst")?.Elements(A + "gs").FirstOrDefault();
        var color = style.ResolveColor(stop?.Elements().FirstOrDefault(), warnings);
        if (color is not null)
            warnings.Add("渐变填充（gradFill）按首个色标纯色近似。");
        return color;
    }

    private static LineModel? ParseLine(XElement? ln, XElement? phLn, XElement? lnRef,
        StyleContext style, WarningSink warnings)
    {
        if (ln is not null)
        {
            if (ln.Element(A + "noFill") is not null) return null;
            double widthEmu = AttrDouble(ln, "w", DefaultLineWidthEmu);
            if (widthEmu <= 0) widthEmu = DefaultLineWidthEmu;
            PdfColor? color = null;
            var solid = ln.Element(A + "solidFill");
            if (solid is not null) color = style.ResolveColor(solid.Elements().FirstOrDefault(), warnings);
            if (color is null && ln.Element(A + "gradFill") is { } grad)
                color = ParseGradientFirstStop(grad, style, warnings);
            return new LineModel(color ?? PdfColor.Black, widthEmu / EmuPerPoint);
        }
        if (phLn is not null) return ParseLine(phLn, null, lnRef, style, warnings);

        if (lnRef is not null && Attr(lnRef, "idx") != "0")
        {
            var (styleEl, refColor) = style.ResolveStyleReference(lnRef, style.Theme.LineStyles, warnings);
            double widthEmu = AttrDouble(styleEl, "w", DefaultLineWidthEmu);
            if (widthEmu <= 0) widthEmu = DefaultLineWidthEmu;
            PdfColor? color = refColor;
            var styleSolid = styleEl?.Element(A + "solidFill");
            if (color is null && styleSolid is not null)
                color = style.ResolveColor(styleSolid.Elements().FirstOrDefault(), warnings);
            return new LineModel(color ?? PdfColor.Black, widthEmu / EmuPerPoint);
        }
        return null;
    }

    // ---------------- 文本 ----------------

    private static TextBodyModel ParseTextBody(XElement? txBody, XElement? bodyPr,
        IReadOnlyList<XElement?> styleLists, string phType, XElement? fontRef, StyleContext style,
        Func<string?, string?> resolveHyperlink, WarningSink warnings)
    {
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

        AutoFitMode autoFit = AutoFitMode.None;
        double? fontScale = null;
        double lineSpacingReduction = 0;
        var norm = bodyPr?.Element(A + "normAutofit");
        if (norm is not null)
        {
            autoFit = AutoFitMode.Norm;
            double fs = AttrDouble(norm, "fontScale");
            if (fs > 0) fontScale = fs / 100000.0;
            lineSpacingReduction = AttrDouble(norm, "lnSpcReduction") / 100000.0;
        }
        else if (bodyPr?.Element(A + "spAutoFit") is not null)
        {
            autoFit = AutoFitMode.Shape;
            warnings.Add("文本自动扩框（spAutoFit）按原始字号排版，溢出时不缩字。");
        }
        if (Attr(bodyPr, "vert") is { Length: > 0 } vert && vert != "horz")
            warnings.Add("竖排文本（bodyPr@vert）暂不支持，按横排绘制。");

        var body = new TextBodyModel
        {
            LeftInset = lIns,
            TopInset = tIns,
            RightInset = rIns,
            BottomInset = bIns,
            Anchor = anchor,
            Wrap = wrap,
            AutoFit = autoFit,
            FontScale = fontScale,
            LineSpacingReduction = Math.Clamp(lineSpacingReduction, 0, 0.9),
        };

        var baseStyle = ResolveFontRefStyle(fontRef, style, warnings);
        foreach (var p in txBody?.Elements(A + "p") ?? Enumerable.Empty<XElement>())
            body.Paragraphs.Add(ParseParagraph(p, styleLists, baseStyle, style, resolveHyperlink, warnings));

        if (body.Paragraphs.Count == 0)
            body.Paragraphs.Add(new TextParagraph { DefaultStyle = baseStyle });

        AssignBulletTexts(body.Paragraphs, warnings);
        return body;
    }

    private static TextStyle ResolveFontRefStyle(XElement? fontRef, StyleContext style, WarningSink warnings)
    {
        if (fontRef is null) return new TextStyle();
        string idx = Attr(fontRef, "idx") ?? "";
        string? family = idx switch
        {
            "major" => style.ResolveThemeFont("+mj-lt", false, warnings),
            "minor" => style.ResolveThemeFont("+mn-lt", false, warnings),
            _ => null,
        };
        string? ea = idx switch
        {
            "major" => style.ResolveThemeFont("+mj-ea", true, warnings),
            "minor" => style.ResolveThemeFont("+mn-ea", true, warnings),
            _ => null,
        };
        var color = style.ResolveColor(fontRef.Elements().FirstOrDefault(), warnings);
        return new TextStyle
        {
            LatinFont = family,
            EastAsianFont = ea,
            Color = color ?? PdfColor.Black,
        };
    }

    private static TextParagraph ParseParagraph(XElement p, IReadOnlyList<XElement?> styleLists,
        TextStyle baseStyle, StyleContext style, Func<string?, string?> resolveHyperlink, WarningSink warnings)
    {
        var slidePPr = p.Element(A + "pPr");
        int level = (int)Math.Clamp(AttrDouble(slidePPr, "lvl"), 0, 8) + 1;

        var pPrChain = new List<XElement?> { slidePPr };
        foreach (var list in styleLists)
            pPrChain.Add(GetLevelPPr(list, level));
        // 深层未定义时回落 lvl1 的 pPr 属性
        if (level > 1)
            foreach (var list in styleLists)
                pPrChain.Add(GetLevelPPr(list, 1));

        string? alignAttr = FirstAttr(pPrChain, "algn");
        var align = alignAttr switch
        {
            "ctr" => TextAlign.Center,
            "r" => TextAlign.Right,
            "just" or "dist" or "justLow" or "thaiDist" => TextAlign.Justify,
            _ => TextAlign.Left,
        };
        double marginLeft = EmuToPt(ParseDoubleAttr(pPrChain, "marL"));
        double indent = EmuToPt(ParseDoubleAttr(pPrChain, "indent"));

        double lineSpacingMultiplier = 1.0;
        double? lineSpacingExact = null;
        var lnSpc = FirstChild(pPrChain, A + "lnSpc");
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

        // 默认字符样式：先按优先级从低到高叠加各级 defRPr，再叠加段落继承链
        var defRPrChain = new List<XElement?>();
        for (int i = styleLists.Count - 1; i >= 0; i--)
            defRPrChain.Add(GetLevelPPr(styleLists[i], level)?.Element(A + "defRPr"));
        for (int i = pPrChain.Count - 1; i >= 0; i--)
            defRPrChain.Add(pPrChain[i]?.Element(A + "defRPr"));
        var defaultStyle = baseStyle;
        foreach (var rPr in defRPrChain)
            if (rPr is not null) defaultStyle = MergeRunStyle(defaultStyle, rPr, style, resolveHyperlink, warnings);

        double fontSizeForSpacing = defaultStyle.FontSize > 0 ? defaultStyle.FontSize : 18;
        var firstRunRPr = p.Elements().FirstOrDefault(e => e.Name == A + "r" || e.Name == A + "fld")?.Element(A + "rPr");
        double firstRunSz = AttrDouble(firstRunRPr, "sz");
        if (firstRunSz > 0) fontSizeForSpacing = Math.Max(fontSizeForSpacing, firstRunSz / 100.0);
        double spaceBefore = ParseSpacing(FirstChild(pPrChain, A + "spcBef"), fontSizeForSpacing);
        double spaceAfter = ParseSpacing(FirstChild(pPrChain, A + "spcAft"), fontSizeForSpacing);

        string? paragraphHyperlink = null;
        var defRPr = slidePPr?.Element(A + "defRPr");
        if (defRPr is not null)
            paragraphHyperlink = resolveHyperlink(Attr(defRPr.Element(A + "hlinkClick"), R + "id"));

        string? bulletText = null;
        string? bulletFont = null;
        PdfColor? bulletColor = null;
        BulletNumbering? numbering = null;
        var buNone = FirstChild(pPrChain, A + "buNone");
        if (buNone is null)
        {
            var buChar = FirstChild(pPrChain, A + "buChar");
            var buAutoNum = FirstChild(pPrChain, A + "buAutoNum");
            if (buAutoNum is not null)
            {
                string numType = Attr(buAutoNum, "type") ?? "arabicPeriod";
                int startAt = (int)Math.Max(1, AttrDouble(buAutoNum, "startAt", 1));
                numbering = new BulletNumbering(numType, startAt, level);
            }
            else if (buChar is not null)
            {
                string ch = Attr(buChar, "char") ?? "•";
                if (ch.Length > 0) bulletText = ch + " ";
            }
            var buFont = FirstChild(pPrChain, A + "buFont");
            bulletFont = style.ResolveThemeFont(Attr(buFont, "typeface"), false, warnings);
            var buClr = FirstChild(pPrChain, A + "buClr");
            if (buClr is not null)
                bulletColor = style.ResolveColor(buClr.Elements().FirstOrDefault(), warnings);
        }

        var paragraph = new TextParagraph
        {
            Align = align,
            Level = level,
            MarginLeft = Math.Max(0, marginLeft),
            Indent = indent,
            SpaceBefore = spaceBefore,
            SpaceAfter = spaceAfter,
            LineSpacingMultiplier = lineSpacingMultiplier <= 0 ? 1.0 : lineSpacingMultiplier,
            LineSpacingExact = lineSpacingExact,
            DefaultStyle = defaultStyle,
            BulletText = bulletText,
            BulletFont = bulletFont,
            BulletColor = bulletColor,
            Numbering = numbering,
        };

        var endParaRPr = p.Element(A + "endParaRPr");
        var endStyle = endParaRPr is null ? defaultStyle : MergeRunStyle(defaultStyle, endParaRPr, style, resolveHyperlink, warnings);

        foreach (var child in p.Elements())
        {
            if (child.Name == A + "r" || child.Name == A + "fld")
            {
                string text = string.Concat(child.Elements(A + "t").Select(t => t.Value));
                if (text.Length == 0) continue;
                var styleRun = MergeRunStyle(endStyle, child.Element(A + "rPr"), style, resolveHyperlink, warnings);
                if (paragraphHyperlink is not null && styleRun.Hyperlink is null)
                    styleRun = styleRun with { Hyperlink = paragraphHyperlink };
                paragraph.Inlines.Add(new TextRun(text, styleRun));
            }
            else if (child.Name == A + "br")
            {
                paragraph.Inlines.Add(new LineBreakInline());
            }
        }
        return paragraph;
    }

    private static XElement? GetLevelPPr(XElement? lstStyle, int level)
        => lstStyle?.Element(A + $"lvl{level}pPr");

    private static string? FirstAttr(IEnumerable<XElement?> elements, string name)
    {
        foreach (var element in elements)
        {
            string? value = Attr(element, name);
            if (value is not null) return value;
        }
        return null;
    }

    private static double ParseDoubleAttr(IEnumerable<XElement?> elements, string name)
    {
        string? raw = FirstAttr(elements, name);
        return double.TryParse(raw, NumberStyles.Float, Inv, out double value) ? value : 0;
    }

    private static XElement? FirstChild(IEnumerable<XElement?> elements, XName name)
    {
        foreach (var element in elements)
        {
            var child = element?.Element(name);
            if (child is not null) return child;
        }
        return null;
    }

    private static double ParseSpacing(XElement? spacing, double fontSize)
    {
        if (spacing is null) return 0;
        if (spacing.Element(A + "spcPts") is { } pts)
        {
            double v = AttrDouble(pts, "val");
            return v > 0 ? v / 100.0 : 0;
        }
        if (spacing.Element(A + "spcPct") is { } pct)
        {
            double v = AttrDouble(pct, "val");
            return v > 0 ? (v / 100000.0) * fontSize : 0;
        }
        return 0;
    }

    private static TextStyle MergeRunStyle(TextStyle fallback, XElement? rPr, StyleContext style,
        Func<string?, string?> resolveHyperlink, WarningSink warnings)
    {
        if (rPr is null) return fallback;
        double sz = AttrDouble(rPr, "sz");
        double fontSize = sz > 0 ? sz / 100.0 : fallback.FontSize;
        bool bold = ParseOnOff(rPr, "b", fallback.Bold);
        bool italic = ParseOnOff(rPr, "i", fallback.Italic);
        string? u = Attr(rPr, "u");
        bool underline = u is null ? fallback.Underline : u != "none";
        string? strike = Attr(rPr, "strike");
        bool strikeThrough = strike is null ? fallback.Strike : strike != "noStrike";
        double baseline = AttrDouble(rPr, "baseline") / 100000.0;

        PdfColor? color = null;
        var solid = rPr.Element(A + "solidFill");
        if (solid is not null)
            color = style.ResolveColor(solid.Elements().FirstOrDefault(), warnings);
        if (rPr.Element(A + "noFill") is not null)
            warnings.Add("文字无填充（a:noFill）按黑色绘制。");

        string? latinFont = style.ResolveThemeFont(Attr(rPr.Element(A + "latin"), "typeface"), false, warnings);
        string? eaFont = style.ResolveThemeFont(Attr(rPr.Element(A + "ea"), "typeface"), true, warnings);
        string? hyperlink = resolveHyperlink(Attr(rPr.Element(A + "hlinkClick"), R + "id"));

        return new TextStyle
        {
            LatinFont = latinFont ?? fallback.LatinFont,
            EastAsianFont = eaFont ?? fallback.EastAsianFont,
            FontSize = fontSize,
            Bold = bold,
            Italic = italic,
            Underline = underline,
            Strike = strikeThrough,
            Color = color ?? fallback.Color,
            BaselineFraction = Math.Abs(baseline) > 1e-6 ? baseline : fallback.BaselineFraction,
            Hyperlink = hyperlink ?? fallback.Hyperlink,
        };
    }

    private static void AssignBulletTexts(List<TextParagraph> paragraphs, WarningSink warnings)
    {
        var counters = new Dictionary<int, int>();
        foreach (var p in paragraphs)
        {
            if (p.Numbering is not { } num) continue;
            int n = counters.GetValueOrDefault(num.Level, num.StartAt - 1) + 1;
            counters[num.Level] = n;
            foreach (int key in counters.Keys.Where(k => k > num.Level).ToList())
                counters.Remove(key);
            string label = FormatBulletNumber(num.Type, n, warnings);
            if (!string.IsNullOrEmpty(label)) p.BulletText = label + " ";
        }
    }

    private static string FormatBulletNumber(string type, int value, WarningSink warnings)
    {
        switch (type)
        {
            case "arabicPeriod": return value.ToString(Inv) + ".";
            case "arabicParenR": return value.ToString(Inv) + ")";
            case "arabicParenBoth": return "(" + value.ToString(Inv) + ")";
            case "alphaLcPeriod": return ToAlpha(value, upper: false) + ".";
            case "alphaUcPeriod": return ToAlpha(value, upper: true) + ".";
            case "romanLcPeriod": return ToRoman(value).ToLowerInvariant() + ".";
            case "romanUcPeriod": return ToRoman(value) + ".";
            default:
                warnings.Add($"自动编号类型 {type} 暂不支持，已按阿拉伯数字近似。");
                return value.ToString(Inv) + ".";
        }
    }

    private static string ToAlpha(int value, bool upper)
    {
        var sb = new System.Text.StringBuilder();
        int v = value;
        while (v > 0)
        {
            int rem = (v - 1) % 26;
            sb.Insert(0, (char)((upper ? 'A' : 'a') + rem));
            v = (v - 1) / 26;
        }
        return sb.Length == 0 ? (upper ? "A" : "a") : sb.ToString();
    }

    private static string ToRoman(int value)
    {
        if (value <= 0 || value > 3999) return value.ToString(Inv);
        return value switch
        {
            >= 1000 => "M" + ToRoman(value - 1000),
            >= 900 => "CM" + ToRoman(value - 900),
            >= 500 => "D" + ToRoman(value - 500),
            >= 400 => "CD" + ToRoman(value - 400),
            >= 100 => "C" + ToRoman(value - 100),
            >= 90 => "XC" + ToRoman(value - 90),
            >= 50 => "L" + ToRoman(value - 50),
            >= 40 => "XL" + ToRoman(value - 40),
            >= 10 => "X" + ToRoman(value - 10),
            >= 9 => "IX" + ToRoman(value - 9),
            >= 5 => "V" + ToRoman(value - 5),
            >= 4 => "IV" + ToRoman(value - 4),
            _ => "I" + ToRoman(value - 1),
        };
    }

    private static bool ParseOnOff(XElement rPr, string attribute, bool fallback)
    {
        string? value = Attr(rPr, attribute);
        if (value is null) return fallback;
        return value is "1" or "true" or "on";
    }

    // ---------------- 基础工具 ----------------

    private static double EmuToPt(double emu) => emu / EmuPerPoint;

    internal static string? Attr(XElement? element, string name) => element?.Attribute(name)?.Value;

    internal static string? Attr(XElement? element, XName name) => element?.Attribute(name)?.Value;

    internal static double AttrDouble(XElement? element, string name, double fallback = 0)
    {
        string? raw = Attr(element, name);
        return double.TryParse(raw, NumberStyles.Float, Inv, out double value) ? value : fallback;
    }

    internal static PdfColor? ParseHexColor(string? hex)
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

    internal static XDocument? LoadPart(OpenXmlPart? part)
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

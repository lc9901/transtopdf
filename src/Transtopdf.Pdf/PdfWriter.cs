using System.Globalization;
using System.IO.Compression;
using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Pdf;

/// <summary>PDF 写入器可选项；元数据不接受宿主路径。</summary>
internal sealed class PdfWriterOptions
{
    public string? Title { get; set; }
    public string? Author { get; set; }
    public DateTimeOffset? CreationTime { get; set; }
    public CompressionLevel CompressionLevel { get; set; } = CompressionLevel.Optimal;
}

/// <summary>
/// 最小闭环 PDF 写入器：Type0 / CIDFontType2 + Identity-H + CIDToGIDMap /Identity
/// + /W + /ToUnicode + /FontFile2（hb-subset RETAIN_GIDS 子集）+ 经典 xref。
/// </summary>
internal sealed class PdfWriter
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    private readonly List<byte[]> _objects = new();
    private readonly Dictionary<string, FontGroup> _fontGroups = new(StringComparer.Ordinal);
    private readonly Dictionary<string, ImageGroup> _imageGroups = new(StringComparer.Ordinal);
    private readonly PdfWriterOptions _options;

    private PdfWriter(PdfWriterOptions options) => _options = options;

    public static byte[] Write(IReadOnlyList<PdfPage> pages, PdfWriterOptions? options = null)
    {
        if (pages is null || pages.Count == 0)
            throw new ConversionException("PDF 至少需要一个页面。");
        foreach (var page in pages)
        {
            if (page.Width <= 0 || page.Height <= 0)
                throw new ConversionException("页面尺寸必须为正数。");
        }

        var writer = new PdfWriter(options ?? new PdfWriterOptions());
        return writer.Build(pages);
    }

    private byte[] Build(IReadOnlyList<PdfPage> pages)
    {
        // 预留对象 1（Catalog）与 2（Pages）
        AddObject(Array.Empty<byte>());
        AddObject(Array.Empty<byte>());

        // 阶段 A：收集字体组、已用字形与图像组，必须先于内容流生成（确定 /F 与 /Im 资源编号）
        var pageFontKeys = new List<List<string>>(pages.Count);
        var pageImageKeys = new List<List<string>>(pages.Count);
        foreach (var page in pages)
        {
            var usedFonts = new List<string>();
            var usedFontSet = new HashSet<string>(StringComparer.Ordinal);
            var usedImages = new List<string>();
            var usedImageSet = new HashSet<string>(StringComparer.Ordinal);
            foreach (var command in page.Commands)
            {
                if (command is DrawTextCommand text)
                {
                    var group = GetOrCreateFontGroup(text.Font);
                    if (usedFontSet.Add(group.Source.Key))
                        usedFonts.Add(group.Source.Key);
                    CollectGlyphs(group, text.Glyphs);
                }
                else if (command is DrawImageCommand image)
                {
                    var group = GetOrCreateImageGroup(image.Image);
                    if (usedImageSet.Add(group.Source.Key))
                        usedImages.Add(group.Source.Key);
                }
            }
            pageFontKeys.Add(usedFonts);
            pageImageKeys.Add(usedImages);
        }

        // 阶段 B：写字体与图像对象并分配每页资源编号
        var fontObjects = new Dictionary<string, int>(StringComparer.Ordinal);
        int nextFontId = 1;
        foreach (var group in _fontGroups.Values)
        {
            group.ResourceId = nextFontId++;
            fontObjects[group.Source.Key] = WriteFontObjects(group);
        }
        int nextImageId = 1;
        foreach (var group in _imageGroups.Values)
        {
            group.ResourceId = nextImageId++;
            group.ObjectId = WriteImageObject(group);
        }

        // 阶段 C：生成内容流与页面对象。先为所有页面预留对象号，内部链接目标（/Dest）才能引用尚未写完的页面。
        var pageIds = new List<int>(pages.Count);
        for (int p = 0; p < pages.Count; p++)
            pageIds.Add(AddObject(Array.Empty<byte>()));

        for (int p = 0; p < pages.Count; p++)
        {
            var page = pages[p];
            var content = new StringBuilder();
            foreach (var command in page.Commands)
            {
                switch (command)
                {
                    case DrawTextCommand text:
                        AppendText(content, _fontGroups[text.Font.Key], text);
                        break;
                    case DrawImageCommand image:
                        AppendImage(content, _imageGroups[image.Image.Key], image);
                        break;
                    case DrawRectangleCommand rect:
                        AppendRectangle(content, rect);
                        break;
                    case DrawLineCommand line:
                        AppendLine(content, line);
                        break;
                    default:
                        throw new ConversionException("未知的绘制指令类型。");
                }
            }

            byte[] contentBytes = Deflate(Encoding.Latin1.GetBytes(content.ToString()), _options.CompressionLevel);
            int contentId = AddObject(MakeStream("/Filter /FlateDecode", contentBytes));

            var annotationIds = new List<int>();
            if (page.Annotations is not null)
            {
                foreach (var annotation in page.Annotations)
                    annotationIds.Add(WriteLinkAnnotation(annotation, pageIds));
            }

            var resources = new StringBuilder("<< ");
            if (pageFontKeys[p].Count > 0)
            {
                resources.Append("/Font << ");
                foreach (string key in pageFontKeys[p])
                {
                    var group = _fontGroups[key];
                    resources.Append("/F").Append(group.ResourceId).Append(' ')
                        .Append(fontObjects[key]).Append(" 0 R ");
                }
                resources.Append(">> ");
            }
            if (pageImageKeys[p].Count > 0)
            {
                resources.Append("/XObject << ");
                foreach (string key in pageImageKeys[p])
                {
                    var group = _imageGroups[key];
                    resources.Append("/Im").Append(group.ResourceId).Append(' ')
                        .Append(group.ObjectId).Append(" 0 R ");
                }
                resources.Append(">> ");
            }
            resources.Append(">>");

            var pageDict = new StringBuilder();
            pageDict.Append("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ")
                .Append(Fmt(page.Width)).Append(' ').Append(Fmt(page.Height))
                .Append("] /Resources ").Append(resources)
                .Append(" /Contents ").Append(contentId).Append(" 0 R");
            if (annotationIds.Count > 0)
            {
                pageDict.Append(" /Annots [");
                foreach (int id in annotationIds)
                    pageDict.Append(id).Append(" 0 R ");
                pageDict.Append(']');
            }
            pageDict.Append(" >>");
            _objects[pageIds[p] - 1] = Encoding.Latin1.GetBytes(pageDict.ToString());
        }

        _objects[0] = Encoding.Latin1.GetBytes("<< /Type /Catalog /Pages 2 0 R >>");
        var kids = new StringBuilder();
        foreach (int id in pageIds)
            kids.Append(id).Append(" 0 R ");
        _objects[1] = Encoding.Latin1.GetBytes(
            "<< /Type /Pages /Kids [" + kids + "] /Count " + pageIds.Count.ToString(Inv) + " >>");

        int infoId = AddObject(BuildInfoObject());

        return Serialize(infoId);
    }

    private FontGroup GetOrCreateFontGroup(FontSource source)
    {
        if (_fontGroups.TryGetValue(source.Key, out var existing))
            return existing;

        var parsed = TrueTypeFont.Parse(source.Data, source.FaceIndex);
        if (parsed.IsCff)
            throw new ConversionException("当前阶段仅支持 TrueType 字体子集化，CFF/OTF 将在后续里程碑支持。");

        var group = new FontGroup
        {
            Source = source,
            Font = parsed,
            BaseFont = source.SubsetTag + "+" + parsed.PostScriptName
        };
        _fontGroups[source.Key] = group;
        return group;
    }

    private ImageGroup GetOrCreateImageGroup(PdfImageSource source)
    {
        if (_imageGroups.TryGetValue(source.Key, out var existing))
            return existing;
        var group = new ImageGroup { Source = source };
        _imageGroups[source.Key] = group;
        return group;
    }

    private int WriteImageObject(ImageGroup group)
    {
        PdfImageSource src = group.Source;
        if (src.Format == PdfImageFormat.Jpeg)
        {
            string colorSpace = src.ColorChannels switch
            {
                1 => "/DeviceGray",
                4 => "/DeviceCMYK",
                _ => "/DeviceRGB",
            };
            string header = string.Format(Inv,
                "<< /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace {2} " +
                "/BitsPerComponent 8 /Filter /DCTDecode /Length {3} >>\nstream\n",
                src.PixelWidth, src.PixelHeight, colorSpace, src.Data.Length);
            return AddObject(Concat(Encoding.Latin1.GetBytes(header), src.Data,
                Encoding.Latin1.GetBytes("\nendstream")));
        }

        PngImageReader.PngPdfData png = PngImageReader.Convert(src.Data);
        string cs = png.PaletteHex is not null
            ? "[/Indexed /DeviceRGB " + (png.PaletteHex.Length / 2 - 1).ToString(Inv) + " <" + png.PaletteHex + ">]"
            : png.Channels == 1 ? "/DeviceGray" : "/DeviceRGB";

        var sb = new StringBuilder();
        sb.Append("<< /Type /XObject /Subtype /Image /Width ").Append(src.PixelWidth.ToString(Inv))
          .Append(" /Height ").Append(src.PixelHeight.ToString(Inv))
          .Append(" /ColorSpace ").Append(cs)
          .Append(" /BitsPerComponent 8 /Filter /FlateDecode")
          .Append(" /DecodeParms << /Predictor 15 /Colors ").Append(png.Channels.ToString(Inv))
          .Append(" /BitsPerComponent 8 /Columns ").Append(src.PixelWidth.ToString(Inv)).Append(" >>");

        byte[] main = Deflate(png.MainRaw, _options.CompressionLevel);
        if (png.SMaskRaw is not null)
        {
            byte[] mask = Deflate(png.SMaskRaw, _options.CompressionLevel);
            int maskId = AddObject(MakeStream(
                "/Type /XObject /Subtype /Image /Width " + src.PixelWidth.ToString(Inv) +
                " /Height " + src.PixelHeight.ToString(Inv) +
                " /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode" +
                " /DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent 8 /Columns " +
                src.PixelWidth.ToString(Inv) + " >>",
                mask));
            sb.Append(" /SMask ").Append(maskId.ToString(Inv)).Append(" 0 R");
        }
        sb.Append(" /Length ").Append(main.Length.ToString(Inv)).Append(" >>\nstream\n");
        return AddObject(Concat(Encoding.Latin1.GetBytes(sb.ToString()), main,
            Encoding.Latin1.GetBytes("\nendstream")));
    }

    private static void AppendImage(StringBuilder content, ImageGroup group, DrawImageCommand image)
    {
        // 裁剪：先把完整图像放大到「可见区域刚好覆盖目标矩形」，再用目标矩形做裁剪路径。
        // 源图比例与 PDF 坐标均以左下角为原点：底边裁掉 Bottom 比例后，完整图像底边落在 Y - fullH*Bottom。
        if (image.Crop is { } crop && crop.IsValid && !crop.IsEmpty)
        {
            double fullWidth = image.Width / crop.VisibleWidth;
            double fullHeight = image.Height / crop.VisibleHeight;
            double fullX = image.X - fullWidth * crop.Left;
            double fullY = image.Y - fullHeight * crop.Bottom;
            content.Append("q\n")
                .Append(Fmt(image.X)).Append(' ').Append(Fmt(image.Y)).Append(' ')
                .Append(Fmt(image.Width)).Append(' ').Append(Fmt(image.Height)).Append(" re W n\n")
                .Append(Fmt(fullWidth)).Append(" 0 0 ").Append(Fmt(fullHeight))
                .Append(' ').Append(Fmt(fullX)).Append(' ').Append(Fmt(fullY)).Append(" cm\n")
                .Append("/Im").Append(group.ResourceId.ToString(Inv)).Append(" Do\nQ\n");
            return;
        }

        content.Append("q\n").Append(Fmt(image.Width)).Append(" 0 0 ").Append(Fmt(image.Height))
            .Append(' ').Append(Fmt(image.X)).Append(' ').Append(Fmt(image.Y)).Append(" cm\n")
            .Append("/Im").Append(group.ResourceId.ToString(Inv)).Append(" Do\nQ\n");
    }

    private static void CollectGlyphs(FontGroup group, IReadOnlyList<ShapedGlyph> glyphs)
    {
        if (glyphs is null) return;
        foreach (var g in glyphs)
        {
            if (g.GlyphId >= group.Font.NumGlyphs)
                throw new ConversionException("字形索引超出字体范围。");

            uint unicode = g.Unicode;
            if (unicode == 0 && group.Font.GlyphToUnicode.TryGetValue(g.GlyphId, out uint mapped))
                unicode = mapped;

            if (!group.UsedGlyphs.TryGetValue(g.GlyphId, out uint current))
                group.UsedGlyphs[g.GlyphId] = unicode;
            else if (current == 0 && unicode != 0)
                group.UsedGlyphs[g.GlyphId] = unicode;
        }
    }

    private int WriteFontObjects(FontGroup group)
    {
        byte[] subset = HarfBuzzNative.SubsetOnce(group.Source.Data, group.Source.FaceIndex, group.UsedGlyphs.Keys);
        var subsetFont = TrueTypeFont.Parse(subset, 0);
        // RETAIN_GIDS 保留 GID 数值但会把 numGlyphs 收缩到最大保留 GID + 1
        int maxUsedGid = group.UsedGlyphs.Keys.Count > 0 ? group.UsedGlyphs.Keys.Max() : 0;
        if (subsetFont.NumGlyphs <= maxUsedGid)
            throw new ConversionException("子集字体未保留原始 GID 空间（RETAIN_GIDS 失效）。");
        foreach (var (gid, unicode) in group.UsedGlyphs)
        {
            if (unicode != 0 && subsetFont.UnicodeToGlyph.TryGetValue(unicode, out ushort mapped) && mapped != gid)
                throw new ConversionException("子集化后字形 GID 发生重编号，无法使用 Identity CIDToGIDMap。");
        }

        int fontFileId = AddObject(MakeStream(
            "/Filter /FlateDecode /Length1 " + subset.Length.ToString(Inv),
            Deflate(subset, _options.CompressionLevel)));

        var f = group.Font;
        string descriptor = string.Format(Inv,
            "<< /Type /FontDescriptor /FontName /{0} /Flags 4 /FontBBox [{1} {2} {3} {4}] " +
            "/ItalicAngle 0 /Ascent {5} /Descent {6} /CapHeight {7} /StemV 80 /FontFile2 {8} 0 R >>",
            group.BaseFont,
            f.XMin, f.YMin, f.XMax, f.YMax,
            f.Ascent, f.Descent, f.Ascent,
            fontFileId);
        int descriptorId = AddObject(Encoding.Latin1.GetBytes(descriptor));

        string widths = BuildWidthsArray(group);
        string cidFont = string.Format(Inv,
            "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{0} " +
            "/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> " +
            "/FontDescriptor {1} 0 R /DW 1000 /CIDToGIDMap /Identity /W {2} >>",
            group.BaseFont, descriptorId, widths);
        int cidFontId = AddObject(Encoding.Latin1.GetBytes(cidFont));

        byte[] toUnicode = BuildToUnicodeCMap(group);
        int toUnicodeId = AddObject(MakeStream("/Filter /FlateDecode",
            Deflate(toUnicode, _options.CompressionLevel)));

        string type0 = string.Format(Inv,
            "<< /Type /Font /Subtype /Type0 /BaseFont /{0} /Encoding /Identity-H " +
            "/DescendantFonts [{1} 0 R] /ToUnicode {2} 0 R >>",
            group.BaseFont, cidFontId, toUnicodeId);
        return AddObject(Encoding.Latin1.GetBytes(type0));
    }

    private static string BuildWidthsArray(FontGroup group)
    {
        ushort[] gids = group.UsedGlyphs.Keys.OrderBy(x => x).ToArray();
        var sb = new StringBuilder("[");
        int i = 0;
        while (i < gids.Length)
        {
            int width = group.Font.GetWidthInThousandths(gids[i]);
            int j = i + 1;
            while (j < gids.Length && gids[j] == gids[j - 1] + 1 &&
                   group.Font.GetWidthInThousandths(gids[j]) == width)
                j++;

            if (j - i == 1)
                sb.Append(gids[i]).Append(" [").Append(width).Append("] ");
            else
                sb.Append(gids[i]).Append(' ').Append(gids[j - 1]).Append(' ').Append(width).Append(' ');
            i = j;
        }
        return sb.Append(']').ToString();
    }

    private static byte[] BuildToUnicodeCMap(FontGroup group)
    {
        var entries = new List<(ushort Gid, uint Unicode)>();
        foreach (ushort gid in group.UsedGlyphs.Keys.OrderBy(x => x))
        {
            if (gid == 0) continue;
            uint unicode = group.UsedGlyphs[gid];
            if (unicode == 0 && group.Font.GlyphToUnicode.TryGetValue(gid, out uint mapped))
                unicode = mapped;
            if (unicode == 0 || unicode > 0x10FFFF) continue;
            entries.Add((gid, unicode));
        }

        var sb = new StringBuilder();
        sb.Append("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n");
        sb.Append("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n");
        sb.Append("/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n");
        sb.Append("1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");

        for (int offset = 0; offset < entries.Count; offset += 100)
        {
            int count = Math.Min(100, entries.Count - offset);
            sb.Append(count.ToString(Inv)).Append(" beginbfchar\n");
            for (int i = 0; i < count; i++)
            {
                var (gid, unicode) = entries[offset + i];
                byte[] utf16 = Encoding.BigEndianUnicode.GetBytes(char.ConvertFromUtf32((int)unicode));
                sb.Append('<').Append(gid.ToString("X4", Inv)).Append("> <")
                  .Append(Convert.ToHexString(utf16)).Append(">\n");
            }
            sb.Append("endbfchar\n");
        }
        sb.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        return Encoding.ASCII.GetBytes(sb.ToString());
    }

    private static void AppendText(StringBuilder content, FontGroup group, DrawTextCommand text)
    {
        if (text.Glyphs.Count == 0) return;
        var f = group.Font;
        double scale = 1000.0 / f.UnitsPerEm;

        content.Append("BT\n/F").Append(group.ResourceId).Append(' ')
            .Append(Fmt(text.FontSize)).Append(" Tf\n")
            .Append(Fmt(text.Color.R / 255.0)).Append(' ')
            .Append(Fmt(text.Color.G / 255.0)).Append(' ')
            .Append(Fmt(text.Color.B / 255.0)).Append(" rg\n")
            .Append("1 0 0 1 ").Append(Fmt(text.X)).Append(' ').Append(Fmt(text.BaselineY)).Append(" Tm\n[");

        for (int i = 0; i < text.Glyphs.Count; i++)
        {
            var glyph = text.Glyphs[i];
            if (i > 0) content.Append(' ');
            content.Append('<').Append(glyph.GlyphId.ToString("X4", Inv)).Append('>');

            if (i + 1 < text.Glyphs.Count)
            {
                // TJ 数值为左移量（1/1000 em）：期望前进 xAdvance，实际前进 hmtx 宽度
                double actualAdvance = f.GetWidthInThousandths(glyph.GlyphId);
                double expectedAdvance = glyph.XAdvance * scale;
                double adjustment = actualAdvance - expectedAdvance;
                if (Math.Abs(adjustment) >= 0.5)
                    content.Append(' ').Append(Fmt(Math.Round(adjustment, 2)));
            }
        }
        content.Append("] TJ\nET\n");
    }

    private static void AppendRectangle(StringBuilder content, DrawRectangleCommand rect)
    {
        content.Append("q\n");
        if (rect.Fill is { } fill)
            content.Append(Fmt(fill.R / 255.0)).Append(' ').Append(Fmt(fill.G / 255.0)).Append(' ')
                .Append(Fmt(fill.B / 255.0)).Append(" rg\n");
        if (rect.Stroke is { } stroke)
            content.Append(Fmt(stroke.R / 255.0)).Append(' ').Append(Fmt(stroke.G / 255.0)).Append(' ')
                .Append(Fmt(stroke.B / 255.0)).Append(" RG\n")
                .Append(Fmt(rect.StrokeWidth)).Append(" w\n");

        content.Append(Fmt(rect.X)).Append(' ').Append(Fmt(rect.Y)).Append(' ')
            .Append(Fmt(rect.Width)).Append(' ').Append(Fmt(rect.Height)).Append(" re ")
            .Append(rect.Fill is not null && rect.Stroke is not null ? "B" : rect.Fill is not null ? "f" : "S")
            .Append("\nQ\n");
    }

    private static void AppendLine(StringBuilder content, DrawLineCommand line)
    {
        content.Append("q\n")
            .Append(Fmt(line.Color.R / 255.0)).Append(' ').Append(Fmt(line.Color.G / 255.0)).Append(' ')
            .Append(Fmt(line.Color.B / 255.0)).Append(" RG\n")
            .Append(Fmt(line.StrokeWidth)).Append(" w\n")
            .Append(Fmt(line.X1)).Append(' ').Append(Fmt(line.Y1)).Append(" m ")
            .Append(Fmt(line.X2)).Append(' ').Append(Fmt(line.Y2)).Append(" l S\nQ\n");
    }

    /// <summary>
    /// 生成 /Link 注释对象：外部链接写 /A /URI，内部链接写显式目标数组 /Dest [page /XYZ x y null]。
    /// 写入层再次校验 URI 协议白名单，防止绕过解析层注入本地协议。
    /// </summary>
    private int WriteLinkAnnotation(PdfLinkAnnotation annotation, IReadOnlyList<int> pageIds)
    {
        if (annotation.Right <= annotation.Left || annotation.Top <= annotation.Bottom)
            throw new ConversionException("链接注释矩形无效。");

        string action;
        if (!string.IsNullOrEmpty(annotation.Uri))
        {
            if (!LinkUriPolicy.TryNormalize(annotation.Uri, out string uri))
                throw new ConversionException("超链接协议不在白名单内（仅允许 http/https/mailto）。");
            action = "/A << /S /URI /URI (" + EscapePdfUri(uri) + ") >>";
        }
        else if (annotation.Destination is { } dest)
        {
            if (dest.PageIndex < 0 || dest.PageIndex >= pageIds.Count)
                throw new ConversionException("超链接目标页超出范围。");
            action = string.Format(Inv, "/Dest [{0} 0 R /XYZ {1} {2} null]",
                pageIds[dest.PageIndex], Fmt(dest.X), Fmt(dest.Y));
        }
        else
        {
            throw new ConversionException("链接注释缺少目标。");
        }

        string dict = string.Format(Inv,
            "<< /Type /Annot /Subtype /Link /Rect [{0} {1} {2} {3}] /Border [0 0 0] {4} >>",
            Fmt(annotation.Left), Fmt(annotation.Bottom), Fmt(annotation.Right), Fmt(annotation.Top), action);
        return AddObject(Encoding.Latin1.GetBytes(dict));
    }

    /// <summary>URI 可打印 ASCII 原样输出（转义括号与反斜杠），非 ASCII 字节按 %XX 百分号编码。</summary>
    private static string EscapePdfUri(string uri)
    {
        var sb = new StringBuilder(uri.Length);
        foreach (byte b in Encoding.UTF8.GetBytes(uri))
        {
            if (b == '(' || b == ')' || b == '\\') sb.Append('\\').Append((char)b);
            else if (b > 0x20 && b < 0x7F) sb.Append((char)b);
            else sb.Append('%').Append(b.ToString("X2", Inv));
        }
        return sb.ToString();
    }

    private byte[] BuildInfoObject()
    {
        var sb = new StringBuilder("<< /Producer (Transtopdf)");
        if (!string.IsNullOrWhiteSpace(_options.Title))
            sb.Append(" /Title (").Append(EscapePdfString(_options.Title)).Append(')');
        if (!string.IsNullOrWhiteSpace(_options.Author))
            sb.Append(" /Author (").Append(EscapePdfString(_options.Author)).Append(')');
        DateTimeOffset time = _options.CreationTime ?? DateTimeOffset.Now;
        string stamp = time.ToString("yyyyMMddHHmmss", Inv);
        string utcOffset = time.ToString("zzz", Inv).Replace(":", "'");
        sb.Append(" /CreationDate (D:").Append(stamp).Append(utcOffset).Append("') >>");
        return Encoding.Latin1.GetBytes(sb.ToString());
    }

    private static string EscapePdfString(string value)
    {
        var sb = new StringBuilder(value.Length);
        foreach (char c in value)
        {
            if (c == '\\' || c == '(' || c == ')') sb.Append('\\').Append(c);
            else if (c >= 32 && c <= 126) sb.Append(c);
            else sb.Append('?');
        }
        return sb.ToString();
    }

    private byte[] Serialize(int infoId)
    {
        using var ms = new MemoryStream();
        void WriteAscii(string s) => ms.Write(Encoding.Latin1.GetBytes(s));

        WriteAscii("%PDF-1.7\n%\xE2\xE3\xCF\xD3\n");
        var offsets = new long[_objects.Count + 1];
        for (int i = 0; i < _objects.Count; i++)
        {
            offsets[i + 1] = ms.Position;
            WriteAscii((i + 1).ToString(Inv) + " 0 obj\n");
            ms.Write(_objects[i]);
            WriteAscii("\nendobj\n");
        }

        long xrefOffset = ms.Position;
        int size = _objects.Count + 1;
        WriteAscii("xref\n0 " + size.ToString(Inv) + "\n");
        WriteAscii("0000000000 65535 f \n");
        for (int i = 1; i < size; i++)
            WriteAscii(offsets[i].ToString("D10", Inv) + " 00000 n \n");
        WriteAscii("trailer\n<< /Size " + size.ToString(Inv) + " /Root 1 0 R /Info " +
                   infoId.ToString(Inv) + " 0 R >>\nstartxref\n" +
                   xrefOffset.ToString(Inv) + "\n%%EOF\n");
        return ms.ToArray();
    }

    private int AddObject(byte[] body)
    {
        _objects.Add(body);
        return _objects.Count;
    }

    private static byte[] MakeStream(string dictEntries, byte[] payload)
    {
        string header = "<< " + dictEntries + " /Length " + payload.Length.ToString(Inv) + " >>\nstream\n";
        return Concat(Encoding.Latin1.GetBytes(header), payload, Encoding.Latin1.GetBytes("\nendstream"));
    }

    private static byte[] Deflate(byte[] raw, CompressionLevel level)
    {
        using var ms = new MemoryStream();
        using (var zlib = new ZLibStream(ms, level, leaveOpen: true))
            zlib.Write(raw, 0, raw.Length);
        return ms.ToArray();
    }

    private static byte[] Concat(params byte[][] parts)
    {
        int total = 0;
        foreach (var p in parts) total += p.Length;
        byte[] result = new byte[total];
        int pos = 0;
        foreach (var p in parts)
        {
            Buffer.BlockCopy(p, 0, result, pos, p.Length);
            pos += p.Length;
        }
        return result;
    }

    private static string Fmt(double value)
        => value.ToString("0.###", Inv);

    private sealed class FontGroup
    {
        public required FontSource Source { get; init; }
        public required TrueTypeFont Font { get; init; }
        public required string BaseFont { get; init; }
        public int ResourceId { get; set; }
        public Dictionary<ushort, uint> UsedGlyphs { get; } = new();
    }

    private sealed class ImageGroup
    {
        public required PdfImageSource Source { get; init; }
        public int ResourceId { get; set; }
        public int ObjectId { get; set; }
    }
}

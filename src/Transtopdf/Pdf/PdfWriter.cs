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
    /// <summary>PDF 书签（大纲）条目；为空时不写 /Outlines。</summary>
    public IReadOnlyList<PdfOutlineItem>? Outlines { get; set; }
}

/// <summary>
/// 最小闭环 PDF 写入器：Type0 + Identity-H + /W + /ToUnicode，字体按轮廓类型分两条路径：
/// TrueType 用 CIDFontType2 + /CIDToGIDMap /Identity + /FontFile2（hb-subset RETAIN_GIDS 子集）；
/// CFF/OTF 用 CIDFontType0 + /FontFile3 /Subtype /CIDFontType0C（hb-subset 紧凑子集 + old→new GID 重映射）。
/// 使用经典 xref。
/// </summary>
internal sealed class PdfWriter
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    /// <summary>合成斜体的文本矩阵斜切系数 tan(12°)，与 Word/WPS 对无斜体字形字体的倾斜角度一致量级。</summary>
    private const double SyntheticItalicSkew = 0.2126;
    /// <summary>
    /// 合成粗体的描边线宽相对字号的比例：PDF 描边以字形轮廓为中心向两侧各扩 w/2，
    /// 取 0.04em（10.5pt 正文约 0.42pt）接近 Word/WPS 伪粗体的视觉增粗量。
    /// </summary>
    private const double SyntheticBoldStrokeRatio = 0.04;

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

        int? outlinesId = _options.Outlines is { Count: > 0 } outlines
            ? WriteOutlines(outlines, pageIds)
            : null;
        var catalog = new StringBuilder("<< /Type /Catalog /Pages 2 0 R");
        if (outlinesId.HasValue)
            catalog.Append(" /Outlines ").Append(outlinesId.Value).Append(" 0 R /PageMode /UseOutlines");
        catalog.Append(" >>");
        _objects[0] = Encoding.Latin1.GetBytes(catalog.ToString());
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
        if (group.Font.IsCff)
            return WriteCffFontObjects(group);

        byte[] subset = HarfBuzzNative.SubsetOnce(group.Source.Data, group.Source.FaceIndex, group.UsedGlyphs.Keys);
        // 子集可能只含 .notdef（整组文字都落到 GID 0，如目标字体无该字符且未回退），
        // 此时 cmap 无可解析的 format 4/12 子表，解析时不能强制要求 cmap。
        var subsetFont = TrueTypeFont.Parse(subset, 0, requireCmap: false);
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

    /// <summary>
    /// CFF/OTF 字体：HarfBuzz 紧凑子集后抽出 'CFF ' 表，按 /FontFile3 /Subtype /CIDFontType0C
    /// 嵌入，子字体为 CIDFontType0（无 CIDToGIDMap）。
    /// 依据 ISO 32000-1 §9.7.4.2 的 CFF 字形选择规则：
    /// - name-keyed CFF：CID 直接作为 CharStrings INDEX 的 GID，因此内容流改用紧凑子集的新 GID；
    /// - CID-keyed CFF：阅读器用 charset 把 CID 反查为 GID，PDF 中直接使用子集 charset 记录的 CID
    ///   （HarfBuzz 子集保留原 CID），内容流 /W /ToUnicode 全部按该 CID 编号。
    /// 旧 GID→PDF 编码的转换记录在 group.CodeByGlyph，由 AppendText 与宽度/ToUnicode 生成共用。
    /// </summary>
    private int WriteCffFontObjects(FontGroup group)
    {
        bool hasCff1 = group.Font.TryGetTableRange("CFF ", out _, out _);
        if (!hasCff1)
        {
            throw new ConversionException(group.Font.TryGetTableRange("CFF2", out _, out _)
                ? "暂不支持 CFF2 可变字体子集化（仅支持 CFF 1.x / 'CFF ' 表）。"
                : "CFF 字体缺少 'CFF ' 轮廓表。");
        }

        CompactSubsetResult subset = HarfBuzzNative.SubsetCompactOnce(
            group.Source.Data, group.Source.FaceIndex, group.UsedGlyphs.Keys);
        var subsetFont = TrueTypeFont.Parse(subset.Data, 0, requireCmap: false);
        if (!subsetFont.IsCff || !subsetFont.TryGetTableRange("CFF ", out int cffOffset, out int cffLength))
            throw new ConversionException("CFF 字体子集化结果缺少 'CFF ' 表。");

        CffFont cff = CffFont.Parse(subset.Data, cffOffset, cffLength);
        if (cff.NumGlyphs > subsetFont.NumGlyphs)
            throw new ConversionException("CFF 子集字形数与 maxp 表不一致。");

        var codeByGlyph = new Dictionary<ushort, ushort>(group.UsedGlyphs.Count);
        var seenCodes = new HashSet<ushort>();
        foreach (ushort oldGid in group.UsedGlyphs.Keys)
        {
            if (!subset.GlyphMap.TryGetValue(oldGid, out ushort newGid))
                throw new ConversionException("CFF 子集缺少已用字形的 GID 映射。");
            if (newGid >= subsetFont.NumGlyphs || newGid >= cff.NumGlyphs)
                throw new ConversionException("CFF 子集字形 GID 越界。");

            int cid = cff.GetCid(newGid);
            if (cid < 0 || cid > ushort.MaxValue)
                throw new ConversionException("CFF 子集 charset 的 CID 无效。");
            if (cid == 0 && oldGid != 0)
                throw new ConversionException("CFF 子集把已用字形映射到 CID 0。");

            var code = (ushort)cid;
            if (!seenCodes.Add(code))
                throw new ConversionException("CFF 子集出现重复的 CID 映射。");
            codeByGlyph[oldGid] = code;
        }
        group.CodeByGlyph = codeByGlyph;

        byte[] cffBytes = subsetFont.GetTableData("CFF ");
        int fontFileId = AddObject(MakeStream(
            "/Subtype /CIDFontType0C /Filter /FlateDecode /Length1 " + cffBytes.Length.ToString(Inv),
            Deflate(cffBytes, _options.CompressionLevel)));

        var f = group.Font;
        string descriptor = string.Format(Inv,
            "<< /Type /FontDescriptor /FontName /{0} /Flags 4 /FontBBox [{1} {2} {3} {4}] " +
            "/ItalicAngle 0 /Ascent {5} /Descent {6} /CapHeight {7} /StemV 80 /FontFile3 {8} 0 R >>",
            group.BaseFont,
            f.XMin, f.YMin, f.XMax, f.YMax,
            f.Ascent, f.Descent, f.Ascent,
            fontFileId);
        int descriptorId = AddObject(Encoding.Latin1.GetBytes(descriptor));

        string widths = BuildWidthsArray(group);
        string cidFont = string.Format(Inv,
            "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /{0} " +
            "/CIDSystemInfo << /Registry ({1}) /Ordering ({2}) /Supplement {3} >> " +
            "/FontDescriptor {4} 0 R /DW 1000 /W {5} >>",
            group.BaseFont,
            EscapePdfString(cff.Registry), EscapePdfString(cff.Ordering), cff.Supplement,
            descriptorId, widths);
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
        // 按 PDF 编码升序：TrueType 与 name-keyed CFF 为 GID，CID-keyed CFF 为 charset CID；
        // 宽度始终取原字体按旧 GID 的 advance（子集化不改变字形度量）
        var entries = group.UsedGlyphs.Keys
            .Select(gid => (Code: group.CodeOf(gid), Width: group.Font.GetWidthInThousandths(gid)))
            .OrderBy(e => e.Code)
            .ToArray();
        var sb = new StringBuilder("[");
        int i = 0;
        while (i < entries.Length)
        {
            ushort code = entries[i].Code;
            int width = entries[i].Width;
            int j = i + 1;
            while (j < entries.Length && entries[j].Code == code + (j - i) && entries[j].Width == width)
                j++;

            if (j - i == 1)
                sb.Append(code).Append(" [").Append(width).Append("] ");
            else
                sb.Append(code).Append(' ').Append(entries[j - 1].Code).Append(' ').Append(width).Append(' ');
            i = j;
        }
        return sb.Append(']').ToString();
    }

    private static byte[] BuildToUnicodeCMap(FontGroup group)
    {
        var entries = new List<(ushort Code, uint Unicode)>();
        foreach (ushort gid in group.UsedGlyphs.Keys)
        {
            ushort code = group.CodeOf(gid);
            if (code == 0) continue;
            uint unicode = group.UsedGlyphs[gid];
            if (unicode == 0 && group.Font.GlyphToUnicode.TryGetValue(gid, out uint mapped))
                unicode = mapped;
            if (unicode == 0 || unicode > 0x10FFFF) continue;
            entries.Add((code, unicode));
        }
        entries.Sort((a, b) => a.Code.CompareTo(b.Code));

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
                var (code, unicode) = entries[offset + i];
                byte[] utf16 = Encoding.BigEndianUnicode.GetBytes(char.ConvertFromUtf32((int)unicode));
                sb.Append('<').Append(code.ToString("X4", Inv)).Append("> <")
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

        // 合成斜体：字体自身没有斜体字形（如 SimHei / SimSun）时，用文本矩阵斜切模拟 Word/WPS 的仿斜体。
        // PDF 文本矩阵 [a b c d e f] 中 c 为 y 对 x 的耦合：c = tan(12°) ≈ 0.2126，字形顶部向右倾，
        // 基线（y=0）位置不变；TJ 字距仍沿 x 轴，文本抽取与 /ToUnicode 不受影响。
        string skew = text.Font.SyntheticItalic ? Fmt(SyntheticItalicSkew) : "0";
        // 合成粗体：字体自身没有粗体变体（如 SimHei / SimSun / 华文仿宋）时，用文本渲染模式 2
        // （填充+描边，ISO 32000-1 §9.3.6 表 106）模拟粗体：描边宽度取字号的固定比例，描边色与填充色一致。
        // 用 q ... Q 包裹，使 Tr（文本状态）与线宽/RG 在命令结束后自动恢复，不污染后续文本命令。
        bool syntheticBold = text.Font.SyntheticBold;
        if (syntheticBold) content.Append("q\n");
        content.Append("BT\n/F").Append(group.ResourceId).Append(' ')
            .Append(Fmt(text.FontSize)).Append(" Tf\n")
            .Append(Fmt(text.Color.R / 255.0)).Append(' ')
            .Append(Fmt(text.Color.G / 255.0)).Append(' ')
            .Append(Fmt(text.Color.B / 255.0)).Append(" rg\n");
        if (syntheticBold)
        {
            content.Append(Fmt(text.Color.R / 255.0)).Append(' ')
                .Append(Fmt(text.Color.G / 255.0)).Append(' ')
                .Append(Fmt(text.Color.B / 255.0)).Append(" RG\n")
                .Append(Fmt(text.FontSize * SyntheticBoldStrokeRatio)).Append(" w\n")
                .Append("2 Tr\n");
        }
        content.Append("1 0 ").Append(skew).Append(" 1 ")
            .Append(Fmt(text.X)).Append(' ').Append(Fmt(text.BaselineY)).Append(" Tm\n[");

        for (int i = 0; i < text.Glyphs.Count; i++)
        {
            var glyph = text.Glyphs[i];
            if (i > 0) content.Append(' ');
            content.Append('<').Append(group.CodeOf(glyph.GlyphId).ToString("X4", Inv)).Append('>');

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
        if (syntheticBold) content.Append("Q\n");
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

    /// <summary>
    /// 写入 PDF 大纲树（ISO 32000-1 §12.3.3）：按 Level 构造父子与兄弟链，
    /// /Count 为该节点下所有可见后代数量（全部展开），/Dest 复用页面对象的 /XYZ 显式目标。
    /// </summary>
    private int WriteOutlines(IReadOnlyList<PdfOutlineItem> items, IReadOnlyList<int> pageIds)
    {
        int rootId = AddObject(Array.Empty<byte>());
        int count = items.Count;
        int[] ids = new int[count];
        int[] parents = new int[count];
        var children = new List<int>?[count];
        var rootChildren = new List<int>();
        var stack = new List<(int Level, int Index)>();

        for (int i = 0; i < count; i++)
        {
            PdfOutlineItem item = items[i];
            if (string.IsNullOrWhiteSpace(item.Title))
                throw new ConversionException("PDF 大纲标题不能为空。");
            if (item.Destination.PageIndex < 0 || item.Destination.PageIndex >= pageIds.Count)
                throw new ConversionException("PDF 大纲目标页超出范围。");

            int level = Math.Max(0, item.Level);
            if (stack.Count > 0) level = Math.Min(level, stack[^1].Level + 1);
            while (stack.Count > 0 && stack[^1].Level >= level) stack.RemoveAt(stack.Count - 1);
            int parentIndex = stack.Count > 0 ? stack[^1].Index : -1;

            ids[i] = AddObject(Array.Empty<byte>());
            parents[i] = parentIndex;
            if (parentIndex < 0) rootChildren.Add(i);
            else (children[parentIndex] ??= new List<int>()).Add(i);
            stack.Add((level, i));
        }

        var descendantCounts = new int[count];
        for (int i = count - 1; i >= 0; i--)
        {
            if (children[i] is null) continue;
            int total = 0;
            foreach (int child in children[i]!)
                total += 1 + descendantCounts[child];
            descendantCounts[i] = total;
        }

        for (int i = 0; i < count; i++)
        {
            PdfOutlineItem item = items[i];
            var sb = new StringBuilder("<< /Title ");
            sb.Append(EncodePdfTextString(item.Title));
            sb.Append(" /Parent ").Append(parents[i] < 0 ? rootId : ids[parents[i]]).Append(" 0 R");
            List<int> siblings = parents[i] < 0 ? rootChildren : children[parents[i]]!;
            int pos = siblings.IndexOf(i);
            if (pos > 0) sb.Append(" /Prev ").Append(ids[siblings[pos - 1]]).Append(" 0 R");
            if (pos + 1 < siblings.Count) sb.Append(" /Next ").Append(ids[siblings[pos + 1]]).Append(" 0 R");
            if (children[i] is { Count: > 0 } kids)
                sb.Append(" /First ").Append(ids[kids[0]]).Append(" 0 R /Last ")
                    .Append(ids[kids[^1]]).Append(" 0 R");
            sb.Append(" /Count ").Append(descendantCounts[i].ToString(Inv));
            sb.Append(" /Dest [").Append(pageIds[item.Destination.PageIndex]).Append(" 0 R /XYZ ")
                .Append(Fmt(item.Destination.X)).Append(' ').Append(Fmt(item.Destination.Y)).Append(" 0] >>");
            _objects[ids[i] - 1] = Encoding.Latin1.GetBytes(sb.ToString());
        }

        var root = new StringBuilder("<< /Type /Outlines");
        if (rootChildren.Count > 0)
            root.Append(" /First ").Append(ids[rootChildren[0]]).Append(" 0 R /Last ")
                .Append(ids[rootChildren[^1]]).Append(" 0 R");
        root.Append(" /Count ").Append(count.ToString(Inv)).Append(" >>");
        _objects[rootId - 1] = Encoding.Latin1.GetBytes(root.ToString());
        return rootId;
    }

    /// <summary>PDF 大纲标题编码：ASCII 用字面串，含中文等非 ASCII 用 UTF-16BE + BOM 十六进制串。</summary>
    private static string EncodePdfTextString(string value)
    {
        bool asciiOnly = true;
        foreach (char c in value)
        {
            if (c < 32 || c > 126) { asciiOnly = false; break; }
        }
        if (asciiOnly)
        {
            var literal = new StringBuilder("(");
            foreach (char c in value)
            {
                if (c == '\\' || c == '(' || c == ')') literal.Append('\\');
                literal.Append(c);
            }
            return literal.Append(')').ToString();
        }
        // ISO 32000-1 §7.9.2.2：UTF-16BE 文本串以 FEFF BOM 前缀标识字节序
        byte[] bytes = Encoding.BigEndianUnicode.GetBytes(value);
        var hex = new StringBuilder("<FEFF");
        foreach (byte b in bytes) hex.Append(b.ToString("X2", Inv));
        return hex.Append('>').ToString();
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
        /// <summary>CFF 字体的旧 GID→PDF 编码（name-keyed 为新 GID，CID-keyed 为 charset CID）；TrueType 为 null（恒等）。</summary>
        public Dictionary<ushort, ushort>? CodeByGlyph { get; set; }

        public ushort CodeOf(ushort glyphId)
        {
            if (CodeByGlyph is null) return glyphId;
            if (!CodeByGlyph.TryGetValue(glyphId, out ushort code))
                throw new ConversionException("CFF 字形缺少 PDF 编码映射。");
            return code;
        }
    }

    private sealed class ImageGroup
    {
        public required PdfImageSource Source { get; init; }
        public int ResourceId { get; set; }
        public int ObjectId { get; set; }
    }
}

using System.IO.Compression;
using System.Text;

namespace Transtopdf.Tests;

/// <summary>可选的主题/母版/版式与外部关系（均写入最小合法 OOXML 部件）。</summary>
internal sealed record RawPackageOptions(
    string? ThemeXml = null,
    string? MasterXml = null,
    string? LayoutXml = null,
    string? SlideColorMapOvrXml = null,
    string? ExtraSlideRels = null);

/// <summary>
/// 构造最小可用 PPTX 包（[Content_Types].xml + _rels/.rels + ppt/presentation.xml + slides），
/// 用于直接写入原始 PresentationML/DrawingML XML（形状、文本框、图片、背景）并测试
/// PptxParser / PptxLayoutEngine / PptxConverter。不依赖 OpenXml SDK 强类型拼装，便于精确控制 XML。
/// </summary>
internal static class RawPptx
{
    private const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string SlideNamespaces = $"xmlns:p=\"{P}\" xmlns:a=\"{A}\" xmlns:r=\"{R}\"";

    /// <summary>单张幻灯片：ShapesXml 为 p:spTree 内的形状元素；BackgroundXml 为 p:cSld 内的 p:bg 等节点。</summary>
    internal sealed record RawSlide(string ShapesXml, bool Hidden = false, string? BackgroundXml = null);

    /// <summary>构造单页 PPTX（默认 720×540 pt，即 10×7.5 英寸）。pngBytes 非空时加入 ppt/media/image1.png，幻灯片 rId1 指向它。</summary>
    public static MemoryStream Build(string shapesXml, double widthPt = 720, double heightPt = 540,
        byte[]? pngBytes = null, string? backgroundXml = null, RawPackageOptions? options = null)
        => Build(new[] { new RawSlide(shapesXml, BackgroundXml: backgroundXml) }, widthPt, heightPt, pngBytes, options);

    public static MemoryStream Build(IReadOnlyList<RawSlide> slides, double widthPt = 720, double heightPt = 540,
        byte[]? pngBytes = null, RawPackageOptions? options = null)
    {
        bool hasStyleParts = options?.ThemeXml is not null || options?.MasterXml is not null || options?.LayoutXml is not null;
        string themeXml = options?.ThemeXml is not null ? WrapTheme(options.ThemeXml) : string.Empty;
        string masterXml = options?.MasterXml is not null ? WrapMaster(options.MasterXml) : DefaultMasterXml();
        string layoutXml = options?.LayoutXml is not null ? WrapLayout(options.LayoutXml) : DefaultLayoutXml();

        long cx = (long)Math.Round(widthPt * 12700);
        long cy = (long)Math.Round(heightPt * 12700);

        var contentTypes = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
        if (pngBytes is not null)
            contentTypes.Append("<Default Extension=\"png\" ContentType=\"image/png\"/>");
        contentTypes.Append("<Override PartName=\"/ppt/presentation.xml\" " +
            "ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml\"/>");
        if (hasStyleParts)
        {
            contentTypes.Append("<Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml\"/>");
            contentTypes.Append("<Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml\"/>");
            if (options?.ThemeXml is not null)
                contentTypes.Append("<Override PartName=\"/ppt/theme/theme1.xml\" " +
                    "ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
        }
        for (int i = 0; i < slides.Count; i++)
        {
            contentTypes.Append($"<Override PartName=\"/ppt/slides/slide{i + 1}.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>");
        }
        contentTypes.Append("</Types>");

        const string rootRels =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<Relationships xmlns=\"{PkgRelNs}\">" +
            "<Relationship Id=\"rId1\" " +
            "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" " +
            "Target=\"ppt/presentation.xml\"/>" +
            "</Relationships>";

        var presRels = new StringBuilder(
            $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{PkgRelNs}\">");
        var sldIds = new StringBuilder();
        for (int i = 0; i < slides.Count; i++)
        {
            presRels.Append($"<Relationship Id=\"rId{i + 1}\" Type=\"{RelNs}/slide\" Target=\"slides/slide{i + 1}.xml\"/>");
            sldIds.Append($"<p:sldId id=\"{256 + i}\" r:id=\"rId{i + 1}\"/>");
        }
        if (hasStyleParts)
            presRels.Append($"<Relationship Id=\"rId100\" Type=\"{RelNs}/slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/>");
        presRels.Append("</Relationships>");

        string masterIdLst = hasStyleParts
            ? "<p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId100\"/></p:sldMasterIdLst>"
            : string.Empty;
        string presentationXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<p:presentation {SlideNamespaces}>" +
            masterIdLst +
            $"<p:sldIdLst>{sldIds}</p:sldIdLst>" +
            $"<p:sldSz cx=\"{cx}\" cy=\"{cy}\"/>" +
            "<p:notesSz cx=\"6858000\" cy=\"9144000\"/>" +
            "</p:presentation>";

        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(zip, "[Content_Types].xml", contentTypes.ToString());
            WriteEntry(zip, "_rels/.rels", rootRels);
            WriteEntry(zip, "ppt/presentation.xml", presentationXml);
            WriteEntry(zip, "ppt/_rels/presentation.xml.rels", presRels.ToString());
            for (int i = 0; i < slides.Count; i++)
            {
                var slide = slides[i];
                string showAttr = slide.Hidden ? " show=\"0\"" : "";
                string slideXml =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<p:sld {SlideNamespaces}{showAttr}>" +
                    $"<p:cSld>{slide.BackgroundXml ?? string.Empty}{SpTree(slide.ShapesXml)}</p:cSld>" +
                    "</p:sld>";
                if (options?.SlideColorMapOvrXml is not null)
                    slideXml = slideXml.Replace("</p:cSld>", $"</p:cSld>{options.SlideColorMapOvrXml}");
                WriteEntry(zip, $"ppt/slides/slide{i + 1}.xml", slideXml);
                bool needSlideRels = pngBytes is not null || hasStyleParts || options?.ExtraSlideRels is not null;
                if (needSlideRels)
                {
                    var slideRels = new StringBuilder(
                        $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        $"<Relationships xmlns=\"{PkgRelNs}\">");
                    if (pngBytes is not null)
                        slideRels.Append($"<Relationship Id=\"rId1\" Type=\"{RelNs}/image\" Target=\"../media/image1.png\"/>");
                    if (hasStyleParts)
                        slideRels.Append($"<Relationship Id=\"rId99\" Type=\"{RelNs}/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>");
                    slideRels.Append(options?.ExtraSlideRels ?? string.Empty);
                    slideRels.Append("</Relationships>");
                    WriteEntry(zip, $"ppt/slides/_rels/slide{i + 1}.xml.rels", slideRels.ToString());
                }
            }
            if (hasStyleParts)
            {
                WriteEntry(zip, "ppt/slideMasters/slideMaster1.xml", masterXml);
                WriteEntry(zip, "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                    $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<Relationships xmlns=\"{PkgRelNs}\">" +
                    $"<Relationship Id=\"rId1\" Type=\"{RelNs}/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>" +
                    (options?.ThemeXml is not null
                        ? $"<Relationship Id=\"rId2\" Type=\"{RelNs}/theme\" Target=\"../theme/theme1.xml\"/>"
                        : string.Empty) +
                    "</Relationships>");
                WriteEntry(zip, "ppt/slideLayouts/slideLayout1.xml", layoutXml);
                WriteEntry(zip, "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                    $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<Relationships xmlns=\"{PkgRelNs}\">" +
                    $"<Relationship Id=\"rId1\" Type=\"{RelNs}/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/>" +
                    "</Relationships>");
                if (options?.ThemeXml is not null)
                    WriteEntry(zip, "ppt/theme/theme1.xml", themeXml);
            }
            if (pngBytes is not null)
                WriteBinaryEntry(zip, "ppt/media/image1.png", pngBytes);
        }
        stream.Position = 0;
        return stream;
    }

    private static string XmlHeader => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    private static string WrapTheme(string inner)
        => $"{XmlHeader}<a:theme xmlns:a=\"{A}\" name=\"Raw\"><a:themeElements>{inner}</a:themeElements></a:theme>";

    private static string WrapMaster(string inner)
        => $"{XmlHeader}<p:sldMaster {SlideNamespaces}>{inner}</p:sldMaster>";

    private static string WrapLayout(string inner)
        => $"{XmlHeader}<p:sldLayout {SlideNamespaces} type=\"blank\" preserve=\"1\">{inner}</p:sldLayout>";

    /// <summary>
    /// 完整且符合 schema 的主题内容（clrScheme / fontScheme / fmtScheme，fmtScheme 各列表不少于 3 项），
    /// 仅供需要生成"可被 Office/WPS 正常打开"的样本包时传入；测试用的精简主题仍由各测试自行提供。
    /// </summary>
    public const string OfficeThemeXml =
        "<a:clrScheme name=\"Office\">" +
        "<a:dk1><a:srgbClr val=\"000000\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>" +
        "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>" +
        "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>" +
        "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>" +
        "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>" +
        "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>" +
        "</a:clrScheme>" +
        "<a:fontScheme name=\"Office\">" +
        "<a:majorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>" +
        "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>" +
        "</a:fontScheme>" +
        "<a:fmtScheme name=\"Office\">" +
        "<a:fillStyleLst>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "</a:fillStyleLst>" +
        "<a:lnStyleLst>" +
        "<a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
        "<a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
        "<a:ln w=\"38100\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
        "</a:lnStyleLst>" +
        "<a:effectStyleLst>" +
        "<a:effectStyle><a:effectLst/></a:effectStyle>" +
        "<a:effectStyle><a:effectLst/></a:effectStyle>" +
        "<a:effectStyle><a:effectLst/></a:effectStyle>" +
        "</a:effectStyleLst>" +
        "<a:bgFillStyleLst>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
        "</a:bgFillStyleLst>" +
        "</a:fmtScheme>";

    private static string DefaultMasterXml()
        => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
           $"<p:sldMaster {SlideNamespaces}>" +
           "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
           "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" +
           "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>" +
           "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" " +
           "accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>" +
           "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" +
           "<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>" +
           "</p:sldMaster>";

    private static string DefaultLayoutXml()
        => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
           $"<p:sldLayout {SlideNamespaces} type=\"blank\" preserve=\"1\">" +
           "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
           "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" +
           "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>" +
           "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>" +
           "</p:sldLayout>";

    private static string SpTree(string shapesXml)
        => "<p:spTree>" +
           "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
           "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" +
           "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>" +
           shapesXml +
           "</p:spTree>";

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name);
        using var output = entry.Open();
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        output.Write(bytes, 0, bytes.Length);
    }

    private static void WriteBinaryEntry(ZipArchive zip, string name, byte[] content)
    {
        var entry = zip.CreateEntry(name);
        using var output = entry.Open();
        output.Write(content, 0, content.Length);
    }
}

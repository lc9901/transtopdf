using System.IO.Compression;
using System.Text;

namespace Transtopdf.Tests;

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
        byte[]? pngBytes = null, string? backgroundXml = null)
        => Build(new[] { new RawSlide(shapesXml, BackgroundXml: backgroundXml) }, widthPt, heightPt, pngBytes);

    public static MemoryStream Build(IReadOnlyList<RawSlide> slides, double widthPt = 720, double heightPt = 540,
        byte[]? pngBytes = null)
    {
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
        presRels.Append("</Relationships>");

        string presentationXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<p:presentation {SlideNamespaces}>" +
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
                WriteEntry(zip, $"ppt/slides/slide{i + 1}.xml", slideXml);
                if (pngBytes is not null)
                {
                    string slideRels =
                        $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        $"<Relationships xmlns=\"{PkgRelNs}\">" +
                        $"<Relationship Id=\"rId1\" Type=\"{RelNs}/image\" Target=\"../media/image1.png\"/>" +
                        "</Relationships>";
                    WriteEntry(zip, $"ppt/slides/_rels/slide{i + 1}.xml.rels", slideRels);
                }
            }
            if (pngBytes is not null)
                WriteBinaryEntry(zip, "ppt/media/image1.png", pngBytes);
        }
        stream.Position = 0;
        return stream;
    }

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

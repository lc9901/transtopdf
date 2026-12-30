using System.IO.Compression;
using System.Text;

namespace Transtopdf.Tests;

/// <summary>构造最小合法的 ODF ZIP 包用于确定性单元测试与视觉基线，不依赖办公软件。</summary>
internal static class RawOdf
{
    public const string NsDecl =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" " +
        "xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" " +
        "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
        "xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" " +
        "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" " +
        "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" " +
        "xmlns:xlink=\"http://www.w3.org/1999/xlink\" " +
        "xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" " +
        "xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\"";

    public static MemoryStream Build(string mimeType, string contentXml, string? stylesXml = null,
        IReadOnlyDictionary<string, byte[]>? pictures = null)
    {
        var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            var mime = zip.CreateEntry("mimetype", CompressionLevel.NoCompression);
            using (var sw = new StreamWriter(mime.Open(), new UTF8Encoding(false))) sw.Write(mimeType);

            Add(zip, "content.xml", contentXml);
            if (stylesXml is not null) Add(zip, "styles.xml", stylesXml);
            if (pictures is not null)
                foreach (var kv in pictures) Add(zip, kv.Key, kv.Value);
        }
        ms.Position = 0;
        return ms;
    }

    public static string WrapContent(string bodyXml, string automaticStyles = "", string fontFaces = "")
        => $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
           $"<office:document-content {NsDecl} office:version=\"1.2\">" +
           $"{fontFaces}<office:automatic-styles>{automaticStyles}</office:automatic-styles>" +
           $"<office:body>{bodyXml}</office:body></office:document-content>";

    public static string WrapStyles(string automaticStyles = "", string masterStyles = "",
        string namedStyles = "", string fontFaces = "")
        => $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
           $"<office:document-styles {NsDecl} office:version=\"1.2\">" +
           $"{fontFaces}<office:styles>{namedStyles}</office:styles>" +
           $"<office:automatic-styles>{automaticStyles}</office:automatic-styles>" +
           $"<office:master-styles>{masterStyles}</office:master-styles></office:document-styles>";

    public const string A4PageLayout =
        "<style:page-layout style:name=\"pm1\">" +
        "<style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\" " +
        "fo:margin-left=\"2cm\" fo:margin-right=\"2cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\"/>" +
        "</style:page-layout>";

    private static void Add(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name);
        using var sw = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        sw.Write(content);
    }

    private static void Add(ZipArchive zip, string name, byte[] data)
    {
        var entry = zip.CreateEntry(name);
        using var stream = entry.Open();
        stream.Write(data, 0, data.Length);
    }
}

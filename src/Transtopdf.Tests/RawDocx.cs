using System.IO.Compression;
using System.Text;

namespace Transtopdf.Tests;

/// <summary>
/// 构造最小可用 DOCX 包（[Content_Types].xml + _rels/.rels + word/document.xml），
/// 用于直接写入 DrawingML 文本框、VML textbox、wp:anchor 等 OpenXml SDK 强类型不易拼装的 XML。
/// 可选附加 word/footnotes.xml、word/endnotes.xml、word/settings.xml 及对应关系，
/// 供脚注/尾注解析测试使用；参数为对应 XML 部件的完整文本（含根节点）。
/// </summary>
internal static class RawDocx
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Namespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
        "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" " +
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
        "xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
        "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" " +
        "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\"";

    /// <summary>
    /// 构造最小包。sectionPropsXml 为追加到末尾 w:sectPr 内的原始 XML
    /// （如分栏 &lt;w:cols w:num="2" w:space="720"/&gt;），用于覆盖默认的 A4 纵向单栏节属性。
    /// </summary>
    public static MemoryStream Build(string bodyXml, string? footnotesXml = null,
        string? endnotesXml = null, string? settingsXml = null, string? sectionPropsXml = null,
        string? stylesXml = null, string? themeXml = null, string? footerXml = null,
        string? headerXml = null, string? fontTableXml = null)
    {
        // footerXml 非空时给所有 sectPr（含内联分节符与末尾节）挂同一页脚部件，便于验证各节页码格式。
        string footerRef = footerXml is not null
            ? "<w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/>" : "";
        string body = footerXml is not null
            ? bodyXml.Replace("<w:sectPr>", "<w:sectPr>" + footerRef, StringComparison.Ordinal)
            : bodyXml;
        string documentXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<w:document {Namespaces}><w:body>{body}" +
            "<w:sectPr>" + footerRef + "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" " +
            "w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
            (sectionPropsXml ?? "") +
            "</w:sectPr>" +
            "</w:body></w:document>";

        var contentTypes = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/word/document.xml\" " +
            "ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>");
        if (footnotesXml is not null)
            contentTypes.Append("<Override PartName=\"/word/footnotes.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/>");
        if (endnotesXml is not null)
            contentTypes.Append("<Override PartName=\"/word/endnotes.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml\"/>");
        if (settingsXml is not null)
            contentTypes.Append("<Override PartName=\"/word/settings.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>");
        if (stylesXml is not null)
            contentTypes.Append("<Override PartName=\"/word/styles.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>");
        if (themeXml is not null)
            contentTypes.Append("<Override PartName=\"/word/theme/theme1.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.theme+xml\"/>");
        if (footerXml is not null)
            contentTypes.Append("<Override PartName=\"/word/footer1.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>");
        if (headerXml is not null)
            contentTypes.Append("<Override PartName=\"/word/header1.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>");
        if (fontTableXml is not null)
            contentTypes.Append("<Override PartName=\"/word/fontTable.xml\" ContentType=\"" +
                "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml\"/>");
        contentTypes.Append("</Types>");

        const string rootRels =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" " +
            "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" " +
            "Target=\"word/document.xml\"/>" +
            "</Relationships>";

        var documentRels = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        int rid = 1;
        void AddRel(string part, string type)
        {
            documentRels.Append($"<Relationship Id=\"rId{rid++}\" Type=\"{RelNs}/{type}\" Target=\"{part}\"/>");
        }
        if (footnotesXml is not null) AddRel("footnotes.xml", "footnotes");
        if (endnotesXml is not null) AddRel("endnotes.xml", "endnotes");
        if (settingsXml is not null) AddRel("settings.xml", "settings");
        if (stylesXml is not null) AddRel("styles.xml", "styles");
        if (themeXml is not null) AddRel("theme/theme1.xml", "theme");
        if (footerXml is not null)
            documentRels.Append("<Relationship Id=\"rIdFooter\" Type=\"" + RelNs +
                "/footer\" Target=\"footer1.xml\"/>");
        if (headerXml is not null)
            documentRels.Append("<Relationship Id=\"rIdHeader\" Type=\"" + RelNs +
                "/header\" Target=\"header1.xml\"/>");
        if (fontTableXml is not null) AddRel("fontTable.xml", "fontTable");
        documentRels.Append("</Relationships>");

        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(zip, "[Content_Types].xml", contentTypes.ToString());
            WriteEntry(zip, "_rels/.rels", rootRels);
            WriteEntry(zip, "word/document.xml", documentXml);
            if (footnotesXml is not null) WriteEntry(zip, "word/footnotes.xml", footnotesXml);
            if (endnotesXml is not null) WriteEntry(zip, "word/endnotes.xml", endnotesXml);
            if (settingsXml is not null) WriteEntry(zip, "word/settings.xml", settingsXml);
            if (stylesXml is not null) WriteEntry(zip, "word/styles.xml", stylesXml);
            if (themeXml is not null) WriteEntry(zip, "word/theme/theme1.xml", themeXml);
            if (footerXml is not null) WriteEntry(zip, "word/footer1.xml", footerXml);
            if (headerXml is not null) WriteEntry(zip, "word/header1.xml", headerXml);
            if (fontTableXml is not null) WriteEntry(zip, "word/fontTable.xml", fontTableXml);
            if (footnotesXml is not null || endnotesXml is not null || settingsXml is not null ||
                stylesXml is not null || themeXml is not null || footerXml is not null ||
                headerXml is not null || fontTableXml is not null)
                WriteEntry(zip, "word/_rels/document.xml.rels", documentRels.ToString());
        }
        stream.Position = 0;
        return stream;
    }

    /// <summary>脚注/尾注部件根节点通用命名空间声明（含 w/r）。</summary>
    public const string NoteNamespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name);
        using var output = entry.Open();
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        output.Write(bytes, 0, bytes.Length);
    }
}

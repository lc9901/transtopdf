using System.IO.Compression;
using System.Text;

namespace Transtopdf.Tests;

/// <summary>可选的样式表、共享字符串与工作簿级节点（均写入最小合法 OOXML 部件）。</summary>
internal sealed record RawXlsxOptions(
    string? StylesXml = null,
    string? SharedStringsXml = null,
    string? WorkbookPrXml = null,
    string? DefinedNamesXml = null,
    string? DrawingXml = null,
    byte[]? ImageBytes = null);

/// <summary>一张原始工作表：SheetXml 为 x:worksheet 内的子元素（sheetData、cols、mergeCells 等）。</summary>
internal sealed record RawXlsxSheet(
    string Name,
    string SheetXml,
    bool Hidden = false,
    string? PrintAreaRef = null);

/// <summary>
/// 构造最小可用 XLSX 包（[Content_Types].xml + _rels/.rels + xl/workbook.xml + styles + worksheets），
/// 便于直接写原始 SpreadsheetML XML 测试 XlsxParser / XlsxLayoutEngine / XlsxConverter。
/// </summary>
internal static class RawXlsx
{
    private const string X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    public static MemoryStream Build(string sheetXml, RawXlsxOptions? options = null)
        => Build(new[] { new RawXlsxSheet("Sheet1", sheetXml) }, options);

    public static MemoryStream Build(IReadOnlyList<RawXlsxSheet> sheets, RawXlsxOptions? options = null)
    {
        bool hasSharedStrings = options?.SharedStringsXml is not null;
        var contentTypes = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/xl/workbook.xml\" " +
            "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
            "<Override PartName=\"/xl/styles.xml\" " +
            "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
        if (hasSharedStrings)
            contentTypes.Append("<Override PartName=\"/xl/sharedStrings.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
        bool hasDrawing = options?.DrawingXml is not null;
        if (options?.ImageBytes is not null)
            contentTypes.Append("<Default Extension=\"png\" ContentType=\"image/png\"/>");
        if (hasDrawing)
            contentTypes.Append("<Override PartName=\"/xl/drawings/drawing1.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>");
        for (int i = 0; i < sheets.Count; i++)
            contentTypes.Append($"<Override PartName=\"/xl/worksheets/sheet{i + 1}.xml\" " +
                "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
        contentTypes.Append("</Types>");

        string rootRels =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<Relationships xmlns=\"{PkgRelNs}\">" +
            "<Relationship Id=\"rId1\" " +
            $"Type=\"{R}/officeDocument\" Target=\"xl/workbook.xml\"/>" +
            "</Relationships>";

        var wbRels = new StringBuilder(
            $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{PkgRelNs}\">");
        var sheetEls = new StringBuilder();
        var definedNames = new StringBuilder();
        for (int i = 0; i < sheets.Count; i++)
        {
            var sheet = sheets[i];
            int rId = i + 1;
            wbRels.Append($"<Relationship Id=\"rId{rId}\" Type=\"{R}/worksheet\" Target=\"worksheets/sheet{i + 1}.xml\"/>");
            string state = sheet.Hidden ? " state=\"hidden\"" : "";
            sheetEls.Append($"<sheet name=\"{Escape(sheet.Name)}\" sheetId=\"{rId}\" r:id=\"rId{rId}\"{state}/>");
            if (!string.IsNullOrWhiteSpace(sheet.PrintAreaRef))
                definedNames.Append($"<definedName name=\"_xlnm.Print_Area\" localSheetId=\"{i}\">{Escape(sheet.PrintAreaRef!)}</definedName>");
        }
        wbRels.Append($"<Relationship Id=\"rId100\" Type=\"{R}/styles\" Target=\"styles.xml\"/>");
        if (hasSharedStrings)
            wbRels.Append($"<Relationship Id=\"rId101\" Type=\"{R}/sharedStrings\" Target=\"sharedStrings.xml\"/>");
        wbRels.Append("</Relationships>");

        if (options?.DefinedNamesXml is not null) definedNames.Append(options.DefinedNamesXml);
        string workbookXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<workbook xmlns=\"{X}\" xmlns:r=\"{R}\">" +
            (options?.WorkbookPrXml ?? string.Empty) +
            $"<sheets>{sheetEls}</sheets>" +
            (definedNames.Length > 0 ? $"<definedNames>{definedNames}</definedNames>" : string.Empty) +
            "</workbook>";

        string stylesXml = options?.StylesXml ?? DefaultStylesXml();
        string sstXml = options?.SharedStringsXml ?? string.Empty;

        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(zip, "[Content_Types].xml", contentTypes.ToString());
            Write(zip, "_rels/.rels", rootRels);
            Write(zip, "xl/workbook.xml", workbookXml);
            Write(zip, "xl/_rels/workbook.xml.rels", wbRels.ToString());
            Write(zip, "xl/styles.xml", stylesXml);
            if (hasSharedStrings) Write(zip, "xl/sharedStrings.xml", sstXml);
            for (int i = 0; i < sheets.Count; i++)
            {
                string ws =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<worksheet xmlns=\"{X}\" xmlns:r=\"{R}\">{sheets[i].SheetXml}</worksheet>";
                Write(zip, $"xl/worksheets/sheet{i + 1}.xml", ws);
            }
            if (hasDrawing)
            {
                Write(zip, "xl/drawings/drawing1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" " +
                    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    $"xmlns:r=\"{R}\">" +
                    options!.DrawingXml + "</xdr:wsDr>");
                Write(zip, "xl/worksheets/_rels/sheet1.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<Relationships xmlns=\"{PkgRelNs}\">" +
                    $"<Relationship Id=\"rId1\" Type=\"{R}/drawing\" Target=\"../drawings/drawing1.xml\"/>" +
                    "</Relationships>");
                if (options.ImageBytes is not null)
                {
                    Write(zip, "xl/drawings/_rels/drawing1.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        $"<Relationships xmlns=\"{PkgRelNs}\">" +
                        $"<Relationship Id=\"rId1\" Type=\"{R}/image\" Target=\"../media/image1.png\"/>" +
                        "</Relationships>");
                    WriteBytes(zip, "xl/media/image1.png", options.ImageBytes);
                }
            }
        }
        stream.Position = 0;
        return stream;
    }

    private static string DefaultStylesXml() =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        $"<styleSheet xmlns=\"{X}\">" +
        "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
        "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>" +
        "<fill><patternFill patternType=\"gray125\"/></fill></fills>" +
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
        "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>" +
        "</styleSheet>";

    private static void Write(ZipArchive zip, string path, string content)
    {
        var entry = zip.CreateEntry(path);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static void WriteBytes(ZipArchive zip, string path, byte[] content)
    {
        var entry = zip.CreateEntry(path);
        using var stream = entry.Open();
        stream.Write(content, 0, content.Length);
    }

    private static string Escape(string value)
        => value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
               .Replace("\"", "&quot;");
}

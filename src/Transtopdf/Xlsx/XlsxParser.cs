using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Transtopdf.Core;

namespace Transtopdf.Xlsx;

/// <summary>
/// XLSX 包解析入口：ZIP 安全校验后经 OpenXml 关系读取 workbook / styles / sharedStrings / worksheet，
/// 产出与几何无关的 WorkbookModel（3.1 范围）。
/// </summary>
internal static class XlsxParser
{
    internal static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    private const int MaxCol = 16384;
    private const int MaxRow = 1048576;
    private const double PointsPerInch = 72.0;
    private const double EmuPerPoint = 12700.0;

    public static WorkbookModel Parse(Stream xlsx, ConversionOptions options, WarningSink warnings)
    {
        if (xlsx is null) throw new ArgumentNullException(nameof(xlsx));
        if (options is null) throw new ArgumentNullException(nameof(options));

        byte[] packageBytes = ReadBounded(xlsx, options);
        ValidateZip(packageBytes, options);

        using var ms = new MemoryStream(packageBytes, writable: false);
        using var package = SpreadsheetDocument.Open(ms, false);
        var workbookPart = package.WorkbookPart
            ?? throw new ConversionException("XLSX 缺少工作簿部件 xl/workbook.xml。");
        var wbRoot = LoadPart(workbookPart)?.Root;
        if (wbRoot is null || wbRoot.Name != X + "workbook")
            throw new ConversionException("XLSX 工作簿部件为空或格式无效。");

        var styles = ParseStyles(workbookPart.WorkbookStylesPart, warnings);
        var sharedStrings = ParseSharedStrings(workbookPart.SharedStringTablePart, warnings);
        bool date1904 = Attr(wbRoot.Element(X + "workbookPr"), "date1904") is "1" or "true";
        var model = new WorkbookModel { Date1904 = date1904, Styles = styles };

        // definedNames 中 Print_Area / Print_Titles 按 localSheetId 挂到对应工作表
        var printAreas = new Dictionary<int, string>();
        var printTitles = new Dictionary<int, string>();
        foreach (var dn in wbRoot.Element(X + "definedNames")?.Elements(X + "definedName")
                 ?? Enumerable.Empty<XElement>())
        {
            string? name = Attr(dn, "name");
            if (name != "_xlnm.Print_Area" && name != "_xlnm.Print_Titles") continue;
            int localSheetId = (int)AttrDouble(dn, "localSheetId");
            string? value = dn.Value?.Trim();
            if (string.IsNullOrEmpty(value)) continue;
            if (name == "_xlnm.Print_Area") printAreas[localSheetId] = value;
            else printTitles[localSheetId] = value;
        }

        int sheetIndex = 0;
        foreach (var sheet in wbRoot.Element(X + "sheets")?.Elements(X + "sheet") ?? Enumerable.Empty<XElement>())
        {
            string name = Attr(sheet, "name") ?? $"Sheet{sheetIndex + 1}";
            string state = Attr(sheet, "state") ?? "visible";
            if (state != "visible")
            {
                warnings.Add($"已跳过隐藏工作表（{name}，state={state}）。");
                sheetIndex++;
                continue;
            }
            string? rId = Attr(sheet, R + "id");
            WorksheetPart? wsPart = null;
            if (!string.IsNullOrEmpty(rId))
            {
                try { wsPart = workbookPart.GetPartById(rId) as WorksheetPart; }
                catch (Exception ex) when (ex is ArgumentOutOfRangeException or KeyNotFoundException or InvalidOperationException)
                {
                    wsPart = null;
                }
            }
            if (wsPart is null)
            {
                warnings.Add($"无法解析工作表关系（{name}），已跳过。");
                sheetIndex++;
                continue;
            }
            var ws = ParseWorksheet(wsPart, sheetIndex, name, styles, sharedStrings,
                printAreas.GetValueOrDefault(sheetIndex), printTitles.GetValueOrDefault(sheetIndex),
                options, warnings);
            if (ws is not null) model.Sheets.Add(ws);
            sheetIndex++;
        }

        if (model.Sheets.Count == 0)
            throw new ConversionException("XLSX 不包含可导出的工作表。");
        return model;
    }

    // ---------------- 样式表 ----------------

    private static StyleTable ParseStyles(WorkbookStylesPart? part, WarningSink warnings)
    {
        var table = new StyleTable();
        var root = LoadPart(part)?.Root;
        if (root is null || root.Name != X + "styleSheet")
        {
            warnings.Add("XLSX 缺少样式表（xl/styles.xml），按默认样式绘制。");
            table.CellXfs.Add(new CellStyleModel());
            return table;
        }

        foreach (var nf in root.Element(X + "numFmts")?.Elements(X + "numFmt") ?? Enumerable.Empty<XElement>())
        {
            int id = (int)AttrDouble(nf, "numFmtId", -1);
            if (id >= 0) table.CustomNumFmts[id] = Attr(nf, "formatCode") ?? string.Empty;
        }

        var fonts = new List<FontStyle>();
        foreach (var font in root.Element(X + "fonts")?.Elements(X + "font") ?? Enumerable.Empty<XElement>())
            fonts.Add(ParseFont(font));
        if (fonts.Count == 0) fonts.Add(new FontStyle());

        var fills = new List<PdfColor?>();
        int fillIndex = 0;
        foreach (var fill in root.Element(X + "fills")?.Elements(X + "fill") ?? Enumerable.Empty<XElement>())
        {
            PdfColor? color = null;
            // 索引 0/1 为保留值：0 无填充，1 gray125
            if (fillIndex >= 2)
            {
                var pattern = fill.Element(X + "patternFill");
                string type = Attr(pattern, "patternType") ?? "none";
                if (type != "none")
                {
                    if (type != "solid")
                        warnings.Add("非纯色单元格填充（patternFill）按前景色近似。");
                    color = ParseColor(pattern?.Element(X + "fgColor"));
                }
            }
            fills.Add(color);
            fillIndex++;
        }

        var borders = new List<CellBorders>();
        foreach (var border in root.Element(X + "borders")?.Elements(X + "border") ?? Enumerable.Empty<XElement>())
        {
            borders.Add(new CellBorders(
                ParseBorder(border.Element(X + "left"), warnings),
                ParseBorder(border.Element(X + "right"), warnings),
                ParseBorder(border.Element(X + "top"), warnings),
                ParseBorder(border.Element(X + "bottom"), warnings)));
            if (Attr(border, "diagonalUp") is "1" or "true" || Attr(border, "diagonalDown") is "1" or "true")
                warnings.Add("单元格对角边框暂不支持，已忽略。");
        }

        foreach (var xf in root.Element(X + "cellXfs")?.Elements(X + "xf") ?? Enumerable.Empty<XElement>())
        {
            int numFmtId = (int)AttrDouble(xf, "numFmtId");
            int fontId = (int)AttrDouble(xf, "fontId");
            int fillId = (int)AttrDouble(xf, "fillId");
            int borderId = (int)AttrDouble(xf, "borderId");
            var align = xf.Element(X + "alignment");
            string? code = table.CustomNumFmts.GetValueOrDefault(numFmtId);
            table.CellXfs.Add(new CellStyleModel
            {
                NumFmtId = numFmtId,
                NumFmtCode = code,
                Font = fontId >= 0 && fontId < fonts.Count ? fonts[fontId] : new FontStyle(),
                Fill = fillId >= 0 && fillId < fills.Count ? fills[fillId] : null,
                Borders = borderId >= 0 && borderId < borders.Count ? borders[borderId] : CellBorders.Empty,
                Alignment = new CellAlignment(
                    Attr(align, "horizontal"),
                    Attr(align, "vertical"),
                    Attr(align, "wrapText") is "1" or "true",
                    Attr(align, "shrinkToFit") is "1" or "true",
                    (int)AttrDouble(align, "indent"),
                    (int)AttrDouble(align, "textRotation")),
            });
        }
        if (table.CellXfs.Count == 0)
            table.CellXfs.Add(new CellStyleModel());

        // dxfs：条件格式差异样式，纯色背景取 bgColor（与 cellXfs 的 fgColor 约定不同）
        foreach (var dxf in root.Element(X + "dxfs")?.Elements(X + "dxf") ?? Enumerable.Empty<XElement>())
        {
            var pattern = dxf.Element(X + "fill")?.Element(X + "patternFill");
            PdfColor? fill = pattern is null
                ? null
                : ParseColor(pattern.Element(X + "bgColor")) ?? ParseColor(pattern.Element(X + "fgColor"));
            PdfColor? fontColor = ParseColor(dxf.Element(X + "font")?.Element(X + "color"));
            table.Dxfs.Add(new DxfStyle(fill, fontColor));
        }
        return table;
    }

    private static FontStyle ParseFont(XElement font)
    {
        double size = AttrDouble(font.Element(X + "sz"), "val", 11);
        if (size <= 0) size = 11;
        return new FontStyle(
            Attr(font.Element(X + "name"), "val"),
            size,
            font.Element(X + "b") is not null && ParseOnOff(font.Element(X + "b")),
            font.Element(X + "i") is not null && ParseOnOff(font.Element(X + "i")),
            font.Element(X + "u") is not null && Attr(font.Element(X + "u"), "val") != "none",
            font.Element(X + "strike") is not null && ParseOnOff(font.Element(X + "strike")),
            ParseColor(font.Element(X + "color")));
    }

    private static CellBorder? ParseBorder(XElement? side, WarningSink warnings)
    {
        if (side is null) return null;
        string style = Attr(side, "style") ?? "none";
        if (style == "none") return null;
        double width = style switch
        {
            "hair" => 0.25,
            "thin" or "dashed" or "dotted" or "dashDot" or "dashDotDot" or "slash" or "mediumDashDot" or "mediumDashed" => 0.5,
            "medium" or "double" or "mediumDashDotDot" => 1.5,
            "thick" => 2.5,
            _ => 0.5,
        };
        if (style == "double") warnings.Add("双线单元格边框（double）按单线近似。");
        if (style is "dashed" or "dotted" or "dashDot" or "dashDotDot")
            warnings.Add("虚线/点线单元格边框按实线近似。");
        return new CellBorder(width, ParseColor(side.Element(X + "color")) ?? PdfColor.Black);
    }

    private static PdfColor? ParseColor(XElement? element)
    {
        if (element is null) return null;
        string? rgb = Attr(element, "rgb");
        if (!string.IsNullOrWhiteSpace(rgb) && rgb.Length >= 6)
            return ParseHexColor(rgb[^6..]);
        string? indexed = Attr(element, "indexed");
        if (indexed is "64" or "0") return null; // 自动/无颜色
        return null;
    }

    private static bool ParseOnOff(XElement? element)
    {
        string? val = Attr(element, "val");
        return val is null || val is "1" or "true" or "on";
    }

    // ---------------- 共享字符串 ----------------

    private static List<string> ParseSharedStrings(SharedStringTablePart? part, WarningSink warnings)
    {
        var list = new List<string>();
        var root = LoadPart(part)?.Root;
        if (root is null || root.Name != X + "sst") return list;
        foreach (var si in root.Elements(X + "si"))
        {
            // x:si 可能是 x:t 或若干 x:r/x:t，必须按文档顺序拼接富文本
            var sb = new StringBuilder();
            foreach (var t in si.Descendants(X + "t")) sb.Append(t.Value);
            list.Add(sb.ToString());
        }
        return list;
    }

    // ---------------- 工作表 ----------------

    private static SheetModel? ParseWorksheet(WorksheetPart part, int index, string name,
        StyleTable styles, List<string> sharedStrings, string? printArea, string? printTitles,
        ConversionOptions options, WarningSink warnings)
    {
        var root = LoadPart(part)?.Root;
        if (root is null || root.Name != X + "worksheet")
        {
            warnings.Add($"工作表部件为空或格式无效（{name}），已跳过。");
            return null;
        }
        var fmt = root.Element(X + "sheetFormatPr");
        double defaultWidth = AttrDouble(fmt, "defaultColWidth", 8.43);
        double defaultHeight = AttrDouble(fmt, "defaultRowHeight", 15);
        if (defaultWidth <= 0) defaultWidth = 8.43;
        if (defaultHeight <= 0) defaultHeight = 15;

        var sheet = new SheetModel
        {
            Name = name,
            Index = index,
            DefaultColWidth = defaultWidth,
            DefaultRowHeight = defaultHeight,
            PrintArea = printArea,
        };
        ParsePageSetup(root, sheet.PageSetup, warnings);
        if (!string.IsNullOrWhiteSpace(printTitles))
            ParsePrintTitles(printTitles!, sheet, warnings);

        foreach (var col in root.Element(X + "cols")?.Elements(X + "col") ?? Enumerable.Empty<XElement>())
        {
            int min = (int)AttrDouble(col, "min", 1);
            int max = (int)AttrDouble(col, "max", min);
            if (min < 1 || max > MaxCol || max < min)
            {
                warnings.Add($"列定义范围无效（{min}..{max}），已忽略。");
                continue;
            }
            sheet.Columns.Add(new ColumnRange(min, max, AttrDouble(col, "width", defaultWidth),
                Attr(col, "hidden") is "1" or "true"));
        }

        int lastRow = 0, lastCol = 0;
        int cellCount = 0;
        const int maxCells = 500_000;
        foreach (var rowEl in root.Element(X + "sheetData")?.Elements(X + "row") ?? Enumerable.Empty<XElement>())
        {
            int r = (int)AttrDouble(rowEl, "r", lastRow + 1);
            if (r < 1 || r > MaxRow)
            {
                warnings.Add($"行号 {r} 超出允许范围，已跳过。");
                continue;
            }
            double h = AttrDouble(rowEl, "ht", defaultHeight);
            if (h <= 0) h = defaultHeight;
            sheet.Rows[r] = new RowModel
            {
                Index = r,
                Height = h,
                Hidden = Attr(rowEl, "hidden") is "1" or "true",
            };
            lastRow = Math.Max(lastRow, r);
            int c = 0;
            foreach (var cellEl in rowEl.Elements(X + "c"))
            {
                string? refText = Attr(cellEl, "r");
                int row, col;
                if (!string.IsNullOrEmpty(refText))
                {
                    if (!TryParseCellRef(refText, out row, out col))
                    {
                        warnings.Add($"单元格引用 {refText} 无效或越界，已跳过。");
                        continue;
                    }
                }
                else
                {
                    row = r;
                    col = c + 1;
                }
                if (col > MaxCol)
                {
                    warnings.Add($"单元格列号 {col} 超出允许范围，已跳过。");
                    continue;
                }
                c = col;
                lastRow = Math.Max(lastRow, row);
                lastCol = Math.Max(lastCol, col);
                if (++cellCount > maxCells)
                    throw new ConversionException("XLSX 单元格数量超过安全上限。");
                sheet.Cells[(row, col)] = ParseCell(cellEl, row, col, styles, sharedStrings, warnings);
            }
        }
        sheet.MaxRow = Math.Max(sheet.MaxRow, lastRow);
        sheet.MaxCol = Math.Max(sheet.MaxCol, lastCol);

        foreach (var merge in root.Element(X + "mergeCells")?.Elements(X + "mergeCell") ?? Enumerable.Empty<XElement>())
        {
            string? refText = Attr(merge, "ref");
            if (string.IsNullOrEmpty(refText) || !TryParseRange(refText, out int r1, out int r2, out int c1, out int c2))
            {
                warnings.Add($"合并单元格区域 {refText} 无效或越界，已跳过。");
                continue;
            }
            sheet.Merges.Add(new MergedRange(r1, r2, c1, c2));
            sheet.MaxRow = Math.Max(sheet.MaxRow, r2);
            sheet.MaxCol = Math.Max(sheet.MaxCol, c2);
        }
        if (sheet.MaxRow == 0) sheet.MaxRow = 1;
        if (sheet.MaxCol == 0) sheet.MaxCol = 1;

        if (root.Element(X + "drawing") is { } drawingRef)
            ParseDrawings(part, drawingRef, sheet, options, warnings);
        ParseConditionalFormats(root, sheet, styles, warnings);
        return sheet;
    }

    // ---------------- 绘图对象（3.3 图片） ----------------

    private static void ParseDrawings(WorksheetPart part, XElement drawingRef, SheetModel sheet,
        ConversionOptions options, WarningSink warnings)
    {
        string? rId = Attr(drawingRef, R + "id");
        if (string.IsNullOrEmpty(rId)) return;
        DrawingsPart? drawingsPart;
        try
        {
            drawingsPart = part.GetPartById(rId!) as DrawingsPart;
        }
        catch (Exception ex) when (ex is ArgumentOutOfRangeException or KeyNotFoundException or InvalidOperationException)
        {
            drawingsPart = null;
        }
        if (drawingsPart is null)
        {
            warnings.Add("工作表绘图部件关系无效，已忽略绘图对象。");
            return;
        }
        var root = LoadPart(drawingsPart)?.Root;
        if (root is null || root.Name != Xdr + "wsDr")
        {
            warnings.Add("工作表绘图部件为空或格式无效，已忽略。");
            return;
        }

        long maxImageBytes = Math.Max(1024, Math.Min(options.MaxUncompressedEntryBytes, options.MaxTotalUncompressedBytes));

        PdfImageSource? ResolveImage(string? embedId)
        {
            if (string.IsNullOrEmpty(embedId)) return null;
            try
            {
                foreach (var pair in drawingsPart.Parts)
                {
                    if (pair.RelationshipId != embedId) continue;
                    if (pair.OpenXmlPart is ImagePart imagePart)
                    {
                        using var stream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
                        return PdfImageSource.TryCreate(ReadBounded(stream, maxImageBytes));
                    }
                }
            }
            catch (ConversionException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new ConversionException("读取工作表图片失败。", ex);
            }
            return null;
        }

        static bool TryReadMarker(XElement? marker, out int col, out int row, out double colOffPt, out double rowOffPt)
        {
            // xdr:from/xdr:to 的 col/colOff/row/rowOff 是子元素而非属性
            col = row = 0;
            colOffPt = rowOffPt = 0;
            if (marker is null) return false;
            double Elem(string name)
            {
                string? raw = marker.Element(Xdr + name)?.Value;
                return double.TryParse(raw, NumberStyles.Float, Inv, out double v) ? v : 0;
            }
            col = (int)Elem("col");
            row = (int)Elem("row");
            colOffPt = Elem("colOff") / EmuPerPoint;
            rowOffPt = Elem("rowOff") / EmuPerPoint;
            return col >= 0 && col < MaxCol && row >= 0 && row < MaxRow;
        }

        foreach (var anchor in root.Elements())
        {
            DrawingAnchorKind kind;
            int fromCol = 0, fromRow = 0, toCol = 0, toRow = 0;
            double fromColOff = 0, fromRowOff = 0, toColOff = 0, toRowOff = 0;
            double posX = 0, posY = 0, widthPt = 0, heightPt = 0;

            if (anchor.Name == Xdr + "twoCellAnchor")
            {
                kind = DrawingAnchorKind.TwoCell;
                if (!TryReadMarker(anchor.Element(Xdr + "from"), out fromCol, out fromRow, out fromColOff, out fromRowOff) ||
                    !TryReadMarker(anchor.Element(Xdr + "to"), out toCol, out toRow, out toColOff, out toRowOff))
                {
                    warnings.Add("工作表图片锚点缺少有效的 from/to 单元格，已跳过。");
                    continue;
                }
            }
            else if (anchor.Name == Xdr + "oneCellAnchor")
            {
                kind = DrawingAnchorKind.OneCell;
                var ext = anchor.Element(Xdr + "ext");
                if (!TryReadMarker(anchor.Element(Xdr + "from"), out fromCol, out fromRow, out fromColOff, out fromRowOff) ||
                    ext is null)
                {
                    warnings.Add("工作表图片锚点缺少有效的 from/ext，已跳过。");
                    continue;
                }
                widthPt = AttrDouble(ext, "cx") / EmuPerPoint;
                heightPt = AttrDouble(ext, "cy") / EmuPerPoint;
            }
            else if (anchor.Name == Xdr + "absoluteAnchor")
            {
                kind = DrawingAnchorKind.Absolute;
                var pos = anchor.Element(Xdr + "pos");
                var ext = anchor.Element(Xdr + "ext");
                if (pos is null || ext is null)
                {
                    warnings.Add("工作表图片绝对锚点缺少 pos/ext，已跳过。");
                    continue;
                }
                posX = AttrDouble(pos, "x") / EmuPerPoint;
                posY = AttrDouble(pos, "y") / EmuPerPoint;
                widthPt = AttrDouble(ext, "cx") / EmuPerPoint;
                heightPt = AttrDouble(ext, "cy") / EmuPerPoint;
            }
            else
            {
                continue; // 仅处理三种标准锚点
            }

            foreach (var child in anchor.Elements())
            {
                if (child.Name == Xdr + "pic")
                {
                    var blipFill = child.Element(Xdr + "blipFill");
                    string? embed = Attr(blipFill?.Element(A + "blip"), R + "embed");
                    ImageCrop? crop = null;
                    var srcRect = blipFill?.Element(A + "srcRect");
                    if (srcRect is not null)
                    {
                        // a:srcRect 四边为千分比（100000 = 100%），与 PPTX 裁剪规则一致
                        var candidate = new ImageCrop(
                            AttrDouble(srcRect, "l") / 100000.0,
                            AttrDouble(srcRect, "t") / 100000.0,
                            AttrDouble(srcRect, "r") / 100000.0,
                            AttrDouble(srcRect, "b") / 100000.0);
                        if (candidate.IsValid) crop = candidate;
                        else warnings.Add("工作表图片裁剪区域无效，已忽略裁剪。");
                    }
                    string name = Attr(child.Element(Xdr + "nvPicPr")?.Element(Xdr + "cNvPr"), "name") ?? "Picture";
                    var image = ResolveImage(embed);
                    if (image is null)
                    {
                        switch (options.ImageFallback)
                        {
                            case ImageFallbackPolicy.Throw:
                                throw new ConversionException("工作表包含无法解析或格式不支持的图片。");
                            default:
                                warnings.Add("工作表图片格式不支持或数据缺失（仅支持 JPEG/PNG），已跳过。");
                                break;
                        }
                        continue;
                    }
                    if (kind != DrawingAnchorKind.TwoCell && (widthPt <= 0 || heightPt <= 0))
                    {
                        warnings.Add("工作表图片锚点尺寸无效，已跳过。");
                        continue;
                    }
                    sheet.Drawings.Add(new DrawingAnchorModel(kind,
                        fromCol, fromRow, fromColOff, fromRowOff, toCol, toRow, toColOff, toRowOff,
                        posX, posY, widthPt, heightPt, image, crop, name));
                    // 图片锚点参与已用范围扩展（与 Excel 一致：无显式打印区域时图片会影响分页范围）
                    if (kind != DrawingAnchorKind.Absolute)
                    {
                        // xdr 的 to 是右下角标记；偏移为 0 时落在下一列/行的左/上边缘，覆盖列到 to 前一列
                        int endCol = kind == DrawingAnchorKind.TwoCell
                            ? Math.Max(fromCol + 1, toCol + (toColOff > 0.01 ? 1 : 0))
                            : fromCol + 1;
                        int endRow = kind == DrawingAnchorKind.TwoCell
                            ? Math.Max(fromRow + 1, toRow + (toRowOff > 0.01 ? 1 : 0))
                            : fromRow + 1;
                        sheet.MaxCol = Math.Max(sheet.MaxCol, endCol);
                        sheet.MaxRow = Math.Max(sheet.MaxRow, endRow);
                    }
                }
                else if (child.Name == Xdr + "sp")
                    warnings.Add("工作表绘图对象中的形状/文本框暂不支持，已跳过。");
                else if (child.Name == Xdr + "graphicFrame")
                    warnings.Add("工作表绘图对象中的图表暂不支持，已跳过。");
                else if (child.Name == Xdr + "grpSp" || child.Name == Xdr + "cxnSp")
                    warnings.Add("工作表绘图对象中的组合/连接符暂不支持，已跳过。");
            }
        }
    }

    // ---------------- 条件格式（3.3 基础规则） ----------------

    private static void ParseConditionalFormats(XElement root, SheetModel sheet, StyleTable styles, WarningSink warnings)
    {
        foreach (var container in root.Elements(X + "conditionalFormatting"))
        {
            string sqref = Attr(container, "sqref") ?? string.Empty;
            var ranges = ParseSqRef(sqref);
            if (ranges.Count == 0)
            {
                warnings.Add($"条件格式区域 {sqref} 无效，已忽略。");
                continue;
            }
            foreach (var ruleEl in container.Elements(X + "cfRule"))
            {
                string type = Attr(ruleEl, "type") ?? string.Empty;
                if (type == "cellIs")
                {
                    string? op = Attr(ruleEl, "operator");
                    var formulas = ruleEl.Elements(X + "formula").Select(f => f.Value.Trim()).ToList();
                    if (string.IsNullOrEmpty(op) || formulas.Count == 0)
                    {
                        warnings.Add("单元格比较条件格式缺少 operator/formula，已忽略。");
                        continue;
                    }
                    int dxfId = (int)AttrDouble(ruleEl, "dxfId", -1);
                    if (dxfId < 0 || dxfId >= styles.Dxfs.Count)
                    {
                        warnings.Add("条件格式引用的差异样式（dxf）无效，已忽略。");
                        continue;
                    }
                    var dxf = styles.Dxfs[dxfId];
                    if (dxf.Fill is null && dxf.FontColor is null)
                    {
                        warnings.Add("条件格式差异样式无填充/字体颜色，已忽略。");
                        continue;
                    }
                    sheet.ConditionalFormats.Add(new ConditionalFormatRule(
                        ConditionalFormatKind.CellIs, ranges, op, formulas,
                        dxf.Fill, dxf.FontColor, Array.Empty<ColorScaleStop>()));
                }
                else if (type == "colorScale")
                {
                    var cs = ruleEl.Element(X + "colorScale");
                    var cfvos = cs?.Elements(X + "cfvo").ToList() ?? new List<XElement>();
                    var colors = cs?.Elements(X + "color").Select(ParseColor).ToList() ?? new List<PdfColor?>();
                    if (cfvos.Count < 2 || colors.Count != cfvos.Count || colors.Any(c => c is null))
                    {
                        warnings.Add("颜色刻度条件格式不完整或使用主题色，已忽略。");
                        continue;
                    }
                    var stops = new List<ColorScaleStop>();
                    bool ok = true;
                    for (int i = 0; i < cfvos.Count; i++)
                    {
                        string cfvoType = Attr(cfvos[i], "type") ?? "min";
                        if (cfvoType is not ("min" or "max" or "num" or "percent" or "percentile"))
                        {
                            warnings.Add($"颜色刻度阈值类型 {cfvoType} 暂不支持，已忽略该规则。");
                            ok = false;
                            break;
                        }
                        stops.Add(new ColorScaleStop(cfvoType, AttrDouble(cfvos[i], "val"), colors[i]!.Value));
                    }
                    if (!ok) continue;
                    sheet.ConditionalFormats.Add(new ConditionalFormatRule(
                        ConditionalFormatKind.ColorScale, ranges, null, Array.Empty<string>(),
                        null, null, stops));
                }
                else
                {
                    warnings.Add($"条件格式规则类型 {type} 暂不支持，已忽略。");
                }
            }
        }
    }

    private static List<MergedRange> ParseSqRef(string sqref)
    {
        var result = new List<MergedRange>();
        foreach (string token in sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (TryParseRange(token, out int r1, out int r2, out int c1, out int c2))
                result.Add(new MergedRange(r1, r2, c1, c2));
        }
        return result;
    }

    private static CellModel ParseCell(XElement cellEl, int row, int col, StyleTable styles,
        List<string> sharedStrings, WarningSink warnings)
    {
        string type = Attr(cellEl, "t") ?? "n";
        int styleIndex = (int)AttrDouble(cellEl, "s");
        string? v = cellEl.Element(X + "v")?.Value;
        bool isNumber = false;
        double numberValue = 0;
        string text = string.Empty;

        switch (type)
        {
            case "s":
                if (int.TryParse(v, NumberStyles.Integer, Inv, out int sstIdx) && sstIdx >= 0 && sstIdx < sharedStrings.Count)
                    text = sharedStrings[sstIdx];
                else
                    warnings.Add("共享字符串索引无效，已按空文本处理。");
                break;
            case "inlineStr":
                var sb = new StringBuilder();
                foreach (var t in cellEl.Element(X + "is")?.Descendants(X + "t") ?? Enumerable.Empty<XElement>())
                    sb.Append(t.Value);
                text = sb.ToString();
                break;
            case "b":
                text = v is "1" or "true" ? "TRUE" : "FALSE";
                break;
            case "e":
                text = v ?? string.Empty;
                break;
            case "str":
                text = v ?? string.Empty;
                break;
            default:
                if (cellEl.Element(X + "f") is not null && string.IsNullOrEmpty(v))
                    warnings.Add("公式缺少缓存值，按空单元格渲染。");
                if (!string.IsNullOrEmpty(v) && double.TryParse(v, NumberStyles.Float, Inv, out numberValue))
                {
                    isNumber = true;
                    text = v!;
                }
                else
                {
                    text = v ?? string.Empty;
                }
                break;
        }
        return new CellModel
        {
            Row = row,
            Col = col,
            Text = text,
            IsNumber = isNumber,
            NumberValue = numberValue,
            StyleIndex = styleIndex >= 0 && styleIndex < styles.CellXfs.Count ? styleIndex : 0,
        };
    }

    private static void ParsePageSetup(XElement root, PageSetupModel page, WarningSink warnings)
    {
        double fitToPageFlag = AttrDouble(root.Element(X + "sheetPr")?.Element(X + "pageSetUpPr"), "fitToPage");
        page.FitToPage = fitToPageFlag is 1 or 2;
        var margins = root.Element(X + "pageMargins");
        if (margins is not null)
        {
            page.LeftMargin = Math.Max(0, AttrDouble(margins, "left", 0.7)) * PointsPerInch;
            page.RightMargin = Math.Max(0, AttrDouble(margins, "right", 0.7)) * PointsPerInch;
            page.TopMargin = Math.Max(0, AttrDouble(margins, "top", 0.75)) * PointsPerInch;
            page.BottomMargin = Math.Max(0, AttrDouble(margins, "bottom", 0.75)) * PointsPerInch;
            page.HeaderMargin = Math.Max(0, AttrDouble(margins, "header", 0.3)) * PointsPerInch;
            page.FooterMargin = Math.Max(0, AttrDouble(margins, "footer", 0.3)) * PointsPerInch;
        }
        var setup = root.Element(X + "pageSetup");
        if (setup is not null)
        {
            int paperSize = (int)AttrDouble(setup, "paperSize", 9);
            (page.PaperWidth, page.PaperHeight) = paperSize switch
            {
                1 => (612.0, 792.0),      // Letter
                8 => (841.89, 1190.55),   // A3
                9 => (595.28, 841.89),    // A4
                11 => (419.53, 595.28),   // A5
                _ => WarnPaperSize(paperSize, warnings),
            };
            page.Landscape = Attr(setup, "orientation") == "landscape";
            double scale = AttrDouble(setup, "scale", 100);
            if (scale > 0) page.Scale = Math.Clamp(scale / 100.0, 0.1, 4.0);
            int fitW = (int)AttrDouble(setup, "fitToWidth", 1);
            int fitH = (int)AttrDouble(setup, "fitToHeight", 1);
            page.FitToWidth = fitW <= 0 ? 0 : fitW;
            page.FitToHeight = fitH <= 0 ? 0 : fitH;
            page.PageOrderDownThenOver = Attr(setup, "pageOrder") != "overThenDown";
        }
        if (page.Landscape)
            (page.PaperWidth, page.PaperHeight) = (page.PaperHeight, page.PaperWidth);
        var printOptions = root.Element(X + "printOptions");
        page.GridLines = Attr(printOptions, "gridLines") is "1" or "true";
        page.Headings = Attr(printOptions, "headings") is "1" or "true";
        page.HorizontalCentered = Attr(printOptions, "horizontalCentered") is "1" or "true";
        page.VerticalCentered = Attr(printOptions, "verticalCentered") is "1" or "true";

        var hf = root.Element(X + "headerFooter");
        if (hf is not null)
        {
            page.HeaderFooter = new HeaderFooterModel(
                OddHeader: hf.Element(X + "oddHeader")?.Value,
                OddFooter: hf.Element(X + "oddFooter")?.Value,
                EvenHeader: hf.Element(X + "evenHeader")?.Value,
                EvenFooter: hf.Element(X + "evenFooter")?.Value,
                FirstHeader: hf.Element(X + "firstHeader")?.Value,
                FirstFooter: hf.Element(X + "firstFooter")?.Value,
                DifferentOddEven: Attr(hf, "differentOddEven") is "1" or "true",
                DifferentFirst: Attr(hf, "differentFirst") is "1" or "true");
        }

        ParsePageBreaks(root.Element(X + "rowBreaks"), page.RowBreaks, warnings);
        ParsePageBreaks(root.Element(X + "colBreaks"), page.ColBreaks, warnings);
    }

    private static void ParsePageBreaks(XElement? container, List<PageBreak> output, WarningSink warnings)
    {
        if (container is null) return;
        foreach (var brk in container.Elements(X + "brk"))
        {
            int id = (int)AttrDouble(brk, "id", -1);
            int max = (int)AttrDouble(brk, "max", id);
            if (id < 1 || id > MaxRow || id > MaxCol)
            {
                warnings.Add($"分页符 id={id} 无效，已忽略。");
                continue;
            }
            output.Add(new PageBreak(id, max, Attr(brk, "man") is "1" or "true"));
        }
    }

    private static void ParsePrintTitles(string raw, SheetModel sheet, WarningSink warnings)
    {
        // 形如 Sheet1!$1:$1,Sheet1!$A:$B；多个区域取首个行/列标题范围
        foreach (string part in raw.Split(','))
        {
            string token = part.Trim();
            int bang = token.LastIndexOf('!');
            if (bang >= 0) token = token[(bang + 1)..];
            string[] ends = token.Replace("$", string.Empty).Split(':');
            if (ends.Length != 2) continue;
            if (int.TryParse(ends[0], NumberStyles.None, Inv, out int r1) &&
                int.TryParse(ends[1], NumberStyles.None, Inv, out int r2) &&
                r1 >= 1 && r1 <= MaxRow && r2 >= 1 && r2 <= MaxRow)
            {
                if (r1 > r2) (r1, r2) = (r2, r1);
                sheet.PrintTitleRows ??= (r1, r2);
                continue;
            }
            if (TryParseColumnRef(ends[0], out int c1) && TryParseColumnRef(ends[1], out int c2))
            {
                if (c1 > c2) (c1, c2) = (c2, c1);
                sheet.PrintTitleCols ??= (c1, c2);
                continue;
            }
            if (TryParseCellRef(ends[0], out int cr1, out int cc1) &&
                TryParseCellRef(ends[1], out int cr2, out int cc2))
            {
                if (cr1 > cr2) (cr1, cr2) = (cr2, cr1);
                if (cc1 > cc2) (cc1, cc2) = (cc2, cc1);
                sheet.PrintTitleRows ??= (cr1, cr2);
                sheet.PrintTitleCols ??= (cc1, cc2);
            }
        }
        if (sheet.PrintTitleRows is null && sheet.PrintTitleCols is null)
            warnings.Add($"打印标题 {raw} 无法解析，已忽略。");
    }

    private static bool TryParseColumnRef(string text, out int col)
    {
        col = 0;
        if (text.Length == 0 || text.Length > 3) return false;
        foreach (char c in text)
        {
            if (!char.IsAsciiLetterUpper(c)) return false;
            col = col * 26 + (c - 'A' + 1);
            if (col > MaxCol) return false;
        }
        return col >= 1;
    }

    private static (double, double) WarnPaperSize(int paperSize, WarningSink warnings)
    {
        warnings.Add($"未知纸张尺寸 paperSize={paperSize}，已按 A4 处理。");
        return (595.28, 841.89);
    }

    // ---------------- 单元格引用与安全 ----------------

    internal static bool TryParseCellRef(string reference, out int row, out int col)
    {
        row = 0; col = 0;
        int i = 0;
        while (i < reference.Length && char.IsAsciiLetterUpper(reference[i]))
        {
            col = col * 26 + (reference[i] - 'A' + 1);
            if (col > MaxCol) return false;
            i++;
        }
        if (i == 0 || i == reference.Length) return false;
        if (!int.TryParse(reference.AsSpan(i), NumberStyles.None, Inv, out row)) return false;
        return row >= 1 && row <= MaxRow && col >= 1 && col <= MaxCol;
    }

    private static bool TryParseRange(string reference, out int r1, out int r2, out int c1, out int c2)
    {
        r1 = r2 = c1 = c2 = 0;
        string[] parts = reference.Split('!');
        string range = parts[^1].Replace("$", string.Empty);
        string[] ends = range.Split(':');
        if (ends.Length == 1)
        {
            if (!TryParseCellRef(ends[0], out r1, out c1)) return false;
            r2 = r1; c2 = c1;
            return true;
        }
        if (ends.Length != 2) return false;
        if (!TryParseCellRef(ends[0], out r1, out c1) || !TryParseCellRef(ends[1], out r2, out c2))
            return false;
        if (r1 > r2) (r1, r2) = (r2, r1);
        if (c1 > c2) (c1, c2) = (c2, c1);
        return true;
    }

    // ---------------- 基础工具 ----------------

    internal static double AttrDouble(XElement? element, string name, double fallback = 0)
    {
        string? raw = Attr(element, name);
        return double.TryParse(raw, NumberStyles.Float, Inv, out double value) ? value : fallback;
    }

    internal static string? Attr(XElement? element, string name) => element?.Attribute(name)?.Value;
    internal static string? Attr(XElement? element, XName name) => element?.Attribute(name)?.Value;

    internal static PdfColor? ParseHexColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex) || hex.Length != 6) return null;
        if (!byte.TryParse(hex.AsSpan(0, 2), NumberStyles.HexNumber, Inv, out byte r) ||
            !byte.TryParse(hex.AsSpan(2, 2), NumberStyles.HexNumber, Inv, out byte g) ||
            !byte.TryParse(hex.AsSpan(4, 2), NumberStyles.HexNumber, Inv, out byte b))
            return null;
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
                throw new ConversionException("XLSX 内容超过允许的最大体积上限。");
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
                throw new ConversionException("XLSX ZIP 条目数超过安全上限。");
            long totalUncompressed = 0;
            foreach (var entry in archive.Entries)
            {
                string name = entry.FullName.Replace('\\', '/');
                if (name.StartsWith("/", StringComparison.Ordinal) ||
                    name.Contains("..", StringComparison.Ordinal) ||
                    name.Contains(':'))
                    throw new ConversionException("XLSX ZIP 包含非法条目路径。");
                if (entry.Length > options.MaxUncompressedEntryBytes)
                    throw new ConversionException("XLSX ZIP 单条目解压大小超过安全上限。");
                totalUncompressed += entry.Length;
                if (totalUncompressed > options.MaxTotalUncompressedBytes)
                    throw new ConversionException("XLSX ZIP 总解压大小超过安全上限。");
            }
        }
        catch (InvalidDataException ex)
        {
            throw new ConversionException("XLSX 不是有效的 ZIP/OOXML 包。", ex);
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

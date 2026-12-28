using System.Globalization;
using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Xlsx;

/// <summary>
/// XLSX 布局引擎：唯一几何来源。内部用「距打印区域左上角的 y（向下）」累计网格坐标，
/// 输出 DrawCommand 时转换为 PDF 左下角原点、Y 轴向上。3.1 范围见 doc/05 §5。
/// </summary>
internal sealed class XlsxLayoutEngine
{
    private const double MdWidth = 7.0;                 // Calibri 11 最大数字宽度
    private const double LineHeightFactor = 1.2;
    private const double BaselineFactor = 0.9;
    private const double GridLineWidth = 0.5;
    private const double CellPaddingPt = 2.0;
    private const int MaxRowsPerSheet = 200_000;
    private const int MaxPagesPerSheet = 500;
    private const int MaxCommandsPerPage = 200_000;
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly PdfColor GridLineColor = new(215, 215, 215);

    private readonly WorkbookModel _model;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly Dictionary<(string? Family, bool Bold, bool Italic, bool EastAsian), FontSource> _fontCache = new();
    private readonly Dictionary<string, bool> _cjkSupport = new(StringComparer.OrdinalIgnoreCase);

    public XlsxLayoutEngine(WorkbookModel model, FontResolver fonts, WarningSink warnings)
    {
        _model = model;
        _fonts = fonts;
        _warnings = warnings;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        var pages = new List<PdfPage>();
        foreach (var sheet in _model.Sheets)
        {
            int before = pages.Count;
            LayoutSheet(sheet, pages, before);
            if (pages.Count == before)
                pages.Add(new PdfPage(sheet.PageSetup.PaperWidth, sheet.PageSetup.PaperHeight, Array.Empty<DrawCommand>()));
        }
        return pages;
    }

    // ---------------- 网格与分页 ----------------

    private void LayoutSheet(SheetModel sheet, List<PdfPage> pages, int before)
    {
        var page = sheet.PageSetup;
        int r1 = 1, c1 = 1, r2 = sheet.MaxRow, c2 = sheet.MaxCol;
        if (!string.IsNullOrWhiteSpace(sheet.PrintArea))
        {
            if (TryParsePrintArea(sheet.PrintArea, out int pr1, out int pr2, out int pc1, out int pc2))
            {
                r1 = pr1; r2 = pr2; c1 = pc1; c2 = pc2;
            }
            else
            {
                _warnings.Add($"打印区域 {sheet.PrintArea} 无效，已按已用单元格范围导出。");
            }
        }
        if (r2 - r1 + 1 > MaxRowsPerSheet)
        {
            _warnings.Add($"工作表「{sheet.Name}」打印行数超过安全上限，已截断为前 {MaxRowsPerSheet} 行。");
            r2 = r1 + MaxRowsPerSheet - 1;
        }
        r2 = Math.Max(r1, r2);
        c2 = Math.Max(c1, c2);

        int rowCount = r2 - r1 + 1;
        int colCount = c2 - c1 + 1;
        var colWidth = new double[colCount];
        var rowHeight = new double[rowCount];
        for (int ci = 0; ci < colCount; ci++)
        {
            int col = c1 + ci;
            double widthChars = sheet.DefaultColWidth;
            bool hidden = false;
            foreach (var range in sheet.Columns)
            {
                if (col >= range.Min && col <= range.Max)
                {
                    widthChars = range.WidthChars;
                    hidden = range.Hidden;
                }
            }
            colWidth[ci] = hidden ? 0 : CharWidthToPoints(widthChars);
        }
        for (int ri = 0; ri < rowCount; ri++)
        {
            int row = r1 + ri;
            rowHeight[ri] = sheet.Rows.TryGetValue(row, out var rowModel)
                ? (rowModel.Hidden ? 0 : Math.Max(0, rowModel.Height))
                : Math.Max(0, sheet.DefaultRowHeight);
        }

        double[] colX = Cumulative(colWidth);
        double[] rowY = Cumulative(rowHeight);

        double usableW = Math.Max(10, page.PaperWidth - page.LeftMargin - page.RightMargin);
        double usableH = Math.Max(10, page.PaperHeight - page.TopMargin - page.BottomMargin);
        double scale = page.Scale;
        if (page.FitToPage)
        {
            double totalW = colX[^1] * scale;
            double totalH = rowY[^1] * scale;
            double fit = scale;
            if (page.FitToWidth > 0 && totalW > 0.01)
                fit = Math.Min(fit, usableW * page.FitToWidth / totalW);
            if (page.FitToHeight > 0 && totalH > 0.01)
                fit = Math.Min(fit, usableH * page.FitToHeight / totalH);
            scale = Math.Clamp(fit, 0.1, 4.0);
        }

        var colGroups = SplitGroups(colX, colWidth, usableW / scale);
        var rowGroups = SplitGroups(rowY, rowHeight, usableH / scale);
        var merges = BuildMergeMap(sheet, r1, c1, r2, c2);

        IEnumerable<((int Start, int End) Col, (int Start, int End) Row)> order = page.PageOrderDownThenOver
            ? colGroups.SelectMany(ci => rowGroups.Select(ri => (ci, ri)))
            : rowGroups.SelectMany(ri => colGroups.Select(ci => (ci, ri)));

        foreach (var (colGroup, rowGroup) in order)
        {
            if (pages.Count - before >= MaxPagesPerSheet)
            {
                _warnings.Add($"工作表「{sheet.Name}」页数超过安全上限（{MaxPagesPerSheet}），已停止分页。");
                break;
            }
            var commands = new List<DrawCommand>();
            DrawPage(sheet, commands, page, r1, c1, colX, rowY, colWidth, rowHeight,
                colGroup, rowGroup, scale, merges, _model.Styles);
            pages.Add(new PdfPage(page.PaperWidth, page.PaperHeight, commands));
        }
    }

    private static double[] Cumulative(double[] sizes)
    {
        var result = new double[sizes.Length + 1];
        for (int i = 0; i < sizes.Length; i++) result[i + 1] = result[i] + sizes[i];
        return result;
    }

    private static List<(int Start, int End)> SplitGroups(double[] starts, double[] sizes, double limit)
    {
        limit = Math.Max(1, limit);
        var groups = new List<(int, int)>();
        int start = 0;
        double groupStart = starts[0];
        for (int i = 0; i < sizes.Length; i++)
        {
            if (starts[i + 1] - groupStart > limit && i > start)
            {
                groups.Add((start, i));
                start = i;
                groupStart = starts[i];
            }
        }
        groups.Add((start, sizes.Length));
        return groups;
    }

    private static Dictionary<(int Row, int Col), MergedRange> BuildMergeMap(
        SheetModel sheet, int r1, int c1, int r2, int c2)
    {
        var map = new Dictionary<(int, int), MergedRange>();
        foreach (var merge in sheet.Merges)
        {
            int fr = Math.Max(merge.FirstRow, r1), lr = Math.Min(merge.LastRow, r2);
            int fc = Math.Max(merge.FirstCol, c1), lc = Math.Min(merge.LastCol, c2);
            if (fr > lr || fc > lc) continue;
            var clipped = new MergedRange(fr, lr, fc, lc);
            for (int row = fr; row <= lr; row++)
                for (int col = fc; col <= lc; col++)
                    map[(row, col)] = clipped;
        }
        return map;
    }

    private void DrawPage(SheetModel sheet, List<DrawCommand> commands, PageSetupModel page,
        int r1, int c1, double[] colX, double[] rowY, double[] colWidth, double[] rowHeight,
        (int Start, int End) colGroup, (int Start, int End) rowGroup, double scale,
        Dictionary<(int Row, int Col), MergedRange> merges, StyleTable styles)
    {
        double originX = colX[colGroup.Start];
        double originY = rowY[rowGroup.Start];
        double paperH = page.PaperHeight;

        double PdfX(double absX) => page.LeftMargin + (absX - originX) * scale;
        double PdfY(double absY) => paperH - page.TopMargin - (absY - originY) * scale;

        double leftEdge = PdfX(colX[colGroup.Start]);
        double rightEdge = PdfX(colX[colGroup.End]);
        double topEdge = PdfY(rowY[rowGroup.Start]);
        double bottomEdge = PdfY(rowY[rowGroup.End]);

        if (page.GridLines)
        {
            for (int ci = colGroup.Start; ci < colGroup.End; ci++)
            {
                if (colWidth[ci] <= 0.01) continue;
                double x = PdfX(colX[ci + 1]);
                commands.Add(new DrawLineCommand(x, bottomEdge, x, topEdge, GridLineColor, GridLineWidth));
            }
            for (int ri = rowGroup.Start; ri < rowGroup.End; ri++)
            {
                if (rowHeight[ri] <= 0.01) continue;
                double y = PdfY(rowY[ri + 1]);
                commands.Add(new DrawLineCommand(leftEdge, y, rightEdge, y, GridLineColor, GridLineWidth));
            }
        }

        for (int ri = rowGroup.Start; ri < rowGroup.End; ri++)
        {
            int row = r1 + ri;
            for (int ci = colGroup.Start; ci < colGroup.End; ci++)
            {
                int col = c1 + ci;
                if (commands.Count > MaxCommandsPerPage)
                    throw new ConversionException("XLSX 单页绘制指令超过安全上限。");

                if (merges.TryGetValue((row, col), out var merge))
                {
                    if (merge.FirstRow != row || merge.FirstCol != col) continue;
                    int endRi = Math.Min(merge.LastRow - r1, rowGroup.End - 1);
                    int endCi = Math.Min(merge.LastCol - c1, colGroup.End - 1);
                    double x = PdfX(colX[ci]);
                    double y = PdfY(rowY[ri]);
                    double w = (colX[endCi + 1] - colX[ci]) * scale;
                    double h = (rowY[endRi + 1] - rowY[ri]) * scale;
                    if ((merge.LastRow > row || merge.LastCol > col) &&
                        (endRi < merge.LastRow - r1 || endCi < merge.LastCol - c1))
                        _warnings.Add("合并单元格跨分页边界，已按页裁剪填充与边框，内容只在起始页绘制。");
                    DrawCell(commands, sheet.Cells.GetValueOrDefault((row, col)),
                        GetStyle(sheet, styles, row, col), x, y, w, h, scale);
                    continue;
                }

                if (colWidth[ci] <= 0.01 || rowHeight[ri] <= 0.01) continue;
                double cx = PdfX(colX[ci]);
                double cy = PdfY(rowY[ri]);
                double cw = colWidth[ci] * scale;
                double ch = rowHeight[ri] * scale;
                DrawCell(commands, sheet.Cells.GetValueOrDefault((row, col)),
                    GetStyle(sheet, styles, row, col), cx, cy, cw, ch, scale);
            }
        }
    }

    private static CellStyleModel GetStyle(SheetModel sheet, StyleTable styles, int row, int col)
    {
        int index = sheet.Cells.TryGetValue((row, col), out var cell) ? cell.StyleIndex : 0;
        return index >= 0 && index < styles.CellXfs.Count
            ? styles.CellXfs[index]
            : styles.CellXfs[0];
    }

    // ---------------- 单元格绘制 ----------------

    private void DrawCell(List<DrawCommand> commands, CellModel? cell, CellStyleModel style,
        double left, double top, double width, double height, double scale)
    {
        if (width <= 0.01 || height <= 0.01) return;
        double bottom = top - height;
        if (style.Fill is { } fill)
            commands.Add(new DrawRectangleCommand(left, bottom, width, height, fill, null, 0));

        var b = style.Borders;
        AddBorder(commands, b.Top, left, top, left + width, top, scale);
        AddBorder(commands, b.Bottom, left, bottom, left + width, bottom, scale);
        AddBorder(commands, b.Left, left, bottom, left, top, scale);
        AddBorder(commands, b.Right, left + width, bottom, left + width, top, scale);

        string text = FormatCellText(cell, style);
        if (text.Length == 0) return;
        DrawCellText(commands, text, cell?.IsNumber ?? false, style,
            left + CellPaddingPt, top, Math.Max(1, width - CellPaddingPt * 2), height, scale);
    }

    private static void AddBorder(List<DrawCommand> commands, CellBorder? border,
        double x1, double y1, double x2, double y2, double scale)
    {
        if (border is null) return;
        commands.Add(new DrawLineCommand(x1, y1, x2, y2, border.Color, Math.Max(0.25, border.Width * scale)));
    }

    private void DrawCellText(List<DrawCommand> commands, string text, bool isNumber, CellStyleModel style,
        double left, double top, double width, double height, double scale)
    {
        var font = style.Font;
        double fontSize = Math.Max(1, font.Size * scale);
        double lineHeight = font.Size * LineHeightFactor;
        double maxWidth = style.Alignment.WrapText ? width / scale : double.MaxValue;
        var lines = LayoutLines(text, font, maxWidth);
        if (lines.Count == 0) return;

        double totalHeight = lines.Count * lineHeight;
        double verticalOffset = style.Alignment.Vertical switch
        {
            "top" => 0,
            "center" => Math.Max(0, (height / scale - totalHeight) / 2),
            _ => Math.Max(0, height / scale - totalHeight), // bottom / 缺省
        };

        PdfColor color = font.Color ?? PdfColor.Black;
        double thickness = Math.Max(0.4, fontSize * 0.05);

        for (int li = 0; li < lines.Count; li++)
        {
            var line = lines[li];
            double lineWidth = line.Sum(p => p.Width);
            double x = left + HorizontalOffset(style.Alignment.Horizontal, isNumber, width / scale, lineWidth) * scale;
            double baselineTopDown = (verticalOffset + li * lineHeight + font.Size * BaselineFactor) * scale;
            double baselineY = top - baselineTopDown;
            if (baselineTopDown > height - fontSize * 0.15)
            {
                _warnings.Add("单元格文本超出行高，已截断。");
                break;
            }

            double cursorX = x;
            double runX = x;
            var runText = new StringBuilder();
            var runGlyphs = new List<ShapedGlyph>();
            FontSource? runFont = null;
            double runWidth = 0;

            void Flush()
            {
                if (runFont is not null && runGlyphs.Count > 0)
                {
                    commands.Add(new DrawTextCommand(
                        runX, baselineY, runText.ToString(), runGlyphs.ToArray(), runFont, fontSize, color));
                    if (font.Underline)
                    {
                        double uy = baselineY - Math.Max(1, fontSize * 0.1);
                        commands.Add(new DrawLineCommand(runX, uy, runX + runWidth, uy, color, thickness));
                    }
                    if (font.Strike)
                    {
                        double sy = baselineY + fontSize * 0.28;
                        commands.Add(new DrawLineCommand(runX, sy, runX + runWidth, sy, color, thickness));
                    }
                }
                runText.Clear();
                runGlyphs.Clear();
                runFont = null;
                runWidth = 0;
            }

            foreach (var piece in line)
            {
                if (runFont is not null && runFont.Key != piece.Font.Key)
                {
                    double completedWidth = runWidth;
                    Flush();
                    cursorX += completedWidth;
                }
                runX = cursorX;
                runFont = piece.Font;
                runText.Append(piece.Text);
                runGlyphs.AddRange(piece.Glyphs);
                runWidth += piece.Width * scale;
            }
            Flush();
        }
    }

    private static double HorizontalOffset(string? horizontal, bool isNumber, double cellWidth, double lineWidth)
    {
        double extra = Math.Max(0, cellWidth - lineWidth);
        return horizontal switch
        {
            "center" or "centerContinuous" or "distributed" => extra / 2,
            "right" or "fill" or "justify" => extra,
            "left" => 0,
            _ => isNumber ? extra : 0, // general：数字右对齐，文本左对齐
        };
    }

    private List<List<Piece>> LayoutLines(string text, FontStyle style, double maxWidth)
    {
        var pieces = ShapePieces(text, style);
        var lines = new List<List<Piece>>();
        var current = new List<Piece>();
        double width = 0;
        foreach (var piece in pieces)
        {
            if (current.Count == 0 || width + piece.Width <= maxWidth)
            {
                current.Add(piece);
                width += piece.Width;
                continue;
            }
            while (current.Count > 0 && current[^1].IsSpace)
            {
                width -= current[^1].Width;
                current.RemoveAt(current.Count - 1);
            }
            lines.Add(current);
            current = new List<Piece>();
            width = 0;
            if (piece.IsSpace) continue;
            current.Add(piece);
            width = piece.Width;
        }
        if (current.Count > 0) lines.Add(current);
        return lines;
    }

    private List<Piece> ShapePieces(string text, FontStyle style)
    {
        var result = new List<Piece>();
        int i = 0;
        while (i < text.Length)
        {
            bool eastAsian = IsEastAsian(text[i]);
            int start = i;
            while (i < text.Length && IsEastAsian(text[i]) == eastAsian) i++;
            string chunk = text[start..i];
            FontSource font = ResolveFont(style, eastAsian);
            foreach (var token in Tokenize(chunk))
            {
                var glyphs = _fonts.Shape(token.Text, font);
                result.Add(new Piece(token.Text, glyphs, font,
                    _fonts.MeasureWidth(glyphs, font, style.Size), token.IsSpace));
            }
        }
        return result;
    }

    private FontSource ResolveFont(FontStyle style, bool eastAsian)
    {
        var key = (style.Family, style.Bold, style.Italic, eastAsian);
        if (_fontCache.TryGetValue(key, out var cached)) return cached;
        FontSource font;
        if (eastAsian && !string.IsNullOrWhiteSpace(style.Family) &&
            !SupportsCjk(style.Family, style.Bold, style.Italic))
            font = _fonts.Resolve("SimHei", style.Bold, style.Italic);
        else
            font = _fonts.Resolve(style.Family, style.Bold, style.Italic);
        _fontCache[key] = font;
        return font;
    }

    private bool SupportsCjk(string family, bool bold, bool italic)
    {
        FontSource font = _fonts.Resolve(family, bold, italic);
        if (!_cjkSupport.TryGetValue(font.Key, out bool ok))
        {
            var glyphs = _fonts.Shape("中", font);
            ok = glyphs.Count > 0 && glyphs[0].GlyphId != 0;
            _cjkSupport[font.Key] = ok;
        }
        return ok;
    }

    private static bool IsEastAsian(char c)
        => (c >= 0x2E80 && c <= 0x9FFF)
        || (c >= 0xF900 && c <= 0xFAFF)
        || (c >= 0xFE30 && c <= 0xFE4F)
        || (c >= 0xFF00 && c <= 0xFFEF);

    private static List<(string Text, bool IsSpace)> Tokenize(string text)
    {
        var result = new List<(string, bool)>();
        int i = 0;
        while (i < text.Length)
        {
            char c = text[i];
            if (char.IsWhiteSpace(c))
            {
                int start = i;
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                result.Add((text[start..i], true));
            }
            else if (IsWordChar(c))
            {
                int start = i;
                while (i < text.Length && IsWordChar(text[i])) i++;
                result.Add((text[start..i], false));
            }
            else
            {
                result.Add((text[i..(i + 1)], false));
                i++;
            }
        }
        return result;
    }

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

    private sealed record Piece(string Text, IReadOnlyList<ShapedGlyph> Glyphs, FontSource Font,
        double Width, bool IsSpace);

    // ---------------- 基础数字格式（3.1：General / 整数 / 小数 / 千分位 / 百分比） ----------------

    private string FormatCellText(CellModel? cell, CellStyleModel style)
    {
        if (cell is null || cell.Text.Length == 0) return string.Empty;
        if (!cell.IsNumber) return cell.Text;
        return FormatNumber(cell.NumberValue, style);
    }

    private string FormatNumber(double value, CellStyleModel style)
    {
        int id = style.NumFmtId;
        string? code = style.NumFmtCode;
        string effective = code ?? BuiltInFormat(id);
        if (id is 0 or 49 || string.IsNullOrWhiteSpace(effective) || effective is "General" or "@")
            return GeneralNumber(value);

        if (TryFormatSimple(value, effective, out string formatted)) return formatted;
        _warnings.Add($"数字格式 {code ?? id.ToString(Inv)} 暂不支持，已按 General 显示。");
        return GeneralNumber(value);
    }

    private static string BuiltInFormat(int id) => id switch
    {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        _ => string.Empty,
    };

    private static string GeneralNumber(double value)
    {
        if (Math.Abs(value) >= 1e15 || (value != 0 && Math.Abs(value) < 1e-9))
            return value.ToString("G15", Inv);
        if (Math.Abs(value - Math.Round(value)) < 1e-9)
            return Math.Round(value).ToString(Inv);
        return value.ToString("0.############", Inv);
    }

    private static bool TryFormatSimple(double value, string code, out string result)
    {
        result = string.Empty;
        string section = code.Split(';')[0];
        var sb = new StringBuilder();
        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            if (c == '"')
            {
                i++;
                while (i < section.Length && section[i] != '"') i++;
                continue;
            }
            if (c == '\\' || c == '_' || c == '*')
            {
                i++;
                continue;
            }
            if (c == '[')
            {
                int close = section.IndexOf(']', i);
                if (close < 0) return false;
                string tag = section[(i + 1)..close];
                if (tag.Length > 0 && !char.IsLetter(tag[0])) return false; // 条件格式段
                i = close;
                continue;
            }
            sb.Append(c);
        }
        string cleaned = sb.ToString();
        if (cleaned.IndexOfAny(new[] { 'y', 'Y', 'm', 'M', 'd', 'D', 'h', 'H', 's', 'S', 'E', 'e' }) >= 0)
            return false;
        int placeholders = cleaned.Count(ch => ch is '0' or '#' or '?');
        if (placeholders == 0) return false;

        int percentCount = cleaned.Count(ch => ch == '%');
        if (percentCount > 1) return false;
        bool thousands = cleaned.Contains(',', StringComparison.Ordinal);
        string numeric = cleaned.Replace(",", string.Empty).Replace("%", string.Empty);
        int dot = numeric.IndexOf('.');
        int decimals = dot < 0 ? 0 : numeric[(dot + 1)..].Count(ch => ch is '0' or '#' or '?');
        if (decimals > 10) return false;

        double scaled = percentCount == 1 ? value * 100 : value;
        string spec = (thousands ? "N" : "F") + decimals.ToString(Inv);
        result = scaled.ToString(spec, Inv) + (percentCount == 1 ? "%" : string.Empty);
        return true;
    }

    // ---------------- 打印区域 ----------------

    private static bool TryParsePrintArea(string raw, out int r1, out int r2, out int c1, out int c2)
    {
        r1 = r2 = c1 = c2 = 0;
        string[] parts = raw.Split(',');
        string first = parts[0].Trim();
        int bang = first.LastIndexOf('!');
        if (bang >= 0) first = first[(bang + 1)..];
        string[] ends = first.Replace("$", string.Empty).Split(':');
        if (ends.Length == 1)
        {
            if (!XlsxParser.TryParseCellRef(ends[0], out r1, out c1)) return false;
            r2 = r1; c2 = c1;
            return true;
        }
        if (ends.Length != 2) return false;
        if (!XlsxParser.TryParseCellRef(ends[0], out r1, out c1) ||
            !XlsxParser.TryParseCellRef(ends[1], out r2, out c2)) return false;
        if (r1 > r2) (r1, r2) = (r2, r1);
        if (c1 > c2) (c1, c2) = (c2, c1);
        return true;
    }

    /// <summary>Excel 列宽字符单位 → PDF point（MDW = 7，取整数像素后 ×0.75）。</summary>
    private static double CharWidthToPoints(double widthChars)
    {
        double px = Math.Truncate(((256 * widthChars + Math.Truncate(128 / MdWidth)) / 256) * MdWidth) + 5;
        return Math.Max(0, px * 0.75);
    }
}

using System.Globalization;
using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Xlsx;

/// <summary>
/// XLSX 布局引擎：唯一几何来源。内部用「距打印区域左上角的 y（向下）」累计网格坐标，
/// 输出 DrawCommand 时转换为 PDF 左下角原点、Y 轴向上。3.1/3.2 范围见 doc/05 §5。
/// </summary>
internal sealed class XlsxLayoutEngine
{
    private const double MdWidth = 7.0;                 // Calibri 11 最大数字宽度
    private const double LineHeightFactor = 1.2;
    private const double BaselineFactor = 0.9;
    private const double GridLineWidth = 0.5;
    private const double CellPaddingPt = 2.0;
    private const double IndentPt = 3.0;
    private const double HeaderFooterFontSize = 8.0;
    private const int MaxRowsPerSheet = 200_000;
    private const int MaxPagesPerSheet = 500;
    private const int MaxCommandsPerPage = 200_000;
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly PdfColor GridLineColor = new(215, 215, 215);
    private static readonly PdfColor HeadingColor = new(110, 110, 110);

    private readonly WorkbookModel _model;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly Dictionary<(string? Family, bool Bold, bool Italic, bool EastAsian), FontSource> _fontCache = new();
    private readonly Dictionary<string, bool> _cjkSupport = new(StringComparer.OrdinalIgnoreCase);

    private sealed record PageEntry(PdfPage Page, SheetModel Sheet, int PageNoInSheet);

    public XlsxLayoutEngine(WorkbookModel model, FontResolver fonts, WarningSink warnings)
    {
        _model = model;
        _fonts = fonts;
        _warnings = warnings;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        var entries = new List<PageEntry>();
        foreach (var sheet in _model.Sheets)
        {
            int before = entries.Count;
            LayoutSheet(sheet, entries, before);
            if (entries.Count == before)
                entries.Add(new PageEntry(
                    new PdfPage(sheet.PageSetup.PaperWidth, sheet.PageSetup.PaperHeight, Array.Empty<DrawCommand>()),
                    sheet, 1));
        }

        // 页眉页脚需要全局页码/总页数，在所有工作表分页完成后统一绘制
        var result = new List<PdfPage>(entries.Count);
        for (int i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            var commands = new List<DrawCommand>();
            DrawHeaderFooter(commands, entry.Sheet, i + 1, entries.Count);
            commands.AddRange(entry.Page.Commands);
            result.Add(entry.Page with { Commands = commands });
        }
        return result;
    }

    // ---------------- 网格与分页 ----------------

    private void LayoutSheet(SheetModel sheet, List<PageEntry> pages, int before)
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
        // 打印标题行/列可位于打印区域之外，扩展范围以纳入每页重复内容
        if (sheet.PrintTitleRows is { } tr)
        {
            r1 = Math.Min(r1, tr.FirstRow);
            r2 = Math.Max(r2, tr.LastRow);
        }
        if (sheet.PrintTitleCols is { } tc)
        {
            c1 = Math.Min(c1, tc.FirstCol);
            c2 = Math.Max(c2, tc.LastCol);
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

        int titleRowStart = -1, titleRowEnd = -1, titleColStart = -1, titleColEnd = -1;
        if (sheet.PrintTitleRows is { } titleRows)
        {
            titleRowStart = Math.Max(0, titleRows.FirstRow - r1);
            titleRowEnd = Math.Min(rowCount - 1, titleRows.LastRow - r1);
        }
        if (sheet.PrintTitleCols is { } titleCols)
        {
            titleColStart = Math.Max(0, titleCols.FirstCol - c1);
            titleColEnd = Math.Min(colCount - 1, titleCols.LastCol - c1);
        }
        bool hasTitleRows = titleRowStart >= 0 && titleRowEnd >= titleRowStart;
        bool hasTitleCols = titleColStart >= 0 && titleColEnd >= titleColStart;

        var forcedRowBreaks = CollectBreaks(page.RowBreaks, r1, rowCount);
        var forcedColBreaks = CollectBreaks(page.ColBreaks, c1, colCount);

        // 打印标题仅支持打印区域起始位置（首行/首列），其余位置告警忽略
        if (hasTitleRows && titleRowStart != 0)
        {
            _warnings.Add("打印标题行不在打印区域起始位置，已忽略。");
            hasTitleRows = false;
        }
        if (hasTitleCols && titleColStart != 0)
        {
            _warnings.Add("打印标题列不在打印区域起始位置，已忽略。");
            hasTitleCols = false;
        }

        double titleW = hasTitleCols ? (colX[titleColEnd + 1] - colX[titleColStart]) : 0;
        double titleH = hasTitleRows ? (rowY[titleRowEnd + 1] - rowY[titleRowStart]) : 0;
        double bodyLimitW = usableW / scale - titleW;
        double bodyLimitH = usableH / scale - titleH;

        var colGroups = SplitGroups(colX, colWidth, hasTitleCols ? titleColEnd + 1 : 0, colCount, bodyLimitW, forcedColBreaks);
        var rowGroups = SplitGroups(rowY, rowHeight, hasTitleRows ? titleRowEnd + 1 : 0, rowCount, bodyLimitH, forcedRowBreaks);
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
                colGroup, rowGroup, scale, usableW, usableH,
                hasTitleRows, (titleRowStart, titleRowEnd + 1),
                hasTitleCols, (titleColStart, titleColEnd + 1),
                merges, _model.Styles);
            pages.Add(new PageEntry(new PdfPage(page.PaperWidth, page.PaperHeight, commands),
                sheet, pages.Count - before + 1));
        }
    }

    private static HashSet<int> CollectBreaks(List<PageBreak> breaks, int start, int count)
    {
        var result = new HashSet<int>();
        foreach (var brk in breaks)
        {
            int boundary = brk.Id - start + 1;
            if (boundary > 0 && boundary < count) result.Add(boundary);
        }
        return result;
    }

    private static double[] Cumulative(double[] sizes)
    {
        var result = new double[sizes.Length + 1];
        for (int i = 0; i < sizes.Length; i++) result[i + 1] = result[i] + sizes[i];
        return result;
    }

    private static List<(int Start, int End)> SplitGroups(double[] starts, double[] sizes,
        int from, int to, double limit, HashSet<int> forced)
    {
        limit = Math.Max(1, limit);
        var groups = new List<(int, int)>();
        if (from >= to) return groups;
        int rangeStart = from;
        double groupStart = starts[from];
        for (int i = from; i < to; i++)
        {
            bool forcedBreak = i + 1 < to && forced.Contains(i + 1);
            if (forcedBreak)
            {
                groups.Add((rangeStart, i + 1));
                rangeStart = i + 1;
                groupStart = starts[rangeStart];
            }
            else if (starts[i + 1] - groupStart > limit && i > rangeStart)
            {
                groups.Add((rangeStart, i));
                rangeStart = i;
                groupStart = starts[rangeStart];
            }
        }
        groups.Add((rangeStart, to));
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
        double usableW, double usableH,
        bool hasTitleRows, (int Start, int End) titleRows,
        bool hasTitleCols, (int Start, int End) titleCols,
        Dictionary<(int Row, int Col), MergedRange> merges, StyleTable styles)
    {
        double titleW = hasTitleCols ? (colX[titleCols.End] - colX[titleCols.Start]) * scale : 0;
        double titleH = hasTitleRows ? (rowY[titleRows.End] - rowY[titleRows.Start]) * scale : 0;
        double bodyW = (colX[colGroup.End] - colX[colGroup.Start]) * scale;
        double bodyH = (rowY[rowGroup.End] - rowY[rowGroup.Start]) * scale;
        double totalW = titleW + bodyW;
        double totalH = titleH + bodyH;
        double offsetX = page.HorizontalCentered ? Math.Max(0, (usableW - totalW) / 2) : 0;
        double offsetY = page.VerticalCentered ? Math.Max(0, (usableH - totalH) / 2) : 0;
        double contentLeft = page.LeftMargin + offsetX;
        double contentTop = page.PaperHeight - page.TopMargin - offsetY;

        // 每页由四块拼成：左上角标题交点、顶部标题行、左侧标题列、正文区
        if (hasTitleRows && hasTitleCols)
            DrawBlock(commands, sheet, styles, page, r1, c1, colX, rowY, colWidth, rowHeight,
                titleRows, titleCols, scale, contentLeft, contentTop, 0, 0, merges);
        if (hasTitleRows)
            DrawBlock(commands, sheet, styles, page, r1, c1, colX, rowY, colWidth, rowHeight,
                titleRows, colGroup, scale, contentLeft, contentTop, titleW, 0, merges);
        if (hasTitleCols)
            DrawBlock(commands, sheet, styles, page, r1, c1, colX, rowY, colWidth, rowHeight,
                rowGroup, titleCols, scale, contentLeft, contentTop, 0, titleH, merges);
        DrawBlock(commands, sheet, styles, page, r1, c1, colX, rowY, colWidth, rowHeight,
            rowGroup, colGroup, scale, contentLeft, contentTop, titleW, titleH, merges);
    }

    private void DrawBlock(List<DrawCommand> commands, SheetModel sheet, StyleTable styles, PageSetupModel page,
        int r1, int c1, double[] colX, double[] rowY, double[] colWidth, double[] rowHeight,
        (int Start, int End) rowBlock, (int Start, int End) colBlock, double scale,
        double contentLeft, double contentTop, double offsetX, double offsetY,
        Dictionary<(int Row, int Col), MergedRange> merges)
    {
        if (rowBlock.End <= rowBlock.Start || colBlock.End <= colBlock.Start) return;
        double bandOriginX = colX[colBlock.Start];
        double bandOriginY = rowY[rowBlock.Start];
        double PdfX(double absX) => contentLeft + offsetX + (absX - bandOriginX) * scale;
        double PdfY(double absY) => contentTop - offsetY - (absY - bandOriginY) * scale;

        double leftEdge = PdfX(colX[colBlock.Start]);
        double rightEdge = PdfX(colX[colBlock.End]);
        double topEdge = PdfY(rowY[rowBlock.Start]);
        double bottomEdge = PdfY(rowY[rowBlock.End]);

        if (page.GridLines)
        {
            for (int ci = colBlock.Start; ci < colBlock.End; ci++)
            {
                if (colWidth[ci] <= 0.01) continue;
                double x = PdfX(colX[ci + 1]);
                commands.Add(new DrawLineCommand(x, bottomEdge, x, topEdge, GridLineColor, GridLineWidth));
            }
            for (int ri = rowBlock.Start; ri < rowBlock.End; ri++)
            {
                if (rowHeight[ri] <= 0.01) continue;
                double y = PdfY(rowY[ri + 1]);
                commands.Add(new DrawLineCommand(leftEdge, y, rightEdge, y, GridLineColor, GridLineWidth));
            }
        }
        if (page.Headings) DrawHeadings(commands, page, r1, c1, colX, rowY, colWidth, rowHeight,
            colBlock, rowBlock, PdfX, PdfY);

        for (int ri = rowBlock.Start; ri < rowBlock.End; ri++)
        {
            int row = r1 + ri;
            for (int ci = colBlock.Start; ci < colBlock.End; ci++)
            {
                int col = c1 + ci;
                if (commands.Count > MaxCommandsPerPage)
                    throw new ConversionException("XLSX 单页绘制指令超过安全上限。");

                if (merges.TryGetValue((row, col), out var merge))
                {
                    if (merge.FirstRow != row || merge.FirstCol != col) continue;
                    int endRi = Math.Min(merge.LastRow - r1, rowBlock.End - 1);
                    int endCi = Math.Min(merge.LastCol - c1, colBlock.End - 1);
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

    private void DrawHeadings(List<DrawCommand> commands, PageSetupModel page,
        int r1, int c1, double[] colX, double[] rowY, double[] colWidth, double[] rowHeight,
        (int Start, int End) colBlock, (int Start, int End) rowBlock,
        Func<double, double> pdfX, Func<double, double> pdfY)
    {
        var headingFont = new FontStyle("Arial", 8);
        double headerBaseline = page.PaperHeight - page.TopMargin + Math.Min(12, page.TopMargin * 0.45);
        for (int ci = colBlock.Start; ci < colBlock.End; ci++)
        {
            if (colWidth[ci] <= 0.01) continue;
            double xLeft = pdfX(colX[ci]);
            double xRight = pdfX(colX[ci + 1]);
            string label = ColNumberToLetters(c1 + ci);
            DrawLabel(commands, label, (xLeft + xRight) / 2, headerBaseline, headingFont, HeadingColor, "center");
        }
        double rowNumberX = Math.Max(4, page.LeftMargin - 12);
        for (int ri = rowBlock.Start; ri < rowBlock.End; ri++)
        {
            if (rowHeight[ri] <= 0.01) continue;
            double yTop = pdfY(rowY[ri]);
            double yBottom = pdfY(rowY[ri + 1]);
            DrawLabel(commands, (r1 + ri).ToString(Inv), rowNumberX, (yTop + yBottom) / 2 + 3,
                headingFont, HeadingColor, "right");
        }
    }

    private static string ColNumberToLetters(int col)
    {
        var sb = new StringBuilder();
        while (col > 0)
        {
            col--;
            sb.Insert(0, (char)('A' + col % 26));
            col /= 26;
        }
        return sb.ToString();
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
        var align = style.Alignment;
        double indent = Math.Max(0, align.Indent) * IndentPt;
        left += indent * scale;
        width = Math.Max(1, width - indent * scale);

        int rotation = align.TextRotation == 255 ? 90 : align.TextRotation;
        if (rotation is 90 or -90)
        {
            DrawVerticalText(commands, text, style, left, top, width, height, scale, rotation);
            return;
        }
        if (rotation != 0)
            _warnings.Add($"单元格文本旋转 {rotation}° 暂不支持，按 0° 绘制。");

        double availableWidth = width / scale;
        // 列宽不足以显示数字时显示 ###（Excel 行为）
        if (isNumber && !align.WrapText)
        {
            double naturalWidth = MeasureSingleLine(text, font);
            if (naturalWidth > availableWidth)
                text = "###";
        }
        // shrinkToFit：逐步缩小字号直到单行适配
        double effectiveSize = font.Size;
        if (align.ShrinkToFit && !align.WrapText)
        {
            while (effectiveSize > 5 && MeasureSingleLine(text, font with { Size = effectiveSize }) > availableWidth)
                effectiveSize -= 0.5;
        }
        var effectiveFont = font with { Size = effectiveSize };
        double fontSize = Math.Max(1, effectiveSize * scale);
        double lineHeight = effectiveSize * LineHeightFactor;
        double maxWidth = align.WrapText ? availableWidth : double.MaxValue;
        var lines = LayoutLines(text, effectiveFont, maxWidth);
        if (lines.Count == 0) return;

        double totalHeight = lines.Count * lineHeight;
        double verticalOffset = align.Vertical switch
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
            double x = left + HorizontalOffset(align.Horizontal, isNumber, width / scale, lineWidth) * scale;
            double baselineTopDown = (verticalOffset + li * lineHeight + effectiveSize * BaselineFactor) * scale;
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

    /// <summary>90°/-90° 竖排近似：逐字堆叠（Core IR 无旋转矩阵，不扩展公共指令）。</summary>
    private void DrawVerticalText(List<DrawCommand> commands, string text, CellStyleModel style,
        double left, double top, double width, double height, double scale, int rotation)
    {
        _warnings.Add("单元格 90°/-90° 文本旋转按逐字竖排近似。");
        var font = style.Font;
        double fontSize = Math.Max(1, font.Size * scale);
        double advance = Math.Max(1, font.Size * 1.05 * scale);
        PdfColor color = font.Color ?? PdfColor.Black;
        double x = left + (width - fontSize) / 2;
        double baseline = rotation == 90 ? top - fontSize * 0.9 : top - height + fontSize * 0.1;
        int count = 0;
        foreach (char c in text)
        {
            double y = baseline + (rotation == 90 ? -advance * count : advance * count);
            if (y < top - height || y > top + fontSize * 0.2) break;
            FontSource source = ResolveFont(font, IsEastAsian(c));
            var glyphs = _fonts.Shape(c.ToString(), source);
            commands.Add(new DrawTextCommand(x, y, c.ToString(), glyphs, source, fontSize, color));
            count++;
        }
    }

    private double MeasureSingleLine(string text, FontStyle font)
        => ShapePieces(text, font).Sum(p => p.Width);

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

    private void DrawLabel(List<DrawCommand> commands, string text, double x, double baselineY,
        FontStyle style, PdfColor color, string align)
    {
        var pieces = ShapePieces(text, style);
        double width = pieces.Sum(p => p.Width);
        double cursorX = align == "center" ? x - width / 2 : align == "right" ? x - width : x;
        var runText = new StringBuilder();
        var runGlyphs = new List<ShapedGlyph>();
        FontSource? runFont = null;
        double runWidth = 0;

        void Flush()
        {
            if (runFont is not null && runGlyphs.Count > 0)
                commands.Add(new DrawTextCommand(cursorX, baselineY, runText.ToString(),
                    runGlyphs.ToArray(), runFont, style.Size, color));
            cursorX += runWidth;
            runText.Clear();
            runGlyphs.Clear();
            runFont = null;
            runWidth = 0;
        }

        foreach (var piece in pieces)
        {
            if (runFont is not null && runFont.Key != piece.Font.Key) Flush();
            runFont = piece.Font;
            runText.Append(piece.Text);
            runGlyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
        }
        Flush();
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

    private string FormatCellText(CellModel? cell, CellStyleModel style)
    {
        if (cell is null || cell.Text.Length == 0) return string.Empty;
        if (!cell.IsNumber) return cell.Text;
        return NumberFormatter.Format(cell.NumberValue, style, _model.Date1904, _warnings);
    }

    // ---------------- 页眉页脚 ----------------

    private void DrawHeaderFooter(List<DrawCommand> commands, SheetModel sheet,
        int pageNumber, int totalPages)
    {
        var page = sheet.PageSetup;
        var hf = page.HeaderFooter;
        string? header = hf.HeaderFor(pageNumber);
        string? footer = hf.FooterFor(pageNumber);
        var font = new FontStyle("Arial", HeaderFooterFontSize);
        PdfColor color = new(100, 100, 100);
        double usableW = Math.Max(10, page.PaperWidth - page.LeftMargin - page.RightMargin);
        double leftX = page.LeftMargin;
        double centerX = leftX + usableW / 2;
        double rightX = page.PaperWidth - page.RightMargin;
        double headerY = page.PaperHeight - Math.Max(6, page.HeaderMargin) + 2.5;
        double footerY = Math.Max(6, page.FooterMargin) - 2.5;

        if (!string.IsNullOrEmpty(header))
            DrawHeaderFooterSections(commands, header!, sheet.Name, pageNumber, totalPages,
                leftX, centerX, rightX, headerY, font, color);
        if (!string.IsNullOrEmpty(footer))
            DrawHeaderFooterSections(commands, footer!, sheet.Name, pageNumber, totalPages,
                leftX, centerX, rightX, footerY, font, color);
    }

    private void DrawHeaderFooterSections(List<DrawCommand> commands, string raw, string sheetName,
        int pageNumber, int totalPages, double leftX, double centerX, double rightX, double baselineY,
        FontStyle font, PdfColor color)
    {
        var sections = new Dictionary<char, StringBuilder> { ['L'] = new(), ['C'] = new(), ['R'] = new() };
        char current = 'C';
        bool hasMarkers = false;
        for (int i = 0; i < raw.Length; i++)
        {
            if (raw[i] == '&' && i + 1 < raw.Length)
            {
                char code = raw[++i];
                if (code is 'L' or 'C' or 'R')
                {
                    current = code;
                    hasMarkers = true;
                    continue;
                }
                switch (code)
                {
                    case 'P': sections[current].Append(pageNumber.ToString(Inv)); break;
                    case 'N': sections[current].Append(totalPages.ToString(Inv)); break;
                    case 'D': sections[current].Append(DateTime.Today.ToString("yyyy-MM-dd", Inv)); break;
                    case 'T': sections[current].Append(DateTime.Now.ToString("HH:mm", Inv)); break;
                    case 'A': sections[current].Append(sheetName); break;
                    case 'F': sections[current].Append("工作簿"); break;
                    case '&': sections[current].Append('&'); break;
                    default: sections[current].Append(code); break;
                }
                continue;
            }
            sections[current].Append(raw[i]);
        }
        if (!hasMarkers)
        {
            sections['C'].Clear();
            for (int i = 0; i < raw.Length; i++)
            {
                if (raw[i] == '&' && i + 1 < raw.Length)
                {
                    char code = raw[++i];
                    switch (code)
                    {
                        case 'P': sections['C'].Append(pageNumber.ToString(Inv)); break;
                        case 'N': sections['C'].Append(totalPages.ToString(Inv)); break;
                        case 'D': sections['C'].Append(DateTime.Today.ToString("yyyy-MM-dd", Inv)); break;
                        case 'T': sections['C'].Append(DateTime.Now.ToString("HH:mm", Inv)); break;
                        case 'A': sections['C'].Append(sheetName); break;
                        case 'F': sections['C'].Append("工作簿"); break;
                        case '&': sections['C'].Append('&'); break;
                        default: sections['C'].Append(code); break;
                    }
                }
                else sections['C'].Append(raw[i]);
            }
        }
        if (sections['L'].Length > 0) DrawLabel(commands, sections['L'].ToString(), leftX, baselineY, font, color, "left");
        if (sections['C'].Length > 0) DrawLabel(commands, sections['C'].ToString(), centerX, baselineY, font, color, "center");
        if (sections['R'].Length > 0) DrawLabel(commands, sections['R'].ToString(), rightX, baselineY, font, color, "right");
    }

    // ---------------- 打印区域 ----------------

    private static bool TryParsePrintArea(string raw, out int r1, out int r2, out int c1, out int c2)
    {
        r1 = r2 = c1 = c2 = 0;
        string first = raw.Split(',')[0].Trim();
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

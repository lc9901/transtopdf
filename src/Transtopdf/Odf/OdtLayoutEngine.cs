using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Odf;

/// <summary>
/// ODT 布局引擎：唯一几何来源。以 OdfPageLayout 为准，处理页眉页脚、段落折行对齐、
/// 标题 /Outlines、表格跨页重复表头、内联与绝对定位图像/文本框；页码字段通过两遍布局回填。
/// 坐标系：内部行顶自页顶向下，输出指令转为 PDF point（原点左下、Y 轴向上）。
/// </summary>
internal sealed class OdtLayoutEngine
{
    public const int MaxPages = 500;
    private const double BaselineFactor = 1.12;
    private static readonly PdfColor RuleColor = new(180, 186, 196);

    private readonly OdfDocument _doc;
    private readonly OdfTextLayout _text;
    private readonly WarningSink _warnings;
    private readonly OdfPageLayout _page;

    public OdtLayoutEngine(OdfDocument doc, OdfTextLayout text, WarningSink warnings)
    {
        _doc = doc;
        _text = text;
        _warnings = warnings;
        _page = doc.PageLayout;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        int total = Render(totalPagesHint: 1).Count;
        return Render(total);
    }

    private List<PdfPage> Render(int totalPagesHint)
    {
        double pageW = _page.Width;
        double pageH = _page.Height;
        double left = _page.MarginLeft;
        double right = pageW - _page.MarginRight;
        double width = _page.ContentWidth;
        double footerReserved = _doc.Footer.HasContent ? 36 : 0;
        double minY = _page.MarginBottom + footerReserved;

        var pages = new List<PdfPage>();
        var commands = new List<DrawCommand>();
        var annotations = new List<PdfLinkAnnotation>();
        _doc.Outlines.Clear();
        var outlines = _doc.Outlines;
        double yTop = pageH - _page.MarginTop;
        bool overflow = false;

        void HeaderFooter(OdfHeaderFooter hf, double topY, int pageIndex)
        {
            DrawHeaderFooter(commands, annotations, hf, left, width, topY, pageIndex, totalPagesHint);
        }

        if (_doc.Header.HasContent)
        {
            HeaderFooter(_doc.Header, pageH - _page.MarginTop + 10, 0);
            yTop = pageH - _page.MarginTop + 10 - 28;
        }
        if (_doc.Footer.HasContent)
            HeaderFooter(_doc.Footer, _page.MarginBottom * 0.55, 0);

        foreach (var block in _doc.Blocks)
        {
            if (block is OdfParagraphBlock pb)
            {
                double h = MeasureParagraph(pb.Paragraph, width);
                if (yTop - h < minY && yTop < pageH - _page.MarginTop + 1)
                {
                    if (pages.Count >= MaxPages) { overflow = true; break; }
                    Flush();
                }
                DrawParagraph(commands, annotations, outlines, pb.Paragraph, left, width, yTop, pages.Count, totalPagesHint);
                yTop -= h;
            }
            else if (block is OdfTableBlock tb)
            {
                double headerH = tb.Table.Rows.Count > 0 && (tb.Table.HeaderRowCount > 0 || tb.Table.Rows[0].IsHeader)
                    ? MeasureTableRow(tb.Table, tb.Table.Rows[0], width) : 0;
                double firstDataH = tb.Table.Rows.Count > 1 ? MeasureTableRow(tb.Table, tb.Table.Rows[1], width) : 0;
                if (yTop - headerH - firstDataH < minY && yTop < pageH - _page.MarginTop + 1)
                {
                    if (pages.Count >= MaxPages) { overflow = true; break; }
                    Flush();
                }
                yTop = DrawTable(commands, annotations, outlines, tb.Table, left, width, yTop, minY,
                    pages, totalPagesHint, ref overflow);
                if (overflow) break;
            }
            else if (block is OdfFrameBlock fb)
            {
                double h = fb.Frame.IsAbsolute ? 0 : Math.Max(fb.Frame.Height, fb.Frame.Image is null ? 0 : fb.Frame.Height);
                if (yTop - h < minY && yTop < pageH - _page.MarginTop + 1)
                {
                    if (pages.Count >= MaxPages) { overflow = true; break; }
                    Flush();
                }
                DrawFrame(commands, annotations, outlines, fb.Frame, left, width, yTop, pageH, pages.Count, totalPagesHint);
                if (!fb.Frame.IsAbsolute) yTop -= h;
            }
        }

        if (overflow) _warnings.Add($"ODT 超过 {MaxPages} 页上限，已截断后续内容。");
        Flush();
        return pages;

        void Flush()
        {
            pages.Add(new PdfPage(pageW, pageH, commands.ToArray(),
                annotations.Count > 0 ? annotations.ToArray() : null));
            commands.Clear();
            annotations.Clear();
            yTop = pageH - _page.MarginTop;
            if (_doc.Header.HasContent)
            {
                HeaderFooter(_doc.Header, pageH - _page.MarginTop + 10, pages.Count);
                yTop = pageH - _page.MarginTop + 10 - 28;
            }
            if (_doc.Footer.HasContent)
                HeaderFooter(_doc.Footer, _page.MarginBottom * 0.55, pages.Count);
        }
    }

    // ---------------- 段落 ----------------

    private OdfParagraph ResolveFields(OdfParagraph para, int pageIndex, int totalPages)
    {
        if (!para.Runs.Any(r => r.Text.Contains('\uE000'))) return para;
        var copy = new OdfParagraph
        {
            Style = para.Style, OutlineLevel = para.OutlineLevel, ListMarker = para.ListMarker,
            PageField = para.PageField,
        };
        copy.Runs.AddRange(OdfInlineParser.ResolveFields(para.Runs, pageIndex + 1, totalPages));
        return copy;
    }

    private double MeasureParagraph(OdfParagraph para, double width)
    {
        double marginL = para.Style.MarginLeft ?? 0;
        double marginR = para.Style.MarginRight ?? 0;
        double indent = para.Style.TextIndent ?? 0;
        double lw = Math.Max(12, width - marginL - marginR - Math.Max(0, indent));
        var lines = _text.Wrap(para, lw);
        return lines.Count * _text.LineHeight(para.Style) +
               (para.Style.MarginTop ?? 0) + (para.Style.MarginBottom ?? 0);
    }

    private void DrawParagraph(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        List<PdfOutlineItem> outlines, OdfParagraph para, double left, double width,
        double yTop, int pageIndex, int totalPages)
    {
        para = ResolveFields(para, pageIndex, totalPages);
        double fontSize = _text.FontSize(para.Style);
        double lineH = _text.LineHeight(para.Style);
        double marginL = para.Style.MarginLeft ?? 0;
        double marginR = para.Style.MarginRight ?? 0;
        double indent = para.Style.TextIndent ?? 0;
        double lw = Math.Max(12, width - marginL - marginR - Math.Max(0, indent));
        var lines = _text.Wrap(para, lw);
        yTop -= para.Style.MarginTop ?? 0;

        for (int i = 0; i < lines.Count; i++)
        {
            double lineX = left + marginL + (i == 0 ? indent : 0);
            string align = para.Style.TextAlign ?? "start";
            if (align is "center" or "middle")
                lineX = left + marginL + (lw - lines[i].Width) / 2;
            else if (align is "end" or "right")
                lineX = left + width - marginR - lines[i].Width;

            double baseline = yTop - fontSize * BaselineFactor;
            _text.Draw(commands, annotations, lines[i], lineX, baseline, fontSize, lineH);

            if (para.OutlineLevel > 0 && i == 0 && lines[i].Pieces.Count > 0)
            {
                string title = string.Concat(lines[i].Pieces.Select(p => p.Text)).Trim();
                if (title.Length > 0)
                    outlines.Add(new PdfOutlineItem(title, new PdfDestination(pageIndex, lineX, baseline + fontSize * 0.8),
                        para.OutlineLevel - 1));
            }
            yTop -= lineH;
        }
    }

    private void DrawHeaderFooter(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        OdfHeaderFooter hf, double left, double width, double topY, int pageIndex, int totalPages)
    {
        double slot = width / 3;
        OdfHeaderFooter resolved = new();
        foreach (var p in hf.Left) resolved.Left.Add(ResolveFields(p, pageIndex, totalPages));
        foreach (var p in hf.Center) resolved.Center.Add(ResolveFields(p, pageIndex, totalPages));
        foreach (var p in hf.Right) resolved.Right.Add(ResolveFields(p, pageIndex, totalPages));
        DrawColumn(commands, annotations, resolved.Left, left, slot, topY, pageIndex, totalPages);
        DrawColumn(commands, annotations, resolved.Center, left + slot, slot, topY, pageIndex, totalPages);
        DrawColumn(commands, annotations, resolved.Right, left + slot * 2, slot, topY, pageIndex, totalPages);
        // 页眉分隔细线；页脚在底部画细线
        if (topY > _page.Height * 0.5)
            commands.Add(new DrawLineCommand(left, topY - 24, left + width, topY - 24, RuleColor, 0.5));
    }

    private void DrawColumn(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        List<OdfParagraph> paragraphs, double left, double slotWidth, double topY,
        int pageIndex, int totalPages)
    {
        double y = topY;
        foreach (var para in paragraphs)
        {
            double fs = _text.FontSize(para.Style);
            double lh = _text.LineHeight(para.Style);
            foreach (var line in _text.Wrap(para, slotWidth))
            {
                double x = para.Style.TextAlign is "center" or "middle"
                    ? left + (slotWidth - line.Width) / 2
                    : para.Style.TextAlign is "end" or "right"
                        ? left + slotWidth - line.Width : left;
                _text.Draw(commands, annotations, line, x, y - fs * BaselineFactor, fs, lh);
                y -= lh;
            }
        }
    }

    // ---------------- 表格 ----------------

    private double[] TableColumnWidths(OdfTable table, double width)
    {
        int n = table.ColumnWidths.Count;
        if (n == 0 && table.Rows.Count > 0) n = table.Rows.Max(r => r.Cells.Count);
        n = Math.Max(1, n);
        double[] result = new double[n];
        double known = table.ColumnWidths.Take(n).Sum();
        if (known > 1)
        {
            double scale = width / known;
            for (int c = 0; c < n; c++)
                result[c] = (c < table.ColumnWidths.Count ? table.ColumnWidths[c] : 0) * scale;
        }
        else
        {
            for (int c = 0; c < n; c++) result[c] = width / n;
        }
        return result;
    }

    private double MeasureTableRow(OdfTable table, OdfTableRow row, double width)
    {
        double[] colW = TableColumnWidths(table, width);
        double maxH = row.Style.RowHeight ?? 0;
        double padX = 4, padY = 2;
        for (int c = 0; c < row.Cells.Count; c++)
        {
            var cell = row.Cells[c];
            if (cell.Covered) continue;
            double cellW = CellSpanWidth(colW, c, cell.ColSpan) - padX * 2;
            double h = padY * 2;
            foreach (var p in cell.Paragraphs)
                h += _text.Wrap(p, Math.Max(8, cellW)).Count * _text.LineHeight(p.Style);
            maxH = Math.Max(maxH, h);
        }
        return Math.Max(12, maxH);
    }

    private static double CellSpanWidth(double[] colW, int col, int span)
    {
        double w = 0;
        for (int i = col; i < Math.Min(colW.Length, col + span); i++) w += colW[i];
        return w > 0 ? w : (colW.Length > 0 ? colW[^1] : 0);
    }

    private double DrawTable(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        List<PdfOutlineItem> outlines, OdfTable table, double left, double width, double yTop,
        double minY, List<PdfPage> pages, int totalPagesHint, ref bool overflow)
    {
        double[] colW = TableColumnWidths(table, width);
        double[] colX = new double[colW.Length + 1];
        colX[0] = left;
        for (int c = 0; c < colW.Length; c++) colX[c + 1] = colX[c] + colW[c];

        int firstData = table.HeaderRowCount > 0 ? Math.Min(table.HeaderRowCount, table.Rows.Count) : 0;
        bool headerEnabled = table.HeaderRowCount > 0 || table.Rows.Any(r => r.IsHeader);

        void DrawHeader()
        {
            for (int r = 0; r < firstData; r++)
            {
                double h = MeasureTableRow(table, table.Rows[r], width);
                DrawTableRow(commands, annotations, outlines, table, table.Rows[r], colX, colW,
                    yTop, h, pages.Count, totalPagesHint);
                yTop -= h;
            }
        }

        DrawHeader();
        for (int r = firstData; r < table.Rows.Count; r++)
        {
            double h = MeasureTableRow(table, table.Rows[r], width);
            if (yTop - h < minY && yTop < _page.Height - _page.MarginTop + 1)
            {
                if (pages.Count >= MaxPages) { overflow = true; return yTop; }
                pages.Add(new PdfPage(_page.Width, _page.Height, commands.ToArray(),
                    annotations.Count > 0 ? annotations.ToArray() : null));
                commands.Clear();
                annotations.Clear();
                yTop = _page.Height - _page.MarginTop;
                if (_doc.Header.HasContent)
                    DrawHeaderFooter(commands, annotations, _doc.Header, left, width,
                        _page.Height - _page.MarginTop + 10, pages.Count, totalPagesHint);
                if (_doc.Footer.HasContent)
                    DrawHeaderFooter(commands, annotations, _doc.Footer, left, width,
                        _page.MarginBottom * 0.55, pages.Count, totalPagesHint);
                if (headerEnabled) DrawHeader();
            }
            DrawTableRow(commands, annotations, outlines, table, table.Rows[r], colX, colW,
                yTop, h, pages.Count, totalPagesHint);
            yTop -= h;
        }
        return yTop;
    }

    private void DrawTableRow(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        List<PdfOutlineItem> outlines, OdfTable table, OdfTableRow row, double[] colX, double[] colW,
        double yTop, double height, int pageIndex, int totalPagesHint)
    {
        double bottom = yTop - height;
        double padX = 4, padY = 2;
        for (int c = 0; c < row.Cells.Count && c < colW.Length; c++)
        {
            var cell = row.Cells[c];
            if (cell.Covered) continue;
            double x = colX[c];
            double w = CellSpanWidth(colW, c, cell.ColSpan);
            if (cell.Style.Background is not null)
                commands.Add(new DrawRectangleCommand(x, bottom, w, height, cell.Style.Background, null, 0));
            double borderW = cell.Style.BorderWidth ?? 0.5;
            var borderColor = cell.Style.BorderColor ?? RuleColor;
            commands.Add(new DrawRectangleCommand(x, bottom, w, height, null, borderColor, borderW));

            double cy = yTop - padY - (cell.Style.PaddingTop ?? 0);
            double textW = Math.Max(8, w - padX * 2 - (cell.Style.PaddingLeft ?? 0) - (cell.Style.PaddingRight ?? 0));
            double tx = x + padX + (cell.Style.PaddingLeft ?? 0);
            foreach (var p in cell.Paragraphs)
            {
                ResolveCellParagraph(p, pageIndex, totalPagesHint);
                double fs = _text.FontSize(p.Style);
                double lh = _text.LineHeight(p.Style);
                foreach (var line in _text.Wrap(p, textW))
                {
                    double lx = tx;
                    if (p.Style.TextAlign is "center" or "middle") lx = tx + (textW - line.Width) / 2;
                    else if (p.Style.TextAlign is "end" or "right") lx = tx + textW - line.Width;
                    _text.Draw(commands, annotations, line, lx, cy - fs * BaselineFactor, fs, lh);
                    cy -= lh;
                }
            }
        }
    }

    private static void ResolveCellParagraph(OdfParagraph para, int pageIndex, int totalPages)
    {
        if (!para.Runs.Any(r => r.Text.Contains('\uE000'))) return;
        var resolved = OdfInlineParser.ResolveFields(para.Runs, pageIndex + 1, totalPages);
        para.Runs.Clear();
        para.Runs.AddRange(resolved);
    }

    // ---------------- 帧 ----------------

    private void DrawFrame(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        List<PdfOutlineItem> outlines, OdfFrame frame, double left, double width, double yTop,
        double pageH, int pageIndex, int totalPagesHint)
    {
        if (frame.Image is not null)
        {
            double w = frame.Width > 0 ? frame.Width : Math.Min(width, frame.Image.PixelWidth * 0.75);
            double scale = Math.Min(1, w / frame.Image.PixelWidth);
            w = frame.Image.PixelWidth * scale;
            double h = frame.Image.PixelHeight * scale;
            double x = frame.IsAbsolute ? frame.X : left + (width - w) / 2;
            double py = frame.IsAbsolute ? pageH - frame.Y - h : yTop - h;
            commands.Add(new DrawImageCommand(x, py, w, h, frame.Image));
            return;
        }

        double boxX = frame.IsAbsolute ? frame.X : left;
        double boxW = frame.Width > 0 ? Math.Min(frame.Width, width) : width;
        double boxTop = frame.IsAbsolute ? pageH - frame.Y : yTop;
        double boxH = frame.Height;
        if (frame.Style.Background is not null || frame.Style.BorderColor is not null)
            commands.Add(new DrawRectangleCommand(boxX, boxTop - boxH, boxW, boxH,
                frame.Style.Background, frame.Style.BorderColor, frame.Style.BorderWidth ?? 0.5));

        double cy = boxTop - 4;
        foreach (var p in frame.Paragraphs)
        {
            var resolved = ResolveFieldsLocal(p, pageIndex, totalPagesHint);
            double fs = _text.FontSize(resolved.Style);
            double lh = _text.LineHeight(resolved.Style);
            foreach (var line in _text.Wrap(resolved, Math.Max(8, boxW - 8)))
            {
                _text.Draw(commands, annotations, line, boxX + 4, cy - fs * BaselineFactor, fs, lh);
                cy -= lh;
            }
        }
    }

    private static OdfParagraph ResolveFieldsLocal(OdfParagraph para, int pageIndex, int totalPages)
    {
        if (!para.Runs.Any(r => r.Text.Contains('\uE000'))) return para;
        var copy = new OdfParagraph { Style = para.Style, OutlineLevel = para.OutlineLevel };
        copy.Runs.AddRange(OdfInlineParser.ResolveFields(para.Runs, pageIndex + 1, totalPages));
        return copy;
    }
}

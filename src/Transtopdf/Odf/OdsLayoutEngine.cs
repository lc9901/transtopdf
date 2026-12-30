using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Odf;

/// <summary>
/// ODS 网格布局引擎：唯一几何来源。逐工作表从新页起排，自动列宽与折行、
/// 合并单元格跨行矩形、单元格样式与边框、跨页重复表头；坐标系转为 PDF point（原点左下）。
/// </summary>
internal sealed class OdsLayoutEngine
{
    public const int MaxPages = 500;
    private const double BaselineFactor = 1.1;
    private const double PadX = 4.0;
    private const double PadY = 2.0;
    private static readonly PdfColor BorderColor = new(180, 186, 196);

    private readonly OdfDocument _doc;
    private readonly OdfTextLayout _text;
    private readonly WarningSink _warnings;
    private readonly OdfPageLayout _page;

    public OdsLayoutEngine(OdfDocument doc, OdfTextLayout text, WarningSink warnings)
    {
        _doc = doc;
        _text = text;
        _warnings = warnings;
        _page = doc.PageLayout;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        var pages = new List<PdfPage>();
        var commands = new List<DrawCommand>();
        var annotations = new List<PdfLinkAnnotation>();
        double left = _page.MarginLeft;
        double width = _page.ContentWidth;
        double yTop = _page.Height - _page.MarginTop;
        double minY = _page.MarginBottom;
        bool overflow = false;

        void Flush()
        {
            pages.Add(new PdfPage(_page.Width, _page.Height, commands.ToArray(),
                annotations.Count > 0 ? annotations.ToArray() : null));
            commands.Clear();
            annotations.Clear();
            yTop = _page.Height - _page.MarginTop;
        }

        foreach (var table in _doc.Tables)
        {
            if (table.Rows.Count == 0) continue;
            if (commands.Count > 0) Flush(); // 每张工作表另起一页

            double[] colW = AllocateColumns(table, width);
            double[] colX = new double[colW.Length + 1];
            colX[0] = left;
            for (int c = 0; c < colW.Length; c++) colX[c + 1] = colX[c] + colW[c];
            double[] rowH = MeasureRows(table, colW);

            int headerCount = table.HeaderRowCount > 0 ? Math.Min(table.HeaderRowCount, table.Rows.Count)
                : (table.Rows[0].IsHeader ? 1 : 0);
            bool repeatHeader = headerCount > 0;

            void DrawHeader()
            {
                for (int r = 0; r < headerCount; r++)
                {
                    DrawRow(commands, annotations, table, r, colX, colW, rowH, yTop, pages.Count);
                    yTop -= rowH[r];
                }
            }

            DrawHeader();
            for (int r = headerCount; r < table.Rows.Count; r++)
            {
                double h = rowH[r];
                if (yTop - h < minY && yTop < _page.Height - _page.MarginTop + 1)
                {
                    if (pages.Count >= MaxPages) { overflow = true; break; }
                    Flush();
                    if (repeatHeader) DrawHeader();
                }
                DrawRow(commands, annotations, table, r, colX, colW, rowH, yTop, pages.Count);
                yTop -= h;
            }
            if (overflow) break;
        }

        if (overflow) _warnings.Add($"ODS 超过 {MaxPages} 页上限，已截断后续内容。");
        if (commands.Count > 0 || pages.Count == 0) Flush();
        return pages;
    }

    private double[] AllocateColumns(OdfTable table, double width)
    {
        int cols = Math.Max(1, table.ColumnWidths.Count > 0
            ? table.ColumnWidths.Count
            : table.Rows.Max(r => r.Cells.Count));
        double[] natural = new double[cols];
        bool hasExplicit = table.ColumnWidths.Count >= cols && table.ColumnWidths.Take(cols).Sum() > 1;
        if (hasExplicit)
        {
            double known = table.ColumnWidths.Take(cols).Sum();
            for (int c = 0; c < cols; c++) natural[c] = table.ColumnWidths[c] * width / known;
            return natural;
        }

        for (int c = 0; c < cols; c++)
        {
            double max = 0;
            for (int r = 0; r < table.Rows.Count; r++)
            {
                if (c >= table.Rows[r].Cells.Count) continue;
                var cell = table.Rows[r].Cells[c];
                if (cell.Covered) continue;
                foreach (var p in cell.Paragraphs)
                {
                    double w = _text.Wrap(p, 100_000).Max(l => l.Width);
                    if (w > max) max = w;
                }
            }
            natural[c] = Math.Max(24, max + PadX * 2);
        }

        double cap = width * 0.45;
        double minAllowed = Math.Min(Math.Max(40.0, 56.0), width / cols);
        double[] result = new double[cols];
        for (int c = 0; c < cols; c++) result[c] = Math.Clamp(natural[c], minAllowed, cap);
        for (int iter = 0; iter < 5; iter++)
        {
            double total = result.Sum();
            for (int c = 0; c < cols; c++)
                result[c] = Math.Clamp(result[c] * (width / total), minAllowed, cap);
        }
        double residual = width - result.Sum();
        if (Math.Abs(residual) > 1e-6)
        {
            int widest = 0;
            for (int c = 1; c < cols; c++) if (result[c] > result[widest]) widest = c;
            result[widest] += residual;
        }
        return result;
    }

    private double[] MeasureRows(OdfTable table, double[] colW)
    {
        var heights = new double[table.Rows.Count];
        for (int r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            double h = row.Style.RowHeight ?? 0;
            for (int c = 0; c < row.Cells.Count && c < colW.Length; c++)
            {
                var cell = row.Cells[c];
                if (cell.Covered) continue;
                double textW = Math.Max(8, CellSpanWidth(colW, c, cell.ColSpan) - PadX * 2);
                double ch = PadY * 2 + (cell.Style.PaddingTop ?? 0) + (cell.Style.PaddingBottom ?? 0);
                foreach (var p in cell.Paragraphs)
                    ch += _text.Wrap(p, textW).Count * _text.LineHeight(p.Style);
                h = Math.Max(h, ch);
            }
            heights[r] = Math.Max(12, h);
        }
        return heights;
    }

    private static double CellSpanWidth(double[] colW, int col, int span)
    {
        double w = 0;
        for (int i = col; i < Math.Min(colW.Length, col + span); i++) w += colW[i];
        return w > 0 ? w : (colW.Length > 0 ? colW[^1] : 0);
    }

    private void DrawRow(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        OdfTable table, int r, double[] colX, double[] colW, double[] rowH, double yTop, int pageIndex)
    {
        var row = table.Rows[r];
        for (int c = 0; c < row.Cells.Count && c < colW.Length; c++)
        {
            var cell = row.Cells[c];
            if (cell.Covered) continue;
            double x = colX[c];
            double w = CellSpanWidth(colW, c, cell.ColSpan);
            double h = 0;
            for (int k = r; k < Math.Min(table.Rows.Count, r + cell.RowSpan); k++) h += rowH[k];
            if (h <= 0) h = rowH[r];
            double bottom = yTop - h;

            if (cell.Style.Background is not null)
                commands.Add(new DrawRectangleCommand(x, bottom, w, h, cell.Style.Background, null, 0));
            commands.Add(new DrawRectangleCommand(x, bottom, w, h, null,
                cell.Style.BorderColor ?? BorderColor, cell.Style.BorderWidth ?? 0.5));

            double padX = PadX + (cell.Style.PaddingLeft ?? 0);
            double textW = Math.Max(8, w - padX * 2);
            double cy = yTop - PadY - (cell.Style.PaddingTop ?? 0);

            foreach (var p in cell.Paragraphs)
            {
                double fs = _text.FontSize(p.Style);
                double lh = _text.LineHeight(p.Style);
                foreach (var line in _text.Wrap(p, textW))
                {
                    double lx = x + padX;
                    if (p.Style.TextAlign is "center" or "middle") lx = x + (w - line.Width) / 2;
                    else if (p.Style.TextAlign is "end" or "right") lx = x + w - padX - line.Width;
                    double baseline = cy - fs * BaselineFactor;
                    if (p.Style.VerticalAlign == "middle" && cell.Paragraphs.Count == 1 && h > lh)
                        baseline = bottom + (h - lh) / 2 + fs * 0.75;
                    _text.Draw(commands, annotations, line, lx, baseline, fs, lh);
                    cy -= lh;
                }
            }
        }
    }
}

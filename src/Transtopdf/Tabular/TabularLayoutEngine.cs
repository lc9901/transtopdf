using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Tabular;

/// <summary>
/// CSV / TSV 表格布局引擎：唯一几何来源。A4 纵向、列宽按自然宽度比例铺满版心，
/// 单元格内按脚本分段折行，首行表头加粗带底纹并在续页重复，行超整页高时按折行切片续排。
/// 坐标系：内部行顶自页顶向下累计，输出指令时转为 PDF point（原点左下、Y 轴向上）。
/// </summary>
internal sealed class TabularLayoutEngine
{
    public const double PageWidth = 595.28;
    public const double PageHeight = 841.89;
    public const double MarginX = 36.0;
    public const double MarginTop = 48.0;
    public const double MarginBottom = 48.0;
    public const double FontSize = 9.0;
    public const double LineHeight = 12.5;
    public const double CellPaddingX = 4.0;
    public const double CellPaddingY = 2.0;
    public const double MinColumnWidth = 40.0;
    public const double BorderWidth = 0.5;
    public const int MaxPages = 500;
    private const double BaselineFactor = 1.1;

    private static readonly PdfColor BorderColor = new(180, 186, 196);
    private static readonly PdfColor HeaderFill = new(238, 241, 245);

    private readonly TabularDocument _model;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly string _fontFamily;
    private readonly Dictionary<(bool Bold, bool EastAsian), FontSource> _fontCache = new();

    public TabularLayoutEngine(TabularDocument model, FontResolver fonts, WarningSink warnings,
        ConversionOptions options)
    {
        _model = model;
        _fonts = fonts;
        _warnings = warnings;
        _fontFamily = options.DefaultFontFamily;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        if (_model.Rows.Count == 0)
            return new[] { new PdfPage(PageWidth, PageHeight, Array.Empty<DrawCommand>()) };

        int colCount = _model.Rows[0].Cells.Count;
        double usableW = PageWidth - MarginX * 2;
        double[] colWidths = AllocateColumns(colCount, usableW);
        double[] colX = new double[colCount + 1];
        colX[0] = MarginX;
        for (int c = 0; c < colCount; c++) colX[c + 1] = colX[c] + colWidths[c];

        List<RenderRow> renderRows = BuildRenderRows(colWidths);
        RenderRow header = renderRows[0];

        var pages = new List<PdfPage>();
        var commands = new List<DrawCommand>();
        double yTop = PageHeight - MarginTop;
        double minY = MarginBottom;
        bool overflow = false;

        void DrawHeader()
        {
            DrawRow(commands, header, yTop, colX, colWidths);
            yTop -= header.Height;
        }

        DrawHeader();
        foreach (var row in renderRows.Skip(1))
        {
            if (yTop - row.Height < minY - 0.01)
            {
                // pages.Count 是已完成页数，用 >= 才能保证恰好输出 MaxPages 页
                if (pages.Count >= MaxPages)
                {
                    overflow = true;
                    break;
                }
                pages.Add(new PdfPage(PageWidth, PageHeight, commands.ToArray()));
                commands.Clear();
                yTop = PageHeight - MarginTop;
                DrawHeader();
            }
            DrawRow(commands, row, yTop, colX, colWidths);
            yTop -= row.Height;
        }

        if (overflow)
            _warnings.Add($"表格超过 {MaxPages} 页上限，已截断后续内容。");

        if (commands.Count > 0 || pages.Count == 0)
            pages.Add(new PdfPage(PageWidth, PageHeight, commands.ToArray()));
        return pages;
    }

    // ---------------- 列宽 ----------------

    private double[] AllocateColumns(int colCount, double usableW)
    {
        double[] natural = new double[colCount];
        for (int c = 0; c < colCount; c++)
        {
            double max = 0;
            for (int r = 0; r < _model.Rows.Count; r++)
            {
                double w = MeasureCellSingleLine(_model.Rows[r].Cells[c].Text, bold: r == 0);
                if (w > max) max = w;
            }
            natural[c] = Math.Max(24, max + CellPaddingX * 2);
        }

        // 单列自然宽封顶为版心的 45%，避免一列超长 URL 把其余列压成竖条；
        // 同时为每列保留最小宽，迭代缩放使总宽精确铺满版心。
        double cap = usableW * 0.45;
        double minAllowed = Math.Min(Math.Max(MinColumnWidth, 56.0), usableW / colCount);
        double[] widths = new double[colCount];
        for (int c = 0; c < colCount; c++)
            widths[c] = Math.Clamp(natural[c], minAllowed, cap);

        for (int iter = 0; iter < 5; iter++)
        {
            double total = widths.Sum();
            double factor = usableW / total;
            for (int c = 0; c < colCount; c++)
                widths[c] = Math.Clamp(widths[c] * factor, minAllowed, cap);
        }

        double residual = usableW - widths.Sum();
        if (Math.Abs(residual) > 1e-6)
        {
            int widest = 0;
            for (int c = 1; c < colCount; c++) if (widths[c] > widths[widest]) widest = c;
            widths[widest] += residual;
        }
        return widths;
    }

    private double MeasureCellSingleLine(string text, bool bold)
    {
        double max = 0;
        foreach (string line in SplitExplicitLines(text))
        {
            double w = ShapePieces(line, bold).Sum(p => p.Width);
            if (w > max) max = w;
        }
        return max;
    }

    // ---------------- 单元格折行与行切片 ----------------

    private List<RenderRow> BuildRenderRows(double[] colWidths)
    {
        var result = new List<RenderRow>();
        double usableH = PageHeight - MarginTop - MarginBottom;
        int maxLinesPerChunk = Math.Max(1, (int)Math.Floor((usableH - CellPaddingY * 2) / LineHeight));

        for (int r = 0; r < _model.Rows.Count; r++)
        {
            bool isHeader = r == 0;
            var cells = new List<List<List<Piece>>>(colWidths.Length);
            int maxLines = 1;
            for (int c = 0; c < colWidths.Length; c++)
            {
                double textW = Math.Max(8, colWidths[c] - CellPaddingX * 2);
                var lines = new List<List<Piece>>();
                foreach (string line in SplitExplicitLines(_model.Rows[r].Cells[c].Text))
                    lines.AddRange(WrapPieces(ShapePieces(line, isHeader), textW));
                if (lines.Count == 0) lines.Add(new List<Piece>());
                cells.Add(lines);
                maxLines = Math.Max(maxLines, lines.Count);
            }

            if (maxLines <= maxLinesPerChunk)
            {
                result.Add(new RenderRow(cells, isHeader, maxLines * LineHeight + CellPaddingY * 2));
                continue;
            }

            // 单行高度超过整页可用高度：按折行切片跨页续排，避免内容被丢弃
            int chunks = (maxLines + maxLinesPerChunk - 1) / maxLinesPerChunk;
            for (int k = 0; k < chunks; k++)
            {
                var slice = new List<List<List<Piece>>>(cells.Count);
                int sliceLines = 0;
                for (int c = 0; c < cells.Count; c++)
                {
                    int from = k * maxLinesPerChunk;
                    int count = Math.Max(0, Math.Min(maxLinesPerChunk, cells[c].Count - from));
                    var part = count > 0 ? cells[c].GetRange(from, count) : new List<List<Piece>>();
                    if (part.Count == 0) part.Add(new List<Piece>());
                    slice.Add(part);
                    sliceLines = Math.Max(sliceLines, part.Count);
                }
                result.Add(new RenderRow(slice, isHeader && k == 0, sliceLines * LineHeight + CellPaddingY * 2));
            }
        }
        return result;
    }

    private static List<string> SplitExplicitLines(string text)
    {
        var lines = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '\r' || c == '\n')
            {
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                lines.Add(sb.ToString());
                sb.Clear();
            }
            else
            {
                sb.Append(c);
            }
        }
        lines.Add(sb.ToString());
        return lines;
    }

    // ---------------- 整形与折行 ----------------

    private List<Piece> ShapePieces(string text, bool bold)
    {
        var result = new List<Piece>();
        int i = 0;
        while (i < text.Length)
        {
            bool eastAsian = TextScript.IsEastAsian(text[i]);
            int start = i;
            while (i < text.Length && TextScript.IsEastAsian(text[i]) == eastAsian) i++;
            string chunk = text[start..i];
            FontSource font = ResolveFont(bold, eastAsian);
            foreach (var token in Tokenize(chunk, eastAsian))
            {
                var glyphs = _fonts.Shape(token.Text, font);
                double w = _fonts.MeasureWidth(glyphs, font, FontSize);
                result.Add(new Piece(token.Text, glyphs, font, w, token.IsSpace));
            }
        }
        return result;
    }

    private static List<(string Text, bool IsSpace)> Tokenize(string chunk, bool eastAsian)
    {
        var result = new List<(string, bool)>();
        int i = 0;
        while (i < chunk.Length)
        {
            char c = chunk[i];
            if (char.IsWhiteSpace(c))
            {
                int start = i;
                while (i < chunk.Length && char.IsWhiteSpace(chunk[i])) i++;
                result.Add((chunk[start..i], true));
            }
            else if (!eastAsian && IsWordChar(c))
            {
                int start = i;
                while (i < chunk.Length && IsWordChar(chunk[i])) i++;
                result.Add((chunk[start..i], false));
            }
            else
            {
                // CJK 与标点逐字填充，长 URL/连续字母按字符强拆
                result.Add((chunk[i].ToString(), false));
                i++;
            }
        }
        return result;
    }

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

    private List<List<Piece>> WrapPieces(List<Piece> pieces, double maxWidth)
    {
        var result = new List<List<Piece>>();
        var current = new List<Piece>();
        double width = 0;

        void FlushLine(bool trimTrailingSpace)
        {
            if (trimTrailingSpace)
            {
                while (current.Count > 0 && current[^1].IsSpace)
                {
                    width -= current[^1].Width;
                    current.RemoveAt(current.Count - 1);
                }
            }
            result.Add(current);
            current = new List<Piece>();
            width = 0;
        }

        foreach (var piece in pieces)
        {
            if (width + piece.Width <= maxWidth + 1e-6)
            {
                current.Add(piece);
                width += piece.Width;
                continue;
            }
            if (piece.IsSpace)
            {
                if (current.Count > 0) FlushLine(trimTrailingSpace: true);
                continue;
            }
            if (current.Count > 0) FlushLine(trimTrailingSpace: true);
            if (piece.Width <= maxWidth + 1e-6)
            {
                current.Add(piece);
                width = piece.Width;
                continue;
            }

            // 超宽 token 按字符（保留代理对）强拆
            int i = 0;
            while (i < piece.Text.Length)
            {
                int len = char.IsHighSurrogate(piece.Text[i]) && i + 1 < piece.Text.Length &&
                          char.IsLowSurrogate(piece.Text[i + 1]) ? 2 : 1;
                string ch = piece.Text.Substring(i, len);
                i += len;
                var glyphs = _fonts.Shape(ch, piece.Font);
                double chWidth = _fonts.MeasureWidth(glyphs, piece.Font, FontSize);
                if (current.Count > 0 && width + chWidth > maxWidth + 1e-6)
                    FlushLine(trimTrailingSpace: true);
                current.Add(new Piece(ch, glyphs, piece.Font, chWidth, false));
                width += chWidth;
            }
        }

        if (current.Count > 0 || result.Count == 0)
            FlushLine(trimTrailingSpace: true);
        return result;
    }

    // ---------------- 绘制 ----------------

    private void DrawRow(List<DrawCommand> commands, RenderRow row, double rowTop,
        double[] colX, double[] colWidths)
    {
        double bottom = rowTop - row.Height;
        for (int c = 0; c < colWidths.Length; c++)
        {
            double cellLeft = colX[c];
            double cellW = colWidths[c];
            if (row.IsHeader)
                commands.Add(new DrawRectangleCommand(cellLeft, bottom, cellW, row.Height, HeaderFill, null, 0));
            commands.Add(new DrawRectangleCommand(cellLeft, bottom, cellW, row.Height, null, BorderColor, BorderWidth));

            var lines = row.Cells[c];
            for (int lineIdx = 0; lineIdx < lines.Count; lineIdx++)
            {
                double baseline = rowTop - CellPaddingY - lineIdx * LineHeight - FontSize * BaselineFactor;
                DrawPieces(commands, lines[lineIdx], cellLeft + CellPaddingX, baseline, row.IsHeader);
            }
        }
    }

    private void DrawPieces(List<DrawCommand> commands, List<Piece> pieces, double x, double baselineY, bool bold)
    {
        if (pieces.Count == 0) return;
        var text = new StringBuilder();
        var glyphs = new List<ShapedGlyph>();
        FontSource? runFont = null;
        double cursorX = x;
        double runWidth = 0;

        void Flush()
        {
            if (runFont is not null && glyphs.Count > 0)
                commands.Add(new DrawTextCommand(cursorX, baselineY, text.ToString(),
                    glyphs.ToArray(), runFont, FontSize, PdfColor.Black));
            // 必须先累加宽度再清空，否则中英混排切换字体时下一分段会叠印
            cursorX += runWidth;
            text.Clear();
            glyphs.Clear();
            runFont = null;
            runWidth = 0;
        }

        foreach (var piece in pieces)
        {
            if (runFont is not null && runFont.Key != piece.Font.Key) Flush();
            runFont = piece.Font;
            text.Append(piece.Text);
            glyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
        }
        Flush();
    }

    private FontSource ResolveFont(bool bold, bool eastAsian)
    {
        var key = (bold, eastAsian);
        if (!_fontCache.TryGetValue(key, out FontSource? font))
        {
            font = _fonts.ResolveForScript(_fontFamily, bold, false, eastAsian);
            _fontCache[key] = font;
        }
        return font;
    }

    private sealed record Piece(string Text, IReadOnlyList<ShapedGlyph> Glyphs, FontSource Font,
        double Width, bool IsSpace);

    private sealed record RenderRow(List<List<List<Piece>>> Cells, bool IsHeader, double Height);
}

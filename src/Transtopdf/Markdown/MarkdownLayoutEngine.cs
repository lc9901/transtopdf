using System.Text;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Markdown;

/// <summary>
/// Markdown 布局引擎：唯一几何来源。A4 纵向（595.28 × 841.89 pt）、左右边距 60pt、
/// 上下边距 64pt、正文 10.5pt / 1.7 倍行距。内部用「距页顶向下」的光标 <see cref="_cursorY"/>
/// 排版，输出 DrawCommand 时转换为 PDF 左下原点、Y 轴向上。
/// 支持标题、段落（行内多字体/字号/颜色/链接）、列表与任务列表、引用、围栏代码块、GFM 表格、
/// 分隔线、本地 JPEG/PNG 图片与链接注释；跨页表格重复表头。
/// </summary>
internal sealed class MarkdownLayoutEngine
{
    /// <summary>A4 宽度（pt）。</summary>
    public const double PageWidth = 595.28;
    /// <summary>A4 高度（pt）。</summary>
    public const double PageHeight = 841.89;
    /// <summary>左右页边距（pt）。</summary>
    public const double MarginX = 60.0;
    /// <summary>上页边距（pt）。</summary>
    public const double MarginTop = 64.0;
    /// <summary>下页边距（pt）。</summary>
    public const double MarginBottom = 64.0;
    /// <summary>正文字号（pt）。</summary>
    public const double BodyFontSize = 10.5;
    /// <summary>正文行高倍数（行高 = 字号 × 1.7）。</summary>
    public const double BodyLineHeight = 1.7;
    /// <summary>列表每级缩进（pt）。</summary>
    public const double ListIndent = 18.0;
    /// <summary>引用块缩进（pt）与左侧竖线宽度（pt）。</summary>
    public const double QuoteIndent = 12.0;
    public const double QuoteBarWidth = 2.5;
    /// <summary>代码块内边距（pt）、字号与行高。</summary>
    public const double CodePadding = 6.0;
    public const double CodeFontSize = 9.0;
    public const double CodeLineHeight = 13.2;
    /// <summary>表格字号、单元格内边距与边框宽度。</summary>
    public const double TableFontSize = 9.5;
    public const double TablePaddingX = 3.0;
    public const double TablePaddingY = 2.5;
    public const double TableBorderWidth = 0.5;
    /// <summary>最大页数；超出截断并告警。</summary>
    public const int MaxPages = 500;
    /// <summary>基线距行顶的比例（相对行内基准字号）。</summary>
    private const double BaselineFactor = 1.08;
    /// <summary>代码/等宽字体家族（本机字体表已收录 Courier New，含粗体变体）。</summary>
    private const string CodeFamily = "Courier New";

    private static readonly PdfColor TextColor = new(31, 35, 40);
    private static readonly PdfColor HeadingColor = new(20, 24, 28);
    private static readonly PdfColor LinkColor = new(9, 105, 218);
    private static readonly PdfColor QuoteColor = new(89, 99, 110);
    private static readonly PdfColor SubtleColor = new(110, 119, 129);
    private static readonly PdfColor RuleColor = new(208, 215, 222);
    private static readonly PdfColor CodeBgColor = new(244, 246, 248);
    private static readonly PdfColor CodeTextColor = new(36, 41, 47);
    private static readonly PdfColor InlineCodeColor = new(130, 45, 60);
    private static readonly PdfColor TableBorderColor = new(208, 215, 222);
    private static readonly PdfColor TableHeaderBgColor = new(240, 243, 246);

    private readonly MarkdownDocument _document;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly ConversionOptions _options;
    private readonly string? _imageBaseDirectory;
    private readonly string _baseFamily;
    private readonly List<PageBuffer> _pages = new();
    private readonly Dictionary<string, FontSource> _fontCache = new(StringComparer.Ordinal);
    private readonly Dictionary<string, bool> _cjkSupport = new(StringComparer.OrdinalIgnoreCase);

    private double _cursorY;
    private PdfColor _textColor = TextColor;
    private bool _overflow;

    private sealed class PageBuffer
    {
        public List<DrawCommand> Commands { get; } = new();
        public List<PdfLinkAnnotation> Annotations { get; } = new();
    }

    private sealed record Piece(
        string Text,
        IReadOnlyList<ShapedGlyph> Glyphs,
        FontSource? Font,
        double Size,
        double Width,
        PdfColor Color,
        MdRunFlags Flags,
        bool IsSpace,
        string? LinkUri,
        bool IsBreak = false);

    private sealed record ListMarker(string Text, double X, double TextIndent);

    public MarkdownLayoutEngine(MarkdownDocument document, FontResolver fonts, WarningSink warnings,
        ConversionOptions options, string? imageBaseDirectory)
    {
        _document = document;
        _fonts = fonts;
        _warnings = warnings;
        _options = options;
        _imageBaseDirectory = imageBaseDirectory;
        _baseFamily = options.DefaultFontFamily;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        _pages.Add(new PageBuffer());
        _cursorY = MarginTop;
        LayoutBlocks(_document.Blocks, MarginX, ContentWidth, 0);

        if (_overflow)
            _warnings.Add($"Markdown 超过 {MaxPages} 页上限，已截断后续内容。");

        var result = new List<PdfPage>(_pages.Count);
        foreach (PageBuffer page in _pages)
        {
            result.Add(new PdfPage(PageWidth, PageHeight, page.Commands.ToArray(),
                page.Annotations.Count > 0 ? page.Annotations.ToArray() : null));
        }
        if (result.Count == 0)
            result.Add(new PdfPage(PageWidth, PageHeight, Array.Empty<DrawCommand>()));
        return result;
    }

    private PageBuffer Current => _pages[^1];
    private static double ContentWidth => PageWidth - MarginX * 2;
    private bool PageHasContent => _cursorY > MarginTop + 0.01;

    // ---------------- 页面与光标 ----------------

    private bool CanStartNewPage()
    {
        if (_pages.Count < MaxPages) return true;
        _overflow = true;
        return false;
    }

    private void NewPage()
    {
        _pages.Add(new PageBuffer());
        _cursorY = MarginTop;
    }

    /// <summary>确保当前页剩余高度至少为 height；放不下则换页。页首的超高块不换页（允许超出页底）。</summary>
    private bool EnsureSpace(double height)
    {
        if (_cursorY + height <= PageHeight - MarginBottom + 0.01) return true;
        if (!PageHasContent) return true;
        if (!CanStartNewPage()) return false;
        NewPage();
        return true;
    }

    // ---------------- 块级排版 ----------------

    private void LayoutBlocks(IReadOnlyList<MdBlock> blocks, double indent, double width, int listLevel)
    {
        foreach (MdBlock block in blocks)
        {
            if (_overflow) return;
            LayoutBlock(block, indent, width, listLevel);
        }
    }

    private void LayoutBlock(MdBlock block, double indent, double width, int listLevel)
    {
        switch (block)
        {
            case MdHeading heading:
                LayoutHeading(heading, indent, width);
                break;
            case MdParagraph paragraph:
                LayoutTextBlock(paragraph.Runs, indent, width, BodyFontSize, BodyLineHeight,
                    0, 6, _textColor, marker: null);
                break;
            case MdThematicBreak:
                LayoutThematicBreak(indent, width);
                break;
            case MdCodeBlock code:
                LayoutCodeBlock(code, indent, width);
                break;
            case MdQuote quote:
                LayoutQuote(quote, indent, width, listLevel);
                break;
            case MdListBlock list:
                LayoutList(list, indent, width, listLevel);
                break;
            case MdTable table:
                LayoutTable(table, indent, width);
                break;
            case MdImageBlock image:
                LayoutImage(image, indent, width);
                break;
        }
    }

    private void LayoutHeading(MdHeading heading, double indent, double width)
    {
        double size = heading.Level switch
        {
            1 => 19.0,
            2 => 16.0,
            3 => 14.0,
            4 => 12.5,
            5 => 11.5,
            _ => 11.0,
        };
        double before = heading.Level switch
        {
            1 => 14.0,
            2 => 12.0,
            3 => 10.0,
            4 => 8.0,
            5 => 6.0,
            _ => 6.0,
        };
        LayoutTextBlock(heading.Runs, indent, width, size, 1.35, before, 5, HeadingColor,
            headingLevel: heading.Level, forceBold: true);
    }

    private void LayoutThematicBreak(double indent, double width)
    {
        if (_cursorY > MarginTop) _cursorY += 8;
        if (!EnsureSpace(1.5)) return;
        double y = PageHeight - (_cursorY + 0.4);
        Current.Commands.Add(new DrawLineCommand(indent, y, indent + width, y, RuleColor, 0.75));
        _cursorY += 9;
    }

    /// <summary>排版一段行内文本（标题/段落/列表项首段共用）。</summary>
    private void LayoutTextBlock(IReadOnlyList<MdRun> runs, double indent, double width, double baseSize,
        double lineHeightFactor, double before, double after, PdfColor color, int headingLevel = 0,
        ListMarker? marker = null, bool forceBold = false)
    {
        if (runs.Count == 0) return;
        double textIndent = marker?.TextIndent ?? 0;
        double contentWidth = width - textIndent;
        if (contentWidth <= 1) contentWidth = 1;

        List<Piece> pieces = BuildPieces(runs, baseSize, _baseFamily, color, forceBold);
        List<List<Piece>> lines = Wrap(pieces, contentWidth, preserveSpaces: false);
        if (lines.Count == 0) return;

        if (before > 0 && PageHasContent) _cursorY += before;
        double lineHeight = baseSize * lineHeightFactor;

        int drawn = 0;
        foreach (List<Piece> line in lines)
        {
            if (_cursorY + lineHeight > PageHeight - MarginBottom + 0.01 && PageHasContent)
            {
                if (!CanStartNewPage()) return;
                NewPage();
            }
            if (drawn == 0 && marker is not null)
                DrawMarker(marker, indent, _cursorY);
            DrawPieces(line, indent + textIndent, contentWidth, _cursorY, baseSize, color: color);
            _cursorY += lineHeight;
            drawn++;
        }

        if (headingLevel is 1 or 2)
        {
            // 一级/二级标题下方分隔线（GitHub 风格）
            double lineY = PageHeight - (_cursorY + 2.5);
            Current.Commands.Add(new DrawLineCommand(indent, lineY, indent + width, lineY, RuleColor,
                headingLevel == 1 ? 1.0 : 0.7));
            _cursorY += 4;
        }
        _cursorY += after;
    }

    private void LayoutQuote(MdQuote quote, double indent, double width, int listLevel)
    {
        if (quote.Children.Count == 0) return;
        if (_cursorY > MarginTop) _cursorY += 4;
        if (!EnsureSpace(BodyFontSize * BodyLineHeight * 2)) return;

        int firstPage = _pages.Count - 1;
        double topY = _cursorY;
        PdfColor saved = _textColor;
        _textColor = QuoteColor;
        LayoutBlocks(quote.Children, indent + QuoteIndent, width - QuoteIndent, listLevel);
        _textColor = saved;

        int lastPage = _pages.Count - 1;
        for (int p = firstPage; p <= lastPage && p < _pages.Count; p++)
        {
            double top = p == firstPage ? topY : MarginTop;
            double bottom = p == lastPage ? _cursorY : PageHeight - MarginBottom;
            if (bottom - top < 1.5) continue;
            // 竖线置于本页命令最底层
            _pages[p].Commands.Insert(0, new DrawLineCommand(indent + 1.5, PageHeight - bottom,
                indent + 1.5, PageHeight - top, RuleColor, QuoteBarWidth));
        }
        _cursorY += 6;
    }

    private void LayoutList(MdListBlock list, double indent, double width, int listLevel)
    {
        if (list.Items.Count == 0) return;
        if (_cursorY > MarginTop) _cursorY += 2;

        foreach (MdListItem item in list.Items)
        {
            if (_overflow) return;
            string markerText = list.Ordered
                ? item.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) + "."
                : listLevel switch { 0 => "•", 1 => "◦", _ => "▪" };
            if (item.CheckState is not null)
                markerText = item.CheckState == 1 ? "[x]" : "[ ]";
            var marker = new ListMarker(markerText, 1, ListIndent);

            if (item.Children.Count == 0)
            {
                if (!EnsureSpace(BodyFontSize * BodyLineHeight)) return;
                DrawMarker(marker, indent, _cursorY);
                _cursorY += BodyFontSize * BodyLineHeight;
                continue;
            }

            if (item.Children[0] is MdParagraph first && first.Runs.Count > 0)
            {
                // 首段与项目符号同行（悬挂缩进：续行对齐到文本起点）
                LayoutTextBlock(first.Runs, indent, width, BodyFontSize, BodyLineHeight, 0, 2,
                    _textColor, marker: marker);
                var rest = new List<MdBlock>(item.Children.Count - 1);
                for (int k = 1; k < item.Children.Count; k++) rest.Add(item.Children[k]);
                LayoutBlocks(rest, indent + ListIndent, width - ListIndent, listLevel + 1);
            }
            else
            {
                if (!EnsureSpace(BodyFontSize * BodyLineHeight)) return;
                DrawMarker(marker, indent, _cursorY);
                _cursorY += BodyFontSize * BodyLineHeight;
                LayoutBlocks(item.Children, indent + ListIndent, width - ListIndent, listLevel + 1);
            }
        }
        _cursorY += 4;
    }

    private void LayoutCodeBlock(MdCodeBlock code, double indent, double width)
    {
        if (_cursorY > MarginTop) _cursorY += 4;
        double innerWidth = width - 2 * CodePadding;
        if (innerWidth < 40) innerWidth = 40;

        string[] codeLines = code.Code.Split('\n');
        var wrapped = new List<List<Piece>>(codeLines.Length);
        foreach (string raw in codeLines)
        {
            if (raw.Length == 0)
            {
                wrapped.Add(new List<Piece>());
                continue;
            }
            var runs = new[] { new MdRun(raw, MdRunFlags.CodeBlock) };
            List<Piece> pieces = BuildPieces(runs, CodeFontSize, CodeFamily, CodeTextColor, false);
            List<List<Piece>> parts = Wrap(pieces, innerWidth, preserveSpaces: true);
            if (parts.Count == 0) wrapped.Add(new List<Piece>());
            else wrapped.AddRange(parts);
        }
        if (wrapped.Count == 0) wrapped.Add(new List<Piece>());

        int index = 0;
        while (index < wrapped.Count)
        {
            if (!EnsureSpace(CodeLineHeight + 2 * CodePadding)) return;
            double available = PageHeight - MarginBottom - _cursorY - 2 * CodePadding;
            int fit = Math.Max(1, (int)Math.Floor((available + 0.01) / CodeLineHeight));
            int take = Math.Min(fit, wrapped.Count - index);
            double blockHeight = take * CodeLineHeight + 2 * CodePadding;

            int rectIndex = Current.Commands.Count;
            double lineTop = _cursorY + CodePadding;
            for (int k = 0; k < take; k++)
            {
                List<Piece> line = wrapped[index + k];
                if (line.Count > 0)
                    DrawPieces(line, indent + CodePadding, innerWidth, lineTop, CodeFontSize, color: CodeTextColor);
                lineTop += CodeLineHeight;
            }
            // 背景矩形插到本页本块首条指令之前，保证文字在底色之上
            Current.Commands.Insert(rectIndex, new DrawRectangleCommand(indent,
                PageHeight - (_cursorY + blockHeight), width, blockHeight, CodeBgColor, null, 0));
            _cursorY += blockHeight;
            index += take;

            if (index < wrapped.Count)
            {
                if (!CanStartNewPage()) return;
                NewPage();
            }
        }
        _cursorY += 8;
    }

    private void LayoutTable(MdTable table, double indent, double width)
    {
        int cols = table.Header.Count;
        if (cols == 0) return;

        double lh = TableFontSize * 1.55;

        // 列宽按各列自然宽度（取表头与数据行的最大宽度）比例分配并铺满版心
        var natural = new double[cols];
        for (int c = 0; c < cols; c++)
            natural[c] = Math.Max(16.0, MeasureRuns(table.Header[c].Runs, TableFontSize));
        foreach (IReadOnlyList<MdTableCell> row in table.Rows)
        {
            for (int c = 0; c < cols && c < row.Count; c++)
                natural[c] = Math.Max(natural[c], MeasureRuns(row[c].Runs, TableFontSize));
        }
        for (int c = 0; c < cols; c++) natural[c] += 2 * TablePaddingX;
        double[] colWidths = AllocateColumns(natural, width, minWidth: 32.0);

        if (_cursorY > MarginTop) _cursorY += 4;

        (List<List<List<Piece>>> headerWrapped, double headerHeight) = PrepareRow(table.Header, cols, colWidths, true);
        if (!EnsureSpace(headerHeight + lh + 2 * TablePaddingY)) return;
        PaintRow(headerWrapped, colWidths, indent, headerHeight, table.Aligns, true, cols);

        foreach (IReadOnlyList<MdTableCell> row in table.Rows)
        {
            if (_overflow) return;
            (List<List<List<Piece>>> wrapped, double rowHeight) = PrepareRow(row, cols, colWidths, false);
            if (_cursorY + rowHeight > PageHeight - MarginBottom + 0.01 && PageHasContent)
            {
                if (!CanStartNewPage()) return;
                NewPage();
                // 跨页重复表头
                PaintRow(headerWrapped, colWidths, indent, headerHeight, table.Aligns, true, cols);
            }
            PaintRow(wrapped, colWidths, indent, rowHeight, table.Aligns, false, cols);
        }
        _cursorY += 6;
    }

    private (List<List<List<Piece>>> Wrapped, double Height) PrepareRow(IReadOnlyList<MdTableCell> cells, int cols,
        double[] colWidths, bool isHeader)
    {
        double lh = TableFontSize * 1.55;
        var wrapped = new List<List<List<Piece>>>(cols);
        double rowHeight = lh + 2 * TablePaddingY;
        for (int c = 0; c < cols; c++)
        {
            IReadOnlyList<MdRun> runs = c < cells.Count ? cells[c].Runs : Array.Empty<MdRun>();
            List<Piece> pieces = runs.Count == 0
                ? new List<Piece>()
                : BuildPieces(runs, TableFontSize, _baseFamily, _textColor, isHeader);
            List<List<Piece>> lines = Wrap(pieces, Math.Max(1, colWidths[c] - 2 * TablePaddingX), preserveSpaces: false);
            if (lines.Count == 0) lines.Add(new List<Piece>());
            wrapped.Add(lines);
            rowHeight = Math.Max(rowHeight, lines.Count * lh + 2 * TablePaddingY);
        }
        return (wrapped, rowHeight);
    }

    private void PaintRow(List<List<List<Piece>>> wrapped, double[] colWidths, double indent, double rowHeight,
        IReadOnlyList<string> aligns, bool isHeader, int cols)
    {
        double lh = TableFontSize * 1.55;
        double rowTop = _cursorY;
        double x = indent;
        var commands = Current.Commands;
        for (int c = 0; c < cols; c++)
        {
            double w = colWidths[c];
            if (isHeader)
                commands.Add(new DrawRectangleCommand(x, PageHeight - rowTop - rowHeight, w, rowHeight,
                    TableHeaderBgColor, null, 0));
            commands.Add(new DrawRectangleCommand(x, PageHeight - rowTop - rowHeight, w, rowHeight,
                null, TableBorderColor, TableBorderWidth));
            x += w;
        }

        x = indent;
        for (int c = 0; c < cols; c++)
        {
            double lineTop = rowTop + TablePaddingY;
            foreach (List<Piece> line in wrapped[c])
            {
                if (line.Count > 0)
                {
                    DrawPieces(line, x + TablePaddingX, Math.Max(1, colWidths[c] - 2 * TablePaddingX), lineTop,
                        TableFontSize, aligns[c], _textColor);
                }
                lineTop += lh;
            }
            x += colWidths[c];
        }
        _cursorY += rowHeight;
    }

    /// <summary>按自然宽度比例分配列宽并铺满可用宽度；单列不小于 minWidth。</summary>
    private static double[] AllocateColumns(double[] natural, double total, double minWidth)
    {
        int n = natural.Length;
        var widths = new double[n];
        if (n == 0) return widths;
        if (total < n * minWidth)
        {
            for (int i = 0; i < n; i++) widths[i] = total / n;
            return widths;
        }

        double sum = 0;
        foreach (double w in natural) sum += w;
        if (sum <= 0)
        {
            for (int i = 0; i < n; i++) widths[i] = total / n;
            return widths;
        }
        for (int i = 0; i < n; i++) widths[i] = total * natural[i] / sum;

        var pinned = new bool[n];
        for (int iter = 0; iter < n; iter++)
        {
            bool changed = false;
            for (int i = 0; i < n; i++)
            {
                if (!pinned[i] && widths[i] < minWidth)
                {
                    widths[i] = minWidth;
                    pinned[i] = true;
                    changed = true;
                }
            }
            if (!changed) break;

            double used = 0, freeNatural = 0;
            int freeCount = 0;
            for (int i = 0; i < n; i++)
            {
                if (pinned[i]) used += widths[i];
                else { freeNatural += natural[i]; freeCount++; }
            }
            if (freeCount == 0) break;
            double remaining = total - used;
            for (int i = 0; i < n; i++)
            {
                if (pinned[i]) continue;
                widths[i] = freeNatural > 0
                    ? remaining * natural[i] / freeNatural
                    : remaining / freeCount;
            }
        }
        return widths;
    }

    private void LayoutImage(MdImageBlock image, double indent, double width)
    {
        PdfImageSource? source = LoadImage(image.Source);
        if (source is null)
        {
            // 降级为替代文本段落，保证不丢失文档信息
            string alt = image.Alt.Length > 0 ? image.Alt : image.Source;
            LayoutTextBlock(new[] { new MdRun($"[图片] {alt}", MdRunFlags.Italic) }, indent, width,
                BodyFontSize, BodyLineHeight, 4, 6, SubtleColor);
            return;
        }

        // 以 96 DPI 换算自然尺寸（像素 × 0.75 = pt），只缩小不放大
        double naturalW = source.PixelWidth * 72.0 / 96.0;
        double naturalH = source.PixelHeight * 72.0 / 96.0;
        double maxHeight = PageHeight - MarginTop - MarginBottom - 12;
        double scale = Math.Min(1.0, Math.Min(width / naturalW, maxHeight / naturalH));
        double w = naturalW * scale;
        double h = naturalH * scale;

        if (_cursorY > MarginTop) _cursorY += 6;
        if (!EnsureSpace(h)) return;
        double x = indent + (width - w) / 2;
        Current.Commands.Add(new DrawImageCommand(x, PageHeight - (_cursorY + h), w, h, source));
        _cursorY += h + 8;
    }

    private PdfImageSource? LoadImage(string source)
    {
        if (string.IsNullOrWhiteSpace(source)) return null;
        if (source.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            source.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
            source.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ||
            source.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
        {
            _warnings.Add($"仅嵌入本地路径图片（不下载远程/内联图片），已跳过：{Truncate(source)}。");
            return null;
        }

        string path;
        try
        {
            string decoded = Uri.UnescapeDataString(source);
            if (Path.IsPathRooted(decoded))
            {
                path = decoded;
            }
            else if (!string.IsNullOrEmpty(_imageBaseDirectory))
            {
                path = Path.GetFullPath(Path.Combine(_imageBaseDirectory, decoded));
            }
            else
            {
                _warnings.Add($"未提供图片基准目录，无法解析相对路径图片，已跳过：{Truncate(source)}。");
                return null;
            }
        }
        catch (Exception ex) when (ex is ArgumentException or UriFormatException or NotSupportedException)
        {
            _warnings.Add($"图片路径无效，已跳过：{Truncate(source)}。");
            return null;
        }

        if (!File.Exists(path))
        {
            _warnings.Add($"图片文件不存在，已跳过：{Truncate(source)}。");
            return null;
        }

        byte[] bytes;
        try
        {
            var info = new FileInfo(path);
            if (info.Length > 50L * 1024 * 1024)
            {
                _warnings.Add($"图片超过 50 MB 上限，已跳过：{Truncate(source)}。");
                return null;
            }
            bytes = File.ReadAllBytes(path);
        }
        catch (IOException)
        {
            _warnings.Add($"图片读取失败，已跳过：{Truncate(source)}。");
            return null;
        }
        catch (UnauthorizedAccessException)
        {
            _warnings.Add($"图片无读取权限，已跳过：{Truncate(source)}。");
            return null;
        }

        PdfImageSource? image = PdfImageSource.TryCreate(bytes);
        if (image is null)
        {
            if (_options.ImageFallback == ImageFallbackPolicy.Throw)
                throw new ConversionException($"图片格式不受支持（仅支持 JPEG 与 PNG）：{Truncate(source)}");
            _warnings.Add($"图片格式不受支持（仅支持 JPEG 与 PNG），已跳过：{Truncate(source)}。");
            return null;
        }
        return image;
    }

    // ---------------- 行内片段构建与折行 ----------------

    /// <summary>把行内 run 列表转换为可折行的 Piece 序列（按字体/字号/颜色确定字形）。</summary>
    private List<Piece> BuildPieces(IReadOnlyList<MdRun> runs, double baseSize, string baseFamily,
        PdfColor defaultColor, bool forceBold)
    {
        var pieces = new List<Piece>();
        foreach (MdRun run in runs)
        {
            if (run.Text.Length == 0) continue;
            bool code = run.Flags.HasFlag(MdRunFlags.Code) || run.Flags.HasFlag(MdRunFlags.CodeBlock);
            bool bold = forceBold || run.Flags.HasFlag(MdRunFlags.Bold);
            bool italic = run.Flags.HasFlag(MdRunFlags.Italic);
            // 行内代码相对正文缩小 8%；代码块本身字号已固定为 CodeFontSize，不再二次缩小
            bool inlineCode = run.Flags.HasFlag(MdRunFlags.Code) && !run.Flags.HasFlag(MdRunFlags.CodeBlock);
            double size = inlineCode ? baseSize * 0.92 : baseSize;
            string family = code ? CodeFamily : baseFamily;
            PdfColor color = run.LinkUri is not null
                ? LinkColor
                : inlineCode
                    ? InlineCodeColor
                    : defaultColor;

            int start = 0;
            for (int i = 0; i <= run.Text.Length; i++)
            {
                if (i < run.Text.Length && run.Text[i] != '\n') continue;
                if (i > start)
                {
                    AppendChunkPieces(pieces, run.Text[start..i], size, family, bold, italic, color,
                        run.Flags, run.LinkUri);
                }
                if (i < run.Text.Length)
                {
                    pieces.Add(new Piece("\n", Array.Empty<ShapedGlyph>(), null, size, 0, color, run.Flags,
                        false, run.LinkUri, IsBreak: true));
                }
                start = i + 1;
            }
        }
        return pieces;
    }

    private void AppendChunkPieces(List<Piece> pieces, string text, double size, string family,
        bool bold, bool italic, PdfColor color, MdRunFlags flags, string? link)
    {
        int i = 0;
        while (i < text.Length)
        {
            bool eastAsian = MarkdownParser.IsCjk(text[i]);
            int start = i;
            while (i < text.Length && MarkdownParser.IsCjk(text[i]) == eastAsian) i++;
            string chunk = text[start..i];
            FontSource font = ResolveFont(family, bold, italic, eastAsian);

            foreach ((string token, bool isSpace) in Tokenize(chunk))
            {
                IReadOnlyList<ShapedGlyph> glyphs = _fonts.Shape(token, font);
                double w = _fonts.MeasureWidth(glyphs, font, size);
                pieces.Add(new Piece(token, glyphs, font, size, w, color, flags, isSpace, link));
            }
        }
    }

    /// <summary>按最大宽度折行；英文按词、中文按字、超长 token 按字符强拆；IsBreak 强制换行。</summary>
    private List<List<Piece>> Wrap(List<Piece> pieces, double maxWidth, bool preserveSpaces)
    {
        var lines = new List<List<Piece>>();
        var current = new List<Piece>();
        double lineWidth = 0;

        void FlushLine()
        {
            if (!preserveSpaces)
            {
                while (current.Count > 0 && current[^1].IsSpace)
                {
                    lineWidth -= current[^1].Width;
                    current.RemoveAt(current.Count - 1);
                }
            }
            lines.Add(current);
            current = new List<Piece>();
            lineWidth = 0;
        }

        foreach (Piece piece in pieces)
        {
            if (piece.IsBreak)
            {
                FlushLine();
                continue;
            }

            if (lineWidth + piece.Width <= maxWidth + 0.01)
            {
                current.Add(piece);
                lineWidth += piece.Width;
                continue;
            }

            if (piece.IsSpace && !preserveSpaces)
            {
                // 行尾放不下的空白丢弃（若本行已有内容则在此换行）
                if (current.Count > 0) FlushLine();
                continue;
            }

            if (piece.Font is null || piece.Text.Length <= 1)
            {
                if (current.Count > 0) FlushLine();
                current.Add(piece);
                lineWidth = piece.Width;
                continue;
            }

            // 非 CJK 且换行后能整词放下：英文按词折行（不拆词）
            if (!IsCjkPiece(piece) && piece.Width <= maxWidth + 0.01)
            {
                if (current.Count > 0) FlushLine();
                current.Add(piece);
                lineWidth = piece.Width;
                continue;
            }

            // CJK 片段按字填满当前行，或超宽 token（长 URL、连续字母数字）按字符强拆
            int idx = 0;
            while (idx < piece.Text.Length)
            {
                int len = char.IsHighSurrogate(piece.Text[idx]) && idx + 1 < piece.Text.Length &&
                          char.IsLowSurrogate(piece.Text[idx + 1]) ? 2 : 1;
                string ch = piece.Text.Substring(idx, len);
                idx += len;
                IReadOnlyList<ShapedGlyph> glyphs = _fonts.Shape(ch, piece.Font);
                double chWidth = _fonts.MeasureWidth(glyphs, piece.Font, piece.Size);
                if (current.Count > 0 && lineWidth + chWidth > maxWidth + 0.01) FlushLine();
                current.Add(new Piece(ch, glyphs, piece.Font, piece.Size, chWidth, piece.Color,
                    piece.Flags, false, piece.LinkUri));
                lineWidth += chWidth;
            }
        }

        if (current.Count > 0) FlushLine();
        return lines;
    }

    // ---------------- 绘制 ----------------

    /// <summary>绘制一整行 Piece：输出文本、行内代码底色、删除线、链接下划线与链接注释。</summary>
    private void DrawPieces(List<Piece> line, double x, double width, double lineTop, double baseSize,
        string? align = null, PdfColor? color = null)
    {
        double lineWidth = 0;
        foreach (Piece p in line) lineWidth += p.Width;
        double offset = 0;
        if (align == "center") offset = Math.Max(0, (width - lineWidth) / 2);
        else if (align == "right") offset = Math.Max(0, width - lineWidth);

        double cursorX = x + offset;
        double baselineY = PageHeight - (lineTop + baseSize * BaselineFactor);
        List<DrawCommand> commands = Current.Commands;
        List<PdfLinkAnnotation> annotations = Current.Annotations;

        string? linkUri = null;
        double linkStartX = 0, linkEndX = 0;

        // 相邻同字体/字号/颜色的 Piece 合并为一条 DrawTextCommand（CJK 按字折行时不至于每字一条指令）
        var groupText = new StringBuilder();
        var groupGlyphs = new List<ShapedGlyph>();
        FontSource? groupFont = null;
        double groupSize = 0;
        PdfColor groupColor = default(PdfColor);
        double groupX = 0;

        void FlushGroup()
        {
            if (groupFont is not null && groupGlyphs.Count > 0)
            {
                commands.Add(new DrawTextCommand(groupX, baselineY, groupText.ToString(),
                    groupGlyphs.ToArray(), groupFont, groupSize, groupColor));
            }
            groupText.Clear();
            groupGlyphs.Clear();
            groupFont = null;
            groupSize = 0;
        }

        void FlushLink()
        {
            if (linkUri is null) return;
            if (linkEndX > linkStartX + 0.5)
            {
                annotations.Add(new PdfLinkAnnotation(linkStartX, baselineY - baseSize * 0.24,
                    linkEndX, baselineY + baseSize * 0.94, linkUri, null));
            }
            linkUri = null;
            linkStartX = linkEndX = 0;
        }

        foreach (Piece piece in line)
        {
            if (piece.IsBreak || piece.Font is null) continue;
            double px = cursorX;

            if (piece.Flags.HasFlag(MdRunFlags.Code) && !piece.IsSpace)
            {
                // 底色矩形必须先于文字绘制
                FlushGroup();
                commands.Add(new DrawRectangleCommand(px - 1.2, baselineY - piece.Size * 0.28,
                    piece.Width + 2.4, piece.Size * 1.16, CodeBgColor, null, 0));
            }

            if (groupFont is not null &&
                (groupFont.Key != piece.Font.Key || groupSize != piece.Size || groupColor != piece.Color))
            {
                FlushGroup();
            }
            if (groupFont is null)
            {
                groupFont = piece.Font;
                groupSize = piece.Size;
                groupColor = piece.Color;
                groupX = px;
            }
            groupText.Append(piece.Text);
            groupGlyphs.AddRange(piece.Glyphs);

            if (piece.Flags.HasFlag(MdRunFlags.Strike) && piece.Text.Trim().Length > 0)
            {
                double y = baselineY + piece.Size * 0.32;
                commands.Add(new DrawLineCommand(px, y, px + piece.Width, y, piece.Color, 0.55));
            }
            if (piece.LinkUri is not null && piece.Text.Trim().Length > 0)
            {
                commands.Add(new DrawLineCommand(px, baselineY - 1.4, px + piece.Width, baselineY - 1.4,
                    piece.Color, 0.55));
            }

            if (piece.LinkUri is not null)
            {
                if (linkUri != piece.LinkUri)
                {
                    FlushLink();
                    linkUri = piece.LinkUri;
                    linkStartX = px;
                }
                linkEndX = px + piece.Width;
            }
            else
            {
                FlushLink();
            }

            cursorX += piece.Width;
        }
        FlushGroup();
        FlushLink();
    }

    private void DrawMarker(ListMarker marker, double indent, double lineTop)
    {
        FontSource font = ResolveFont(_baseFamily, bold: false, italic: false, eastAsian: false);
        IReadOnlyList<ShapedGlyph> glyphs = _fonts.Shape(marker.Text, font);
        double baselineY = PageHeight - (lineTop + BodyFontSize * BaselineFactor);
        Current.Commands.Add(new DrawTextCommand(indent + marker.X, baselineY, marker.Text, glyphs, font,
            BodyFontSize, _textColor));
    }

    // ---------------- 字体与测量 ----------------

    private double MeasureRuns(IReadOnlyList<MdRun> runs, double baseSize)
    {
        if (runs.Count == 0) return 0;
        double max = 0, cur = 0;
        foreach (Piece p in BuildPieces(runs, baseSize, _baseFamily, _textColor, false))
        {
            if (p.IsBreak)
            {
                max = Math.Max(max, cur);
                cur = 0;
                continue;
            }
            cur += p.Width;
        }
        return Math.Max(max, cur);
    }

    private FontSource ResolveFont(string family, bool bold, bool italic, bool eastAsian)
    {
        string key = family + "|" + (bold ? "B" : string.Empty) + (italic ? "I" : string.Empty) +
                     (eastAsian ? "C" : string.Empty);
        if (_fontCache.TryGetValue(key, out FontSource? cached)) return cached;

        FontSource font;
        if (eastAsian && !SupportsCjk(family, bold, italic))
            font = _fonts.Resolve("SimHei", bold, italic);
        else
            font = _fonts.Resolve(family, bold, italic);
        _fontCache[key] = font;
        return font;
    }

    private bool SupportsCjk(string family, bool bold, bool italic)
    {
        FontSource font = _fonts.Resolve(family, bold, italic);
        if (_cjkSupport.TryGetValue(font.Key, out bool ok)) return ok;
        IReadOnlyList<ShapedGlyph> glyphs = _fonts.Shape("中", font);
        ok = glyphs.Count > 0 && glyphs[0].GlyphId != 0;
        _cjkSupport[font.Key] = ok;
        return ok;
    }

    private static bool IsCjkPiece(Piece piece)
        => piece.Text.Length > 0 && MarkdownParser.IsCjk(piece.Text[0]);

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

    private static IEnumerable<(string Text, bool IsSpace)> Tokenize(string text)
    {
        int i = 0;
        while (i < text.Length)
        {
            char c = text[i];
            if (char.IsWhiteSpace(c))
            {
                int start = i;
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                yield return (text[start..i], true);
            }
            else if (IsWordChar(c))
            {
                int start = i;
                while (i < text.Length && IsWordChar(text[i])) i++;
                yield return (text[start..i], false);
            }
            else if (MarkdownParser.IsCjk(c))
            {
                // 连续 CJK 字符合为一个片段（折行时再按字切开），减少绘制指令数量
                int start = i;
                while (i < text.Length && MarkdownParser.IsCjk(text[i])) i++;
                yield return (text[start..i], false);
            }
            else
            {
                yield return (text[i..(i + 1)], false);
                i++;
            }
        }
    }

    private static string Truncate(string s) => s.Length <= 60 ? s : s[..60] + "…";
}

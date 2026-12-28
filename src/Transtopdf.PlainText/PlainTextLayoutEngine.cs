using System.Text;
using Transtopdf.Core;

namespace Transtopdf.PlainText;

/// <summary>
/// 纯文本布局引擎：唯一几何来源。A4 纵向（595.28 × 841.89 pt）、四边 1 英寸页边距、
/// 默认 10.5pt（五号）字号、1.5 倍行距。逻辑行按可用宽度折行（英文按词、空白处优先断行，
/// 单个超宽 token 按字符强拆），自顶向下排满可用高度即换页；换页符（\f）强制另起一页。
/// 坐标系：内部行顶 y 从页面顶部向下累计，输出 DrawCommand 时转 PDF 左下原点、Y 轴向上。
/// </summary>
internal sealed class PlainTextLayoutEngine
{
    /// <summary>A4 宽度（pt）。</summary>
    public const double PageWidth = 595.28;
    /// <summary>A4 高度（pt）。</summary>
    public const double PageHeight = 841.89;
    /// <summary>四边页边距（pt，1 英寸）。</summary>
    public const double Margin = 72.0;
    /// <summary>默认字号（pt，五号）。</summary>
    public const double DefaultFontSize = 10.5;
    /// <summary>行距倍数（行高 = 字号 × 1.5）。</summary>
    public const double LineSpacing = 1.5;
    /// <summary>制表位宽度：每 4 个空格宽度一档。</summary>
    public const int TabSize = 4;
    /// <summary>最大页数；超出截断并告警。</summary>
    public const int MaxPages = 500;
    /// <summary>基线距行顶的比例（行盒 1.5em 时字形略偏下，留出底部 descend 空间）。</summary>
    private const double BaselineFactor = 1.1;

    private readonly PlainTextModel _model;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly string _fontFamily;
    private readonly double _fontSize;
    private readonly Dictionary<bool, FontSource> _fontByScript = new();
    private readonly Dictionary<string, bool> _cjkSupport = new(StringComparer.OrdinalIgnoreCase);

    public PlainTextLayoutEngine(PlainTextModel model, FontResolver fonts, WarningSink warnings,
        ConversionOptions options)
    {
        _model = model;
        _fonts = fonts;
        _warnings = warnings;
        _fontFamily = options.DefaultFontFamily;
        _fontSize = DefaultFontSize;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        double usableW = PageWidth - Margin * 2;
        double lineHeight = _fontSize * LineSpacing;
        double top = PageHeight - Margin;   // 首行行顶的 PDF y（Y 向上）
        double bottom = Margin;             // 正文允许的最低 y
        double spaceWidth = MeasureSpace();
        double tabStop = spaceWidth * TabSize;

        var pages = new List<PdfPage>();
        var commands = new List<DrawCommand>();
        double yTop = top;
        bool pageHasContent = false;
        bool overflow = false;

        void FlushPage()
        {
            pages.Add(new PdfPage(PageWidth, PageHeight, commands.ToArray()));
            commands.Clear();
            yTop = top;
            pageHasContent = false;
        }

        foreach (var logical in _model.Lines)
        {
            if (logical.StartsNewPage && pageHasContent) FlushPage();

            var wrapped = Wrap(logical.Text, usableW, tabStop, spaceWidth);
            foreach (var line in wrapped)
            {
                if (yTop - lineHeight < bottom - 0.01)
                {
                    // 已完成的页数达到上限时不再开新页（最多输出 MaxPages 页）
                    if (pages.Count >= MaxPages)
                    {
                        overflow = true;
                        break;
                    }
                    FlushPage();
                }
                // 在 PDF 坐标下绘制：基线从行顶向下偏移 BaselineFactor × 字号
                DrawLine(commands, line, Margin, yTop - _fontSize * BaselineFactor);
                yTop -= lineHeight;
                pageHasContent = true;
            }
            if (overflow) break;
        }

        if (overflow)
            _warnings.Add($"纯文本超过 {MaxPages} 页上限，已截断后续内容。");

        // 空文档或恰好一页装满时，确保至少输出一页
        if (commands.Count > 0 || pages.Count == 0)
            pages.Add(new PdfPage(PageWidth, PageHeight, commands.ToArray()));
        return pages;
    }

    // ---------------- 折行 ----------------

    private List<List<Piece>> Wrap(string text, double maxWidth, double tabStop, double spaceWidth)
    {
        var result = new List<List<Piece>>();
        if (text.Length == 0)
        {
            result.Add(new List<Piece>()); // 空行照常占一行高度
            return result;
        }

        var pieces = ShapePieces(text, tabStop, spaceWidth);
        var current = new List<Piece>();
        double width = 0;

        void FlushLine()
        {
            // 纯文本行尾空白无排版意义，换行时裁掉
            while (current.Count > 0 && current[^1].IsSpace)
            {
                width -= current[^1].Width;
                current.RemoveAt(current.Count - 1);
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
                // 放不下的空白直接丢弃（行尾空白），若本行已有内容则在此换行
                if (current.Count > 0) FlushLine();
                continue;
            }

            if (current.Count > 0) FlushLine();
            if (piece.Width <= maxWidth + 1e-6)
            {
                current.Add(piece);
                width = piece.Width;
                continue;
            }

            // 单个 token 超宽（长 URL、连续字母数字、无空格的长串）：按字符（保留代理对）强拆
            int i = 0;
            while (i < piece.Text.Length)
            {
                int len = char.IsHighSurrogate(piece.Text[i]) && i + 1 < piece.Text.Length &&
                          char.IsLowSurrogate(piece.Text[i + 1])
                    ? 2 : 1;
                string ch = piece.Text.Substring(i, len);
                i += len;
                var glyphs = _fonts.Shape(ch, piece.Font);
                double chWidth = _fonts.MeasureWidth(glyphs, piece.Font, _fontSize);
                if (current.Count > 0 && width + chWidth > maxWidth + 1e-6) FlushLine();
                current.Add(new Piece(ch, glyphs, piece.Font, chWidth, IsSpace: false));
                width += chWidth;
            }
        }

        if (current.Count > 0 || result.Count == 0) result.Add(current);
        return result;
    }

    // ---------------- 整形与绘制 ----------------

    private List<Piece> ShapePieces(string text, double tabStop, double spaceWidth)
    {
        var result = new List<Piece>();
        double totalWidth = 0;
        int i = 0;
        while (i < text.Length)
        {
            char c = text[i];
            if (c == '\t')
            {
                // 制表位按折行前的逻辑行内宽度对齐到 4 空格宽度的整数倍（简化：折行后不重算）
                double next = (Math.Floor(totalWidth / tabStop + 1e-6) + 1) * tabStop;
                int count = Math.Max(1, (int)Math.Round((next - totalWidth) / spaceWidth));
                string spaces = new string(' ', count);
                FontSource font = ResolveFont(eastAsian: false);
                var spaceGlyphs = _fonts.Shape(spaces, font);
                double spaceRunWidth = _fonts.MeasureWidth(spaceGlyphs, font, _fontSize);
                result.Add(new Piece(spaces, spaceGlyphs, font, spaceRunWidth, IsSpace: true));
                totalWidth += spaceRunWidth;
                i++;
                continue;
            }

            bool eastAsian = IsEastAsian(c);
            int start = i;
            while (i < text.Length && text[i] != '\t' && IsEastAsian(text[i]) == eastAsian) i++;
            string chunk = text[start..i];
            FontSource chunkFont = ResolveFont(eastAsian);
            foreach (var token in Tokenize(chunk))
            {
                var glyphs = _fonts.Shape(token.Text, chunkFont);
                double w = _fonts.MeasureWidth(glyphs, chunkFont, _fontSize);
                result.Add(new Piece(token.Text, glyphs, chunkFont, w, token.IsSpace));
                totalWidth += w;
            }
        }
        return result;
    }

    private void DrawLine(List<DrawCommand> commands, List<Piece> line, double x, double baselineY)
    {
        if (line.Count == 0) return;
        var runText = new StringBuilder();
        var runGlyphs = new List<ShapedGlyph>();
        FontSource? runFont = null;
        double cursorX = x;
        double runWidth = 0;

        void Flush()
        {
            if (runFont is not null && runGlyphs.Count > 0)
                commands.Add(new DrawTextCommand(cursorX, baselineY, runText.ToString(),
                    runGlyphs.ToArray(), runFont, _fontSize, PdfColor.Black));
            // 先累加宽度再清空：写入器按此坐标定位下一字体分段，否则中英混排会叠印
            cursorX += runWidth;
            runText.Clear();
            runGlyphs.Clear();
            runFont = null;
            runWidth = 0;
        }

        foreach (var piece in line)
        {
            if (runFont is not null && runFont.Key != piece.Font.Key) Flush();
            runFont = piece.Font;
            runText.Append(piece.Text);
            runGlyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
        }
        Flush();
    }

    private double MeasureSpace()
    {
        FontSource font = ResolveFont(eastAsian: false);
        var glyphs = _fonts.Shape(" ", font);
        double w = _fonts.MeasureWidth(glyphs, font, _fontSize);
        return w > 0.01 ? w : _fontSize * 0.25; // 极端字体无空格字形时的兜底宽度
    }

    private FontSource ResolveFont(bool eastAsian)
    {
        if (_fontByScript.TryGetValue(eastAsian, out FontSource? cached)) return cached;
        FontSource font;
        if (eastAsian && !string.IsNullOrWhiteSpace(_fontFamily) && !SupportsCjk(_fontFamily))
            font = _fonts.Resolve("SimHei");
        else
            font = _fonts.Resolve(_fontFamily);
        _fontByScript[eastAsian] = font;
        return font;
    }

    private bool SupportsCjk(string family)
    {
        FontSource font = _fonts.Resolve(family);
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

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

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

    private sealed record Piece(string Text, IReadOnlyList<ShapedGlyph> Glyphs, FontSource Font,
        double Width, bool IsSpace);
}

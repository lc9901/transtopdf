using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Odf;

/// <summary>ODF 文本整形片段：带字体、颜色、链接与宽度，供 ODT/ODS/ODP 共用。</summary>
internal sealed record OdfPiece(string Text, IReadOnlyList<ShapedGlyph> Glyphs, FontSource Font,
    double Width, double FontSize, PdfColor Color, string? LinkUri, bool IsSpace);

internal sealed record OdfTextLine(List<OdfPiece> Pieces, double Width);

/// <summary>
/// ODF 共享文本排版辅助：按脚本分段选字体、RFC 折行、合并同样式片段为 DrawTextCommand。
/// 所有几何（字宽、行高、基线、链接矩形）由布局引擎经此类统一计算，单位为 PDF point。
/// </summary>
internal sealed class OdfTextLayout
{
    private readonly FontResolver _fonts;
    private readonly string _defaultFamily;
    private readonly double _defaultFontSize;

    public OdfTextLayout(FontResolver fonts, string defaultFamily, double defaultFontSize = 10.5)
    {
        _fonts = fonts;
        _defaultFamily = defaultFamily;
        _defaultFontSize = defaultFontSize;
    }

    public double FontSize(OdfStyle style) => style.FontSize is > 0 ? style.FontSize.Value : _defaultFontSize;

    public double LineHeight(OdfStyle style)
    {
        double fs = FontSize(style);
        if (!style.LineHeight.HasValue) return fs * 1.45;
        return style.LineHeightIsMultiple
            ? Math.Max(fs * 1.05, style.LineHeight.Value * fs)
            : Math.Max(fs * 1.05, style.LineHeight.Value);
    }

    public FontSource ResolveFont(OdfStyle style, bool eastAsian)
        => _fonts.ResolveForScript(style.FontFamily ?? _defaultFamily, style.Bold, style.Italic, eastAsian);

    /// <summary>把段落整形并按 maxWidth 折行；返回至少一行（空段落保留一个空行）。</summary>
    public List<OdfTextLine> Wrap(OdfParagraph paragraph, double maxWidth)
    {
        var allPieces = new List<OdfPiece>();
        if (!string.IsNullOrEmpty(paragraph.ListMarker))
        {
            OdfStyle markerStyle = paragraph.Style;
            FontSource font = ResolveFont(markerStyle, TextScript.IsEastAsian(paragraph.ListMarker[0]));
            var glyphs = _fonts.Shape(paragraph.ListMarker, font);
            double w = _fonts.MeasureWidth(glyphs, font, FontSize(markerStyle));
            allPieces.Add(new OdfPiece(paragraph.ListMarker, glyphs, font, w, FontSize(markerStyle),
                markerStyle.Color ?? PdfColor.Black, null, false));
        }

        foreach (var run in paragraph.Runs)
        {
            if (run.Text.Length == 0) continue;
            foreach (string line in SplitExplicitLines(run.Text))
                allPieces.AddRange(ShapeLine(line, run.Style, run.LinkUri));
        }
        return WrapPieces(allPieces, maxWidth);
    }

    private List<OdfPiece> ShapeLine(string text, OdfStyle style, string? linkUri)
    {
        var result = new List<OdfPiece>();
        double fontSize = FontSize(style);
        PdfColor color = style.Color ?? PdfColor.Black;
        string? uri = linkUri is not null && LinkUriPolicy.TryNormalize(linkUri, out string normalized)
            ? normalized : null;
        int i = 0;
        while (i < text.Length)
        {
            if (char.IsWhiteSpace(text[i]))
            {
                int start = i;
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                string t = text[start..i];
                FontSource f = ResolveFont(style, false);
                var g = _fonts.Shape(t, f);
                result.Add(new OdfPiece(t, g, f, _fonts.MeasureWidth(g, f, fontSize), fontSize, color, uri, true));
                continue;
            }
            bool eastAsian = TextScript.IsEastAsian(text[i]);
            int begin = i;
            if (eastAsian)
            {
                i++;
            }
            else
            {
                while (i < text.Length && !char.IsWhiteSpace(text[i]) && !TextScript.IsEastAsian(text[i])) i++;
            }
            string token = text[begin..i];
            FontSource font = ResolveFont(style, eastAsian);
            var glyphs = _fonts.Shape(token, font);
            result.Add(new OdfPiece(token, glyphs, font, _fonts.MeasureWidth(glyphs, font, fontSize),
                fontSize, color, uri, false));
        }
        return result;
    }

    private List<OdfTextLine> WrapPieces(List<OdfPiece> pieces, double maxWidth)
    {
        var result = new List<OdfTextLine>();
        var current = new List<OdfPiece>();
        double width = 0;

        void FlushLine()
        {
            while (current.Count > 0 && current[^1].IsSpace)
            {
                width -= current[^1].Width;
                current.RemoveAt(current.Count - 1);
            }
            result.Add(new OdfTextLine(current, width));
            current = new List<OdfPiece>();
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
            // 超宽 token 按字符（保留代理对）强拆
            int i = 0;
            while (i < piece.Text.Length)
            {
                int len = char.IsHighSurrogate(piece.Text[i]) && i + 1 < piece.Text.Length &&
                          char.IsLowSurrogate(piece.Text[i + 1]) ? 2 : 1;
                string ch = piece.Text.Substring(i, len);
                i += len;
                var glyphs = _fonts.Shape(ch, piece.Font);
                double chWidth = _fonts.MeasureWidth(glyphs, piece.Font, piece.FontSize);
                if (current.Count > 0 && width + chWidth > maxWidth + 1e-6) FlushLine();
                current.Add(new OdfPiece(ch, glyphs, piece.Font, chWidth, piece.FontSize,
                    piece.Color, piece.LinkUri, false));
                width += chWidth;
            }
        }
        if (current.Count > 0 || result.Count == 0) FlushLine();
        return result;
    }

    /// <summary>把一行片段绘制为 PDF 文本指令与可选链接注释；光标 X 在每次 Flush 后按宽度推进。</summary>
    public void Draw(List<DrawCommand> commands, List<PdfLinkAnnotation>? annotations,
        OdfTextLine line, double x, double baselineY, double fontSize, double lineHeight)
    {
        if (line.Pieces.Count == 0) return;
        var text = new StringBuilder();
        var glyphs = new List<ShapedGlyph>();
        FontSource? runFont = null;
        PdfColor runColor = PdfColor.Black;
        string? runUri = null;
        double runFontSize = fontSize;
        double cursorX = x;
        double runWidth = 0;

        void Flush()
        {
            if (runFont is not null && glyphs.Count > 0)
            {
                commands.Add(new DrawTextCommand(cursorX, baselineY, text.ToString(),
                    glyphs.ToArray(), runFont, runFontSize, runColor));
                if (annotations is not null && runUri is not null)
                {
                    annotations.Add(new PdfLinkAnnotation(cursorX, baselineY - runFontSize * 0.2,
                        cursorX + runWidth, baselineY + Math.Max(runFontSize * 0.85, lineHeight * 0.7),
                        runUri, null));
                }
            }
            // 先累加宽度再清空，切字体/字号/颜色/链接时避免中英混排叠印
            cursorX += runWidth;
            text.Clear();
            glyphs.Clear();
            runFont = null;
            runWidth = 0;
            runUri = null;
        }

        foreach (var piece in line.Pieces)
        {
            if (runFont is not null &&
                (runFont.Key != piece.Font.Key || runColor != piece.Color || runUri != piece.LinkUri ||
                 Math.Abs(runFontSize - piece.FontSize) > 1e-6))
                Flush();
            runFont = piece.Font;
            runColor = piece.Color;
            runUri = piece.LinkUri;
            runFontSize = piece.FontSize;
            text.Append(piece.Text);
            glyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
        }
        Flush();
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
            else sb.Append(c);
        }
        lines.Add(sb.ToString());
        return lines;
    }
}

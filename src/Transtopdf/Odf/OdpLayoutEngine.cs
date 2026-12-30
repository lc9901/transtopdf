using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Odf;

/// <summary>ODP 幻灯片布局引擎：唯一几何来源。一张 draw:page 一页，按 z-index/文档顺序绘制背景、
/// 形状、文本框与图片；ODF svg:y（页顶向下）统一换算为 PDF point（原点左下、Y 轴向上）。</summary>
internal sealed class OdpLayoutEngine
{
    private const double BaselineFactor = 1.12;
    private static readonly PdfColor BorderColor = new(120, 130, 150);

    private readonly OdfDocument _doc;
    private readonly OdfTextLayout _text;
    private readonly WarningSink _warnings;

    public OdpLayoutEngine(OdfDocument doc, OdfTextLayout text, WarningSink warnings)
    {
        _doc = doc;
        _text = text;
        _warnings = warnings;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        double pageW = _doc.PageLayout.Width;
        double pageH = _doc.PageLayout.Height;
        var pages = new List<PdfPage>();
        foreach (var slide in _doc.Slides)
        {
            if (slide.Hidden)
            {
                _warnings.Add("已跳过隐藏幻灯片：" + slide.Name);
                continue;
            }
            var commands = new List<DrawCommand>();
            var annotations = new List<PdfLinkAnnotation>();
            if (slide.Background is not null)
                commands.Add(new DrawRectangleCommand(0, 0, pageW, pageH, slide.Background, null, 0));
            foreach (var frame in slide.Frames)
                DrawFrame(commands, annotations, frame, pageW, pageH);
            pages.Add(new PdfPage(pageW, pageH, commands.ToArray(),
                annotations.Count > 0 ? annotations.ToArray() : null));
        }
        return pages;
    }

    private void DrawFrame(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        OdfFrame frame, double pageW, double pageH)
    {
        double y1 = pageH - frame.Y;
        if (frame.ShapeKind is "line" or "connector")
        {
            double x2 = frame.EndX ?? frame.X + frame.Width;
            double y2 = pageH - (frame.EndY ?? frame.Y + frame.Height);
            commands.Add(new DrawLineCommand(frame.X, y1, x2, y2,
                frame.Style.BorderColor ?? frame.Style.Color ?? PdfColor.Black,
                frame.Style.BorderWidth ?? 1.0));
            return;
        }

        if (frame.Image is not null)
        {
            double w = frame.Width > 0 ? frame.Width : frame.Image.PixelWidth * 0.75;
            double h = frame.Height > 0 ? frame.Height : frame.Image.PixelHeight * 0.75;
            double scale = Math.Min(w / frame.Image.PixelWidth, h / frame.Image.PixelHeight);
            double drawW = frame.Image.PixelWidth * scale;
            double drawH = frame.Image.PixelHeight * scale;
            double x = frame.X + (w - drawW) / 2;
            double py = y1 - h + (h - drawH) / 2;
            commands.Add(new DrawImageCommand(x, py, drawW, drawH, frame.Image));
            return;
        }

        double boxW = Math.Min(frame.Width > 0 ? frame.Width : pageW - frame.X, pageW - frame.X);
        double boxH = Math.Min(frame.Height > 0 ? frame.Height : y1, y1);
        if (boxW <= 0 || boxH <= 0) return;
        double bottom = y1 - boxH;
        if (frame.Style.Background is not null || frame.Style.BorderColor is not null)
            commands.Add(new DrawRectangleCommand(frame.X, bottom, boxW, boxH,
                frame.Style.Background, frame.Style.BorderColor,
                frame.Style.BorderWidth ?? (frame.Style.BorderColor is not null ? 0.75 : 0)));

        double cy = y1 - 6;
        double textW = Math.Max(8, boxW - 12);
        foreach (var para in frame.Paragraphs)
        {
            double fs = _text.FontSize(para.Style);
            double lh = _text.LineHeight(para.Style);
            foreach (var line in _text.Wrap(para, textW))
            {
                double lx = frame.X + 6;
                string align = para.Style.TextAlign ?? frame.Style.TextAlign ?? "start";
                if (align is "center" or "middle") lx = frame.X + (boxW - line.Width) / 2;
                else if (align is "end" or "right") lx = frame.X + boxW - 6 - line.Width;
                _text.Draw(commands, annotations, line, lx, cy - fs * BaselineFactor, fs, lh);
                cy -= lh;
            }
        }
    }
}

using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Pptx;

/// <summary>
/// PPTX 布局引擎：唯一几何来源。每张幻灯片输出一页 PdfPage。
/// 内部使用「距幻灯片顶部的 y」计算（与 IR 一致），输出 DrawCommand 时转换为 PDF 左下角原点坐标。
/// </summary>
internal sealed class PptxLayoutEngine
{
    private const double DefaultLineHeightFactor = 1.2;
    private const double BaselineFactor = 0.82;
    private const double DefaultLineWidthPt = 0.75;

    private readonly PresentationModel _model;
    private readonly FontResolver _fonts;
    private readonly WarningSink _warnings;
    private readonly Dictionary<(string Family, bool Bold, bool Italic, bool EastAsian), FontSource> _fontCache = new();

    public PptxLayoutEngine(PresentationModel model, FontResolver fonts, WarningSink warnings)
    {
        _model = model;
        _fonts = fonts;
        _warnings = warnings;
    }

    public IReadOnlyList<PdfPage> Layout()
    {
        var pages = new List<PdfPage>(_model.Slides.Count);
        foreach (var slide in _model.Slides)
        {
            double pageHeight = _model.Height;
            var commands = new List<DrawCommand>();
            var annotations = new List<PdfLinkAnnotation>();
            DrawBackground(commands, slide.Background, _model.Width, pageHeight);
            foreach (var shape in slide.Shapes)
                DrawShape(commands, annotations, shape, pageHeight);
            pages.Add(new PdfPage(_model.Width, _model.Height, commands, annotations));
        }
        return pages;
    }

    // ---------------- 背景与形状 ----------------

    private static void DrawBackground(List<DrawCommand> commands, BackgroundModel? background, double pageWidth, double pageHeight)
    {
        if (background is null) return;
        if (background.SolidColor is { } color)
            commands.Add(new DrawRectangleCommand(0, 0, pageWidth, pageHeight, color, null, 0));
        if (background.Image is { } image)
            commands.Add(new DrawImageCommand(0, 0, pageWidth, pageHeight, image));
    }

    private void DrawShape(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations, ShapeNode shape, double pageHeight)
    {
        if (shape is not PlaceholderNode && !string.IsNullOrWhiteSpace(shape.Hyperlink))
            AddLink(annotations, shape.X, pageHeight - (shape.Y + shape.Height),
                shape.X + shape.Width, pageHeight - shape.Y, shape.Hyperlink);

        switch (shape)
        {
            case PlaceholderNode placeholder:
                DrawPlaceholder(commands, placeholder, pageHeight);
                break;
            case AutoShapeNode auto:
                DrawAutoShape(commands, annotations, auto, pageHeight);
                break;
            case ConnectorNode connector:
                WarnRotation(connector.RotationDegrees);
                DrawLineShape(commands, connector.X, connector.Y, connector.Width, connector.Height,
                    connector.FlipH, connector.FlipV, connector.Line, pageHeight);
                break;
            case PictureNode picture:
                DrawPicture(commands, picture, pageHeight);
                break;
            case GroupNode group:
                DrawGroup(commands, annotations, group, pageHeight);
                break;
            case TableNode table:
                DrawTable(commands, annotations, table, pageHeight);
                break;
        }
    }

    private void AddLink(List<PdfLinkAnnotation> annotations, double left, double bottom, double right, double top, string? uri)
    {
        if (string.IsNullOrWhiteSpace(uri)) return;
        if (!LinkUriPolicy.TryNormalize(uri, out string normalized)) return;
        annotations.Add(new PdfLinkAnnotation(left, bottom, right, top, normalized, null));
    }

    private void WarnRotation(double rotationDegrees)
    {
        if (Math.Abs(rotationDegrees) > 1e-6)
            _warnings.Add("形状旋转（a:xfrm@rot）暂不支持，按未旋转绘制。");
    }

    private static void DrawPlaceholder(List<DrawCommand> commands, PlaceholderNode placeholder, double pageHeight)
    {
        if (placeholder.Width <= 0 || placeholder.Height <= 0) return;
        commands.Add(new DrawRectangleCommand(
            placeholder.X, pageHeight - (placeholder.Y + placeholder.Height),
            placeholder.Width, placeholder.Height,
            null, new PdfColor(160, 160, 160), 0.5));
    }

    private void DrawAutoShape(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        AutoShapeNode shape, double pageHeight)
    {
        WarnRotation(shape.RotationDegrees);

        if (shape.Geometry == PresetGeometryKind.Line)
        {
            DrawLineShape(commands, shape.X, shape.Y, shape.Width, shape.Height, shape.FlipH, shape.FlipV,
                shape.Line ?? new LineModel(PdfColor.Black, DefaultLineWidthPt), pageHeight);
            return;
        }

        if (shape.Geometry != PresetGeometryKind.Rectangle)
        {
            string geometryName = string.IsNullOrWhiteSpace(shape.PresetName) ? shape.Geometry.ToString() : shape.PresetName!;
            _warnings.Add($"预设几何 {geometryName} 按外框矩形绘制（精确轮廓列为未来扩展）。");
        }

        double bottom = pageHeight - (shape.Y + shape.Height);
        if (shape.Fill is FillModel.SolidFill solid)
            commands.Add(new DrawRectangleCommand(shape.X, bottom, shape.Width, shape.Height, solid.Color, null, 0));
        if (shape.Line is { } line)
            commands.Add(new DrawRectangleCommand(shape.X, bottom, shape.Width, shape.Height, null, line.Color, line.Width));
        if (shape.Text is { } text)
            DrawTextBody(commands, annotations, text, shape.X, shape.Y, shape.Width, shape.Height, pageHeight);
    }

    private void DrawPicture(List<DrawCommand> commands, PictureNode picture, double pageHeight)
    {
        WarnRotation(picture.RotationDegrees);
        if (picture.Width <= 0 || picture.Height <= 0) return;
        commands.Add(new DrawImageCommand(
            picture.X, pageHeight - (picture.Y + picture.Height),
            picture.Width, picture.Height, picture.Image, picture.Crop));
    }

    private static void DrawLineShape(List<DrawCommand> commands, double x, double y, double width, double height,
        bool flipH, bool flipV, LineModel line, double pageHeight)
    {
        double x1 = flipH ? x + width : x;
        double x2 = flipH ? x : x + width;
        double y1 = flipV ? y + height : y;
        double y2 = flipV ? y : y + height;
        commands.Add(new DrawLineCommand(x1, pageHeight - y1, x2, pageHeight - y2, line.Color, line.Width));
    }

    // ---------------- 组合与表格 ----------------

    private void DrawGroup(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        GroupNode group, double pageHeight)
    {
        WarnRotation(group.RotationDegrees);
        double sx = group.ChildExtentWidth > 0.01 ? group.Width / group.ChildExtentWidth : 1;
        double sy = group.ChildExtentHeight > 0.01 ? group.Height / group.ChildExtentHeight : 1;
        double ox = group.X - group.ChildOffsetX * sx;
        double oy = group.Y - group.ChildOffsetY * sy;
        foreach (var child in group.Children)
            DrawShape(commands, annotations, MapShape(child, sx, sy, ox, oy), pageHeight);
    }

    private static LineModel? ScaleLine(LineModel? line, double scale)
        => line is null ? null : line with { Width = Math.Max(0.1, line.Width * scale) };

    private static ShapeNode MapShape(ShapeNode s, double sx, double sy, double ox, double oy)
    {
        double scale = Math.Min(sx, sy);
        double x = ox + s.X * sx;
        double y = oy + s.Y * sy;
        double w = s.Width * sx;
        double h = s.Height * sy;
        return s switch
        {
            AutoShapeNode a => new AutoShapeNode
            {
                Name = a.Name, X = x, Y = y, Width = w, Height = h,
                RotationDegrees = a.RotationDegrees, FlipH = a.FlipH, FlipV = a.FlipV,
                Hyperlink = a.Hyperlink,
                Geometry = a.Geometry, PresetName = a.PresetName,
                Fill = a.Fill, Line = ScaleLine(a.Line, scale),
                Text = a.Text is null ? null : ScaleBody(a.Text, scale),
            },
            ConnectorNode c => new ConnectorNode
            {
                Name = c.Name, X = x, Y = y, Width = w, Height = h,
                RotationDegrees = c.RotationDegrees, FlipH = c.FlipH, FlipV = c.FlipV,
                Hyperlink = c.Hyperlink,
                Line = ScaleLine(c.Line, scale)!,
            },
            PictureNode p => new PictureNode
            {
                Name = p.Name, X = x, Y = y, Width = w, Height = h,
                RotationDegrees = p.RotationDegrees, FlipH = p.FlipH, FlipV = p.FlipV,
                Hyperlink = p.Hyperlink,
                Image = p.Image, Crop = p.Crop,
            },
            PlaceholderNode p => new PlaceholderNode
            {
                Name = p.Name, X = x, Y = y, Width = w, Height = h,
                RotationDegrees = p.RotationDegrees, FlipH = p.FlipH, FlipV = p.FlipV,
                Hyperlink = p.Hyperlink,
                Kind = p.Kind,
            },
            GroupNode g => MapGroupChildren(g, sx, sy, ox, oy),
            TableNode t => MapTable(t, sx, sy, ox, oy),
            _ => s,
        };
    }

    private static GroupNode MapGroupChildren(GroupNode g, double sx, double sy, double ox, double oy)
    {
        var mapped = new GroupNode
        {
            Name = g.Name,
            X = 0, Y = 0, Width = 1, Height = 1,
            ChildExtentWidth = 1, ChildExtentHeight = 1,
            Hyperlink = g.Hyperlink,
        };
        foreach (var child in g.Children)
            mapped.Children.Add(MapShape(child, sx, sy, ox, oy));
        return mapped;
    }

    private static TableNode MapTable(TableNode t, double sx, double sy, double ox, double oy)
    {
        double scale = Math.Min(sx, sy);
        var mapped = new TableNode
        {
            Name = t.Name,
            X = ox + t.X * sx, Y = oy + t.Y * sy,
            Width = t.Width * sx, Height = t.Height * sy,
            RotationDegrees = t.RotationDegrees, FlipH = t.FlipH, FlipV = t.FlipV,
            Hyperlink = t.Hyperlink,
        };
        foreach (var col in t.Columns) mapped.Columns.Add(new TableColumn(col.Width * sx));
        foreach (var row in t.Rows)
        {
            var newRow = new TableRow { Height = row.Height * sy };
            foreach (var cell in row.Cells)
            {
                newRow.Cells.Add(new TableCell
                {
                    ColumnSpan = cell.ColumnSpan,
                    RowSpan = cell.RowSpan,
                    IsMergedContinuation = cell.IsMergedContinuation,
                    Fill = cell.Fill,
                    Borders = new TableBorders(
                        ScaleLine(cell.Borders.Left, scale),
                        ScaleLine(cell.Borders.Right, scale),
                        ScaleLine(cell.Borders.Top, scale),
                        ScaleLine(cell.Borders.Bottom, scale)),
                    MarginLeft = cell.MarginLeft * sx,
                    MarginRight = cell.MarginRight * sx,
                    MarginTop = cell.MarginTop * sy,
                    MarginBottom = cell.MarginBottom * sy,
                    Anchor = cell.Anchor,
                    Text = cell.Text is null ? null : ScaleBody(cell.Text, scale),
                });
            }
            mapped.Rows.Add(newRow);
        }
        return mapped;
    }

    private void DrawTable(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        TableNode table, double pageHeight)
    {
        WarnRotation(table.RotationDegrees);
        if (table.Rows.Count == 0 || table.Columns.Count == 0) return;
        int n = table.Columns.Count;
        double[] colX = new double[n + 1];
        for (int c = 0; c < n; c++) colX[c + 1] = colX[c] + Math.Max(1, table.Columns[c].Width);
        double[] rowY = new double[table.Rows.Count + 1];
        for (int r = 0; r < table.Rows.Count; r++) rowY[r + 1] = rowY[r] + Math.Max(1, table.Rows[r].Height);

        // 行高按单元格文本自然高度自动增高并下推后续行
        for (int r = 0; r < table.Rows.Count; r++)
        {
            double required = 0;
            int c = 0;
            foreach (var cell in table.Rows[r].Cells)
            {
                if (c >= n) break;
                if (cell.IsMergedContinuation) continue; // hMerge/vMerge 续格不额外占列
                if (cell.Text is { } text)
                {
                    double w = colX[Math.Min(n, c + cell.ColumnSpan)] - colX[c] - cell.MarginLeft - cell.MarginRight;
                    required = Math.Max(required, MeasureTextHeight(text, Math.Max(1, w)) + cell.MarginTop + cell.MarginBottom);
                }
                c += cell.ColumnSpan;
            }
            double delta = Math.Max(0, required - (rowY[r + 1] - rowY[r]));
            if (delta > 0)
                for (int k = r + 1; k <= table.Rows.Count; k++) rowY[k] += delta;
        }

        for (int r = 0; r < table.Rows.Count; r++)
        {
            int c = 0;
            foreach (var cell in table.Rows[r].Cells)
            {
                if (c >= n) break;
                if (cell.IsMergedContinuation) continue; // 合并续格不重复绘制、不额外占列
                int spanC = Math.Min(cell.ColumnSpan, n - c);
                int spanR = Math.Min(cell.RowSpan, table.Rows.Count - r);
                double left = table.X + colX[c];
                double top = table.Y + rowY[r];
                double width = colX[c + spanC] - colX[c];
                double height = rowY[r + spanR] - rowY[r];
                double bottom = pageHeight - (top + height);
                if (cell.Fill is FillModel.SolidFill solid)
                    commands.Add(new DrawRectangleCommand(left, bottom, width, height, solid.Color, null, 0));
                DrawTableBorders(commands, cell.Borders, left, top, width, height,
                    r + spanR == table.Rows.Count, c + spanC == n, pageHeight);
                if (cell.Text is { } text)
                    DrawTextBody(commands, annotations, text,
                        left + cell.MarginLeft, top + cell.MarginTop,
                        Math.Max(1, width - cell.MarginLeft - cell.MarginRight),
                        Math.Max(0, height - cell.MarginTop - cell.MarginBottom), pageHeight);
                c += spanC;
            }
        }
    }

    private static void DrawTableBorders(List<DrawCommand> commands, TableBorders borders,
        double left, double top, double width, double height,
        bool lastRow, bool lastColumn, double pageHeight)
    {
        void Edge(LineModel? line, double x1, double y1, double x2, double y2)
        {
            if (line is not null)
                commands.Add(new DrawLineCommand(x1, pageHeight - y1, x2, pageHeight - y2, line.Color, line.Width));
        }
        Edge(borders.Top, left, top, left + width, top);
        Edge(borders.Left, left, top, left, top + height);
        if (lastRow) Edge(borders.Bottom, left, top + height, left + width, top + height);
        if (lastColumn) Edge(borders.Right, left + width, top, left + width, top + height);
    }

    private double MeasureTextHeight(TextBodyModel body, double boxWidth)
    {
        double total = 0;
        foreach (var paragraph in body.Paragraphs)
        {
            var lines = BreakParagraph(paragraph, boxWidth, body.Wrap);
            total += paragraph.SpaceBefore + paragraph.SpaceAfter;
            foreach (var line in lines) total += line.Height;
        }
        return total;
    }

    // ---------------- 文本排版 ----------------

    private sealed class TokenPiece
    {
        public string Text { get; init; } = string.Empty;
        public bool IsSpace { get; init; }
        public bool IsWord { get; init; }
        public FontSource Font { get; init; } = null!;
        public TextStyle Style { get; init; } = null!;
        public IReadOnlyList<ShapedGlyph> Glyphs { get; init; } = Array.Empty<ShapedGlyph>();
        public double Width { get; init; }
    }

    private sealed class TextLine
    {
        public List<TokenPiece> Pieces { get; } = new();
        public double Width { get; set; }
        public double MaxFontSize { get; set; }
        public double Height { get; set; }
        public double BaselineOffset { get; set; }
    }

    private readonly struct TextToken
    {
        public TextToken(string text, bool isSpace, bool isWord)
        {
            Text = text;
            IsSpace = isSpace;
            IsWord = isWord;
        }

        public string Text { get; }
        public bool IsSpace { get; }
        public bool IsWord { get; }
    }

    private void DrawTextBody(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations, TextBodyModel body,
        double shapeX, double shapeY, double shapeWidth, double shapeHeight, double pageHeight)
    {
        body = PrepareAutoFit(body, shapeWidth, shapeHeight);
        double boxLeft = shapeX + body.LeftInset;
        double boxTop = shapeY + body.TopInset;
        double boxWidth = Math.Max(1, shapeWidth - body.LeftInset - body.RightInset);
        double boxHeight = Math.Max(0, shapeHeight - body.TopInset - body.BottomInset);

        var laidOut = new List<(TextParagraph Paragraph, List<TextLine> Lines)>(body.Paragraphs.Count);
        double totalHeight = 0;
        foreach (var paragraph in body.Paragraphs)
        {
            var lines = BreakParagraph(paragraph, boxWidth, body.Wrap);
            laidOut.Add((paragraph, lines));
            totalHeight += paragraph.SpaceBefore + paragraph.SpaceAfter;
            foreach (var line in lines)
                totalHeight += line.Height;
        }

        double startY = body.Anchor switch
        {
            TextAnchor.Middle => boxTop + (boxHeight - totalHeight) / 2,
            TextAnchor.Bottom => boxTop + boxHeight - totalHeight,
            _ => boxTop,
        };
        // 文本高于形状时按顶端对齐向下溢出，与 PowerPoint 默认（不自动缩小、不裁剪）一致
        if (startY < boxTop) startY = boxTop;

        double y = startY;
        foreach (var (paragraph, lines) in laidOut)
        {
            y += paragraph.SpaceBefore;
            for (int li = 0; li < lines.Count; li++)
            {
                var line = lines[li];
                double regionLeft = boxLeft + paragraph.MarginLeft;
                double regionWidth = Math.Max(0, boxWidth - paragraph.MarginLeft);
                // 悬挂项目符号时，首行正文与后续行统一从 marL 起点排布，符号落在悬挂缩进区
                bool hangingBullet = li == 0 && !string.IsNullOrEmpty(paragraph.BulletText) && paragraph.Indent < -0.01;
                double lineIndent = li == 0 && !hangingBullet ? paragraph.Indent : 0;
                double alignOffset = paragraph.Align switch
                {
                    TextAlign.Center => Math.Max(0, (regionWidth - line.Width) / 2),
                    TextAlign.Right => Math.Max(0, regionWidth - line.Width),
                    _ => 0,
                };
                double lineLeft = regionLeft + lineIndent + alignOffset;

                if (li == 0 && !string.IsNullOrEmpty(paragraph.BulletText))
                    DrawBullet(commands, annotations, paragraph, line, regionLeft, y, pageHeight);

                double extraSpaceWidth = 0;
                if (paragraph.Align == TextAlign.Justify && li < lines.Count - 1 && regionWidth > line.Width)
                {
                    int spaces = line.Pieces.Count(p => p.IsSpace);
                    if (spaces > 0) extraSpaceWidth = (regionWidth - line.Width) / spaces;
                }
                EmitLine(commands, annotations, line, lineLeft, y, pageHeight, extraSpaceWidth);
                y += line.Height;
            }
            y += paragraph.SpaceAfter;
        }
    }

    private TextBodyModel PrepareAutoFit(TextBodyModel body, double boxWidth, double boxHeight)
    {
        if (body.AutoFit != AutoFitMode.Norm) return body;
        double scale = body.FontScale ?? 1.0;
        if (body.FontScale is null)
        {
            double natural = MeasureBodyHeight(body, boxWidth);
            if (natural > boxHeight && boxHeight > 1 && natural > 1)
            {
                scale = Math.Clamp(boxHeight / natural, 0.5, 1.0);
                _warnings.Add("文本自动缩小（normAutofit 未给 fontScale）按溢出比例估算字号。");
            }
        }
        if (Math.Abs(scale - 1.0) < 1e-4 && body.LineSpacingReduction < 1e-4) return body;
        return ScaleBody(body, scale);
    }

    private double MeasureBodyHeight(TextBodyModel body, double boxWidth)
    {
        double total = 0;
        foreach (var paragraph in body.Paragraphs)
        {
            var lines = BreakParagraph(paragraph, boxWidth, body.Wrap);
            total += paragraph.SpaceBefore + paragraph.SpaceAfter;
            foreach (var line in lines) total += line.Height;
        }
        return total;
    }

    private static TextBodyModel ScaleBody(TextBodyModel body, double scale)
    {
        var scaled = new TextBodyModel
        {
            LeftInset = body.LeftInset, TopInset = body.TopInset,
            RightInset = body.RightInset, BottomInset = body.BottomInset,
            Anchor = body.Anchor, Wrap = body.Wrap,
        };
        foreach (var p in body.Paragraphs)
        {
            var clone = new TextParagraph
            {
                Align = p.Align,
                Level = p.Level,
                MarginLeft = p.MarginLeft * scale,
                Indent = p.Indent * scale,
                SpaceBefore = p.SpaceBefore * scale,
                SpaceAfter = p.SpaceAfter * scale,
                LineSpacingMultiplier = p.LineSpacingMultiplier * (1 - body.LineSpacingReduction),
                LineSpacingExact = p.LineSpacingExact * scale,
                DefaultStyle = ScaleStyle(p.DefaultStyle, scale),
                BulletText = p.BulletText,
                BulletFont = p.BulletFont,
                BulletColor = p.BulletColor,
                Numbering = p.Numbering,
            };
            foreach (var inline in p.Inlines)
                clone.Inlines.Add(inline is TextRun r ? new TextRun(r.Text, ScaleStyle(r.Style, scale)) : inline);
            scaled.Paragraphs.Add(clone);
        }
        return scaled;
    }

    private static TextStyle ScaleStyle(TextStyle style, double scale)
        => style with { FontSize = Math.Max(1, style.FontSize * scale) };

    private void DrawBullet(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        TextParagraph paragraph, TextLine line, double regionLeft, double lineTop, double pageHeight)
    {
        string bullet = paragraph.BulletText!;
        double fontSize = line.MaxFontSize > 0 ? line.MaxFontSize : paragraph.DefaultStyle.FontSize;
        var style = paragraph.DefaultStyle with
        {
            FontSize = fontSize,
            Color = paragraph.BulletColor ?? paragraph.DefaultStyle.Color,
            LatinFont = paragraph.BulletFont ?? paragraph.DefaultStyle.LatinFont,
            EastAsianFont = paragraph.BulletFont ?? paragraph.DefaultStyle.EastAsianFont,
        };
        var pieces = ShapeRunTokens(bullet, style);
        var bulletLine = new TextLine
        {
            MaxFontSize = fontSize,
            Height = line.Height,
            BaselineOffset = line.BaselineOffset,
        };
        bulletLine.Pieces.AddRange(pieces);
        foreach (var piece in pieces) bulletLine.Width += piece.Width;

        if (paragraph.Indent < -0.01)
        {
            // 悬挂缩进：项目符号位于首行缩进区，正文起始位置不变
            EmitLine(commands, annotations, bulletLine, regionLeft + paragraph.Indent, lineTop, pageHeight, 0);
        }
        else
        {
            line.Pieces.InsertRange(0, pieces);
            line.Width += bulletLine.Width;
        }
    }

    private List<TextLine> BreakParagraph(TextParagraph paragraph, double boxWidth, bool wrap)
    {
        double available = wrap ? Math.Max(1, boxWidth - paragraph.MarginLeft) : double.PositiveInfinity;
        var lines = new List<TextLine>();
        var current = new TextLine();

        void Flush()
        {
            // 行尾空白不参与行宽与对齐
            while (current.Pieces.Count > 0 && current.Pieces[^1].IsSpace)
            {
                current.Width -= current.Pieces[^1].Width;
                current.Pieces.RemoveAt(current.Pieces.Count - 1);
            }
            FinishLineMetrics(current, paragraph);
            lines.Add(current);
            current = new TextLine();
        }

        foreach (var inline in paragraph.Inlines)
        {
            if (inline is LineBreakInline)
            {
                Flush();
                continue;
            }
            if (inline is not TextRun run || run.Text.Length == 0) continue;

            foreach (var token in ShapeRunTokens(run.Text, run.Style))
            {
                // 折行后的行首空白丢弃；行尾空白在 Flush 中剔除
                if (wrap && token.IsSpace && current.Pieces.Count == 0 && lines.Count > 0) continue;

                if (wrap && current.Pieces.Count > 0 && current.Width + token.Width > available + 0.01)
                    Flush();

                // 超长英文单词/数字串：按字符拆开继续装入
                if (wrap && current.Pieces.Count == 0 && token.IsWord && token.Width > available + 0.01 && token.Text.Length > 1)
                {
                    foreach (char c in token.Text)
                    {
                        string pieceText = c.ToString();
                        var glyphs = _fonts.Shape(pieceText, token.Font);
                        var charPiece = new TokenPiece
                        {
                            Text = pieceText, IsWord = true, Font = token.Font, Style = token.Style,
                            Glyphs = glyphs,
                            Width = _fonts.MeasureWidth(glyphs, token.Font, token.Style.FontSize),
                        };
                        if (current.Pieces.Count > 0 && current.Width + charPiece.Width > available + 0.01)
                            Flush();
                        current.Pieces.Add(charPiece);
                        current.Width += charPiece.Width;
                    }
                    continue;
                }

                current.Pieces.Add(token);
                current.Width += token.Width;
            }
        }

        Flush();
        return lines;
    }

    private static void FinishLineMetrics(TextLine line, TextParagraph paragraph)
    {
        double maxFontSize = paragraph.DefaultStyle.FontSize;
        if (line.Pieces.Count > 0)
        {
            foreach (var piece in line.Pieces)
            {
                if (piece.Style.FontSize > maxFontSize) maxFontSize = piece.Style.FontSize;
            }
        }
        if (maxFontSize <= 0) maxFontSize = 18;
        line.MaxFontSize = maxFontSize;

        double height = paragraph.LineSpacingExact.HasValue
            ? Math.Max(1, paragraph.LineSpacingExact.Value)
            : maxFontSize * DefaultLineHeightFactor * paragraph.LineSpacingMultiplier;
        line.Height = Math.Max(1, height);
        line.BaselineOffset = maxFontSize * BaselineFactor;
    }

    private List<TokenPiece> ShapeRunTokens(string text, TextStyle style)
    {
        var result = new List<TokenPiece>();
        int i = 0;
        while (i < text.Length)
        {
            int start = i;
            bool eastAsian = IsEastAsian(text[i]);
            while (i < text.Length && IsEastAsian(text[i]) == eastAsian) i++;
            string chunk = text[start..i];
            FontSource font = ResolveFont(style, eastAsian);
            foreach (var token in Tokenize(chunk))
            {
                var glyphs = _fonts.Shape(token.Text, font);
                result.Add(new TokenPiece
                {
                    Text = token.Text,
                    IsSpace = token.IsSpace,
                    IsWord = token.IsWord,
                    Font = font,
                    Style = style,
                    Glyphs = glyphs,
                    Width = _fonts.MeasureWidth(glyphs, font, style.FontSize),
                });
            }
        }
        return result;
    }

    private void EmitLine(List<DrawCommand> commands, List<PdfLinkAnnotation> annotations,
        TextLine line, double startX, double lineTop, double pageHeight, double extraSpaceWidth = 0)
    {
        double x = startX;
        double? runX = null;
        double runWidth = 0;
        double runBaselineY = 0;
        FontSource? runFont = null;
        TextStyle? runStyle = null;
        var runText = new StringBuilder();
        var runGlyphs = new List<ShapedGlyph>();

        void FlushRun()
        {
            if (runX.HasValue && runGlyphs.Count > 0)
            {
                commands.Add(new DrawTextCommand(
                    runX.Value, runBaselineY, runText.ToString(), runGlyphs.ToArray(),
                    runFont!, runStyle!.FontSize, runStyle.Color));
                double thickness = Math.Max(0.5, runStyle.FontSize * 0.05);
                if (runStyle.Underline)
                {
                    double uy = runBaselineY - Math.Max(1.0, runStyle.FontSize * 0.1);
                    commands.Add(new DrawLineCommand(runX.Value, uy, runX.Value + runWidth, uy, runStyle.Color, thickness));
                }
                if (runStyle.Strike)
                {
                    double sy = runBaselineY + runStyle.FontSize * 0.28;
                    commands.Add(new DrawLineCommand(runX.Value, sy, runX.Value + runWidth, sy, runStyle.Color, thickness));
                }
                AddLink(annotations, runX.Value, runBaselineY - runStyle.FontSize * 0.9,
                    runX.Value + runWidth, runBaselineY + runStyle.FontSize * 0.2, runStyle.Hyperlink);
            }
            runX = null;
            runWidth = 0;
            runFont = null;
            runStyle = null;
            runGlyphs.Clear();
            runText.Clear();
        }

        foreach (var piece in line.Pieces)
        {
            // 上标/下标：沿基线上下平移（PowerPoint 的 baseline 为字号百分比，不改变字号）
            double baselineShift = piece.Style.BaselineFraction * piece.Style.FontSize;
            double baselineTop = lineTop + line.BaselineOffset - baselineShift;
            double baselineY = pageHeight - baselineTop;

            bool compatible = runX.HasValue
                && runFont!.Key == piece.Font.Key
                && runStyle!.FontSize == piece.Style.FontSize
                && runStyle.Bold == piece.Style.Bold
                && runStyle.Italic == piece.Style.Italic
                && runStyle.Color == piece.Style.Color
                && runStyle.Underline == piece.Style.Underline
                && runStyle.Strike == piece.Style.Strike
                && runStyle.Hyperlink == piece.Style.Hyperlink
                && Math.Abs(runStyle.BaselineFraction - piece.Style.BaselineFraction) < 1e-9
                && Math.Abs(runBaselineY - baselineY) < 1e-6;

            if (!compatible || (extraSpaceWidth > 0 && piece.IsSpace))
            {
                FlushRun();
                runX = x;
                runBaselineY = baselineY;
                runFont = piece.Font;
                runStyle = piece.Style;
            }

            runText.Append(piece.Text);
            runGlyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
            x += piece.Width + (piece.IsSpace ? extraSpaceWidth : 0);
        }
        FlushRun();
    }

    // ---------------- 字体与分词 ----------------

    private FontSource ResolveFont(TextStyle style, bool eastAsian)
    {
        string? family = eastAsian
            ? (style.EastAsianFont ?? style.LatinFont)
            : (style.LatinFont ?? style.EastAsianFont);
        var key = (family ?? string.Empty, style.Bold, style.Italic, eastAsian);
        if (_fontCache.TryGetValue(key, out var cached)) return cached;
        // 目标字体不含中文字形时按 CJK 回退链选字体（含 bold/italic 同字重变体）
        FontSource font = _fonts.ResolveForScript(family, style.Bold, style.Italic, eastAsian);
        _fontCache[key] = font;
        return font;
    }

    private static bool IsEastAsian(char c)
        => (c >= 0x2E80 && c <= 0x9FFF)
        || (c >= 0xF900 && c <= 0xFAFF)
        || (c >= 0xFE30 && c <= 0xFE4F)
        || (c >= 0xFF00 && c <= 0xFFEF);

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

    private static List<TextToken> Tokenize(string text)
    {
        var tokens = new List<TextToken>();
        int i = 0;
        while (i < text.Length)
        {
            char c = text[i];
            if (char.IsWhiteSpace(c))
            {
                int start = i;
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                tokens.Add(new TextToken(text[start..i], true, false));
            }
            else if (IsWordChar(c))
            {
                int start = i;
                while (i < text.Length && IsWordChar(text[i])) i++;
                tokens.Add(new TextToken(text[start..i], false, true));
            }
            else
            {
                tokens.Add(new TextToken(text[i..(i + 1)], false, false));
                i++;
            }
        }
        return tokens;
    }
}

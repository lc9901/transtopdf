using Transtopdf.Core;

namespace Transtopdf.Docx;

internal sealed partial class LayoutEngine
{
    private double LayoutTable(
        TableNode table,
        double contentLeft,
        double contentWidth,
        double topY,
        double contentBottom,
        SectionModel section,
        bool allowPageBreak = true)
    {
        double[] colWidths = ResolveColumnWidths(table, contentWidth);
        var headerRows = table.Rows.Where(r => r.IsHeader).ToList();

        topY += 2;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            double rowHeight = MeasureRowHeight(row, colWidths, table.Properties);
            // 顶层表格：行内脚注引用的脚注区也需预留，否则脚注会与表格行重叠
            bool reserveNotes = allowPageBreak && !_renderingNotes;
            double addedNotes = reserveNotes ? MeasureRowAddedNoteHeight(row) : 0;
            double reservedNotes = reserveNotes ? CurrentPage.NoteHeight : 0;
            if (topY + rowHeight > contentBottom - reservedNotes - addedNotes + 0.01)
            {
                if (!allowPageBreak)
                {
                    _warnings.Add("嵌套表格超出单元格可用空间，已截断。");
                    return contentBottom;
                }
                // 行放不下：多栏节先换到同页下一栏，末栏排满才换页，并在新栏重复表头
                AdvanceFlow(out contentLeft, out contentWidth);
                topY = section.MarginTop;
                colWidths = ResolveColumnWidths(table, contentWidth);
                addedNotes = MeasureRowAddedNoteHeight(row);
                foreach (var header in headerRows)
                {
                    double headerHeight = MeasureRowHeight(header, colWidths, table.Properties);
                    DrawTableRow(header, contentLeft, topY, headerHeight, colWidths, table.Properties,
                        rowIndex: 0, isLastRow: false, section, contentBottom);
                    topY += headerHeight;
                }
            }

            DrawTableRow(row, contentLeft, topY, rowHeight, colWidths, table.Properties,
                rowIndex, rowIndex == table.Rows.Count - 1, section, contentBottom);
            topY += rowHeight;
        }
        return topY + 4;
    }

    private static double[] ResolveColumnWidths(TableNode table, double contentWidth)
    {
        var grid = table.Properties.ColumnWidths;
        double[] widths;
        if (grid.Length > 0 && grid.All(w => w > 0))
            widths = grid.ToArray();
        else
        {
            int count = table.Rows.Count > 0 ? table.Rows[0].Cells.Sum(c => Math.Max(1, c.GridSpan)) : 1;
            count = Math.Max(1, count);
            widths = Enumerable.Repeat(contentWidth / count, count).ToArray();
        }

        double sum = widths.Sum();
        if (sum <= 0) return new[] { contentWidth };
        if (Math.Abs(sum - contentWidth) > 1.0)
        {
            double scale = contentWidth / sum;
            for (int i = 0; i < widths.Length; i++) widths[i] *= scale;
        }
        return widths;
    }

    private double MeasureRowHeight(TableRowNode row, double[] colWidths, TableProperties props)
    {
        double height = 0;
        int col = 0;
        foreach (var cell in row.Cells)
        {
            int span = Math.Min(Math.Max(1, cell.GridSpan), Math.Max(1, colWidths.Length - col));
            double w = colWidths.Skip(col).Take(span).Sum();
            double ml = cell.MarginLeft ?? props.CellMarginLeft;
            double mr = cell.MarginRight ?? props.CellMarginRight;
            double mt = cell.MarginTop ?? props.CellMarginTop;
            double mb = cell.MarginBottom ?? props.CellMarginBottom;
            double contentW = Math.Max(10, w - ml - mr);

            double h = 0;
            if (!cell.IsVMergeContinue)
            {
                foreach (var block in cell.Blocks)
                {
                    if (block is ParagraphNode paragraph)
                    {
                        var resolved = _styles.ResolveParagraph(paragraph);
                        var pieces = ExpandInlines(paragraph.Inlines, resolved, null);
                        var lines = SplitLines(pieces, resolved,
                            Math.Max(10, contentW - resolved.LeftIndent - resolved.RightIndent));
                        h += resolved.SpaceBefore + lines.Sum(l => l.Height) + resolved.SpaceAfter;
                    }
                    else if (block is TableNode nested)
                    {
                        h += MeasureTableHeight(nested, contentW);
                    }
                }
            }
            height = Math.Max(height, h + mt + mb);
            col += span;
        }
        return Math.Max(height, row.Height);
    }

    private double MeasureTableHeight(TableNode table, double contentWidth)
    {
        double[] widths = ResolveColumnWidths(table, contentWidth);
        return table.Rows.Sum(r => MeasureRowHeight(r, widths, table.Properties));
    }

    private void DrawTableRow(
        TableRowNode row,
        double x,
        double topY,
        double rowHeight,
        double[] colWidths,
        TableProperties props,
        int rowIndex,
        bool isLastRow,
        SectionModel section,
        double contentBottom)
    {
        var page = CurrentPage;
        int col = 0;
        for (int ci = 0; ci < row.Cells.Count && col < colWidths.Length; ci++)
        {
            var cell = row.Cells[ci];
            int span = Math.Min(Math.Max(1, cell.GridSpan), colWidths.Length - col);
            double w = colWidths.Skip(col).Take(span).Sum();
            double cellX = x + colWidths.Take(col).Sum();
            double ml = cell.MarginLeft ?? props.CellMarginLeft;
            double mr = cell.MarginRight ?? props.CellMarginRight;
            double mt = cell.MarginTop ?? props.CellMarginTop;
            double mb = cell.MarginBottom ?? props.CellMarginBottom;

            if (cell.Shading.HasValue)
            {
                page.Commands.Add(new DrawRectangleCommand(
                    cellX, page.Height - (topY + rowHeight), w, rowHeight,
                    cell.Shading, null, 0));
            }

            var topBorder = cell.Borders?.Top ?? (rowIndex == 0 ? props.Borders.Top : props.Borders.InsideH);
            var bottomBorder = cell.Borders?.Bottom ?? (isLastRow ? props.Borders.Bottom : props.Borders.InsideH);
            var leftBorder = cell.Borders?.Left ?? (ci == 0 ? props.Borders.Left : props.Borders.InsideV);
            var rightBorder = cell.Borders?.Right ?? (ci == row.Cells.Count - 1 ? props.Borders.Right : props.Borders.InsideV);

            DrawBorder(page, cellX, topY, cellX + w, topY, topBorder);
            DrawBorder(page, cellX, topY + rowHeight, cellX + w, topY + rowHeight, bottomBorder);
            DrawBorder(page, cellX, topY, cellX, topY + rowHeight, leftBorder);
            DrawBorder(page, cellX + w, topY, cellX + w, topY + rowHeight, rightBorder);

            if (!cell.IsVMergeContinue)
            {
                double cy = topY + mt;
                double cellBottom = Math.Min(contentBottom, topY + rowHeight - mb);
                foreach (var block in cell.Blocks)
                {
                    if (block is ParagraphNode paragraph)
                        cy = LayoutParagraph(paragraph, cellX + ml, Math.Max(10, w - ml - mr),
                            cy, cellBottom, section, allowPageBreak: false);
                    else if (block is TableNode nested)
                        cy = LayoutTable(nested, cellX + ml, Math.Max(10, w - ml - mr),
                            cy, cellBottom, section, allowPageBreak: false);
                }
            }
            col += span;
        }
    }

    private static void DrawBorder(PageBuilder page, double x1, double topY1, double x2, double topY2, BorderInfo border)
    {
        if (!border.Present) return;
        page.Commands.Add(new DrawLineCommand(
            x1, page.Height - topY1, x2, page.Height - topY2, border.Color, border.Width));
    }

    /// <summary>统计表格行内新增脚注（排除本页已登记）带来的脚注区高度增量，用于行分页判断。</summary>
    private double MeasureRowAddedNoteHeight(TableRowNode row)
    {
        var references = new List<NoteReferenceNode>();
        foreach (var cell in row.Cells)
        {
            if (cell.IsVMergeContinue) continue;
            CollectNoteRefs(cell.Blocks, references);
        }
        if (references.Count == 0) return 0;

        var page = CurrentPage;
        var additions = new List<PageNote>();
        foreach (var reference in references)
        {
            if (reference.IsEndnote || !_noteNumbers.TryGetValue(reference, out int number)) continue;
            if (page.Notes.Any(n => n.Id == reference.Id) || additions.Any(n => n.Id == reference.Id))
                continue;
            if (!_model.Footnotes.TryGetValue(reference.Id, out var model) || model.IsSeparator || model.IsContinuationSeparator)
                continue;
            additions.Add(new PageNote(reference.Id, false, number, model));
        }
        if (additions.Count == 0) return 0;

        var combined = new List<PageNote>(page.Notes.Count + additions.Count);
        combined.AddRange(page.Notes);
        combined.AddRange(additions);
        return MeasureNoteAreaHeight(combined, page.ContentWidth) - page.NoteHeight;
    }

    private static void CollectNoteRefs(IReadOnlyList<BlockNode> blocks, List<NoteReferenceNode> output)
    {
        foreach (var block in blocks)
        {
            switch (block)
            {
                case ParagraphNode paragraph:
                    CollectInlineNoteRefs(paragraph.Inlines, output);
                    break;
                case TableNode table:
                    foreach (var row in table.Rows)
                        foreach (var cell in row.Cells)
                            CollectNoteRefs(cell.Blocks, output);
                    break;
            }
        }
    }

    private static void CollectInlineNoteRefs(IReadOnlyList<InlineNode> inlines, List<NoteReferenceNode> output)
    {
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case NoteReferenceNode reference:
                    output.Add(reference);
                    break;
                case HyperlinkNode hyperlink:
                    CollectInlineNoteRefs(hyperlink.Children, output);
                    break;
                case FieldNode field:
                    CollectInlineNoteRefs(field.CachedResult, output);
                    break;
                case TextBoxNode textBox:
                    CollectNoteRefs(textBox.Blocks, output);
                    break;
            }
        }
    }
}

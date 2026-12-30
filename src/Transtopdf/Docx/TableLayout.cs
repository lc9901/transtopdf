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

        // WPS 实测：表格紧贴上一段行底（无额外上间距），行高由单元格内容决定
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            double rowHeight = MeasureRowHeight(row, colWidths, table.Properties, section);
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
                // 行高超过剩余空间且行允许拆分（未设 cantSplit、非固定行高）：按段落行切分续页
                if (CanSplitRow(row, colWidths, table.Properties, section))
                {
                    topY = LayoutSplittableRow(table, row, rowIndex, rowIndex == table.Rows.Count - 1,
                        headerRows, table.Properties, section, contentBottom,
                        ref contentLeft, ref contentWidth, ref colWidths, topY);
                    continue;
                }
                // 行放不下且不可拆：多栏节先换到同页下一栏，末栏排满才换页，并在新栏重复表头
                topY = AdvanceTableArea(table, headerRows, table.Properties, section, contentBottom,
                    ref contentLeft, ref contentWidth, ref colWidths);
            }

            DrawTableRow(table, row, contentLeft, topY, rowHeight, colWidths,
                rowIndex, rowIndex == table.Rows.Count - 1, section, contentBottom);
            topY += rowHeight;
        }
        return topY + 4;
    }

    /// <summary>表格行溢出时切换到下一栏/页，并在新区域顶部重复表头行。返回表头之后的内容起始 topY。</summary>
    private double AdvanceTableArea(
        TableNode table,
        List<TableRowNode> headerRows,
        TableProperties props,
        SectionModel section,
        double contentBottom,
        ref double contentLeft,
        ref double contentWidth,
        ref double[] colWidths)
    {
        AdvanceFlow(out contentLeft, out contentWidth);
        double topY = CurrentPage.ContentTop;
        colWidths = ResolveColumnWidths(table, contentWidth);
        foreach (var header in headerRows)
        {
            double headerHeight = MeasureRowHeight(header, colWidths, props, section);
            DrawTableRow(table, header, contentLeft, topY, headerHeight, colWidths,
                rowIndex: 0, isLastRow: false, section, contentBottom);
            topY += headerHeight;
        }
        return topY;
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

    private double MeasureRowHeight(TableRowNode row, double[] colWidths, TableProperties props,
        SectionModel? section = null)
        => Math.Max(MeasureRowContentHeight(row, colWidths, props, section) + RowBorderAllowance(props), row.Height);

    /// <summary>
    /// 行高需额外计入一层边框厚度：WPS 实测正文表格单元格边框 sz=4（0.5pt）时行距 = 网格行高 23.4 + 0.5 = 23.9pt。
    /// 相邻行共用一条边框，按单层计（不累加 top+bottom）。
    /// </summary>
    private static double RowBorderAllowance(TableProperties props)
    {
        // 优先用内部横线（行间相邻共用），单行表无内部横线时取上下外框
        if (props.Borders.InsideH is { Present: true } insideH) return insideH.Width;
        double w = 0;
        if (props.Borders.Top is { Present: true } top) w = Math.Max(w, top.Width);
        if (props.Borders.Bottom is { Present: true } bottom) w = Math.Max(w, bottom.Width);
        return w;
    }

    /// <summary>仅统计单元格内容（含上下内边距）撑起的行高，不含 w:trHeight 的最小/固定行高。</summary>
    private double MeasureRowContentHeight(TableRowNode row, double[] colWidths, TableProperties props,
        SectionModel? section = null)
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

            double h = cell.IsVMergeContinue ? 0 : MeasureCellContentHeight(cell, contentW, section);
            height = Math.Max(height, h + mt + mb);
            col += span;
        }
        return height;
    }

    /// <summary>单元格内容高度（段落行高/段前段后 + 嵌套表格，不含上下内边距）；用于行高测量与 vAlign 垂直定位。</summary>
    private double MeasureCellContentHeight(TableCellNode cell, double contentWidth, SectionModel? section)
    {
        if (cell.IsVMergeContinue) return 0;
        double h = 0;
        foreach (var block in cell.Blocks)
        {
            if (block is ParagraphNode paragraph)
            {
                var resolved = _styles.ResolveParagraph(paragraph);
                var pieces = ExpandInlines(paragraph.Inlines, resolved, null);
                var lines = SplitLines(pieces, resolved,
                    Math.Max(10, contentWidth - resolved.LeftIndent - resolved.RightIndent));
                bool grid = TableGridActive(section, resolved);
                h += resolved.SpaceBefore
                    + (section is null
                        ? lines.Sum(l => l.Height)
                        : lines.Sum(l => ResolveLineHeight(l, resolved, section, grid)))
                    + resolved.SpaceAfter;
            }
            else if (block is TableNode nested)
            {
                h += MeasureTableHeight(nested, contentWidth, section);
            }
        }
        return h;
    }

    /// <summary>
    /// vMerge 合并区（restart 行至最后一个续格）的行高总和，供 vAlign 在合并区总高内垂直定位内容。
    /// 合并区超过当前页可用高度时按 maxHeight 截断（跨页 vMerge 的完整跨页居中未实现，避免内容画到页外）。
    /// </summary>
    private double MeasureVMergeAreaHeight(TableNode table, int restartRow, int targetCol, double[] colWidths,
        TableProperties props, SectionModel? section, double maxHeight)
    {
        double sum = 0;
        for (int r = restartRow; r < table.Rows.Count; r++)
        {
            var c = CellAt(table.Rows[r], targetCol);
            if (r > restartRow && c?.IsVMergeContinue != true) break;
            sum += MeasureRowHeight(table.Rows[r], colWidths, props, section);
            if (sum >= maxHeight - 0.01) return maxHeight;
        }
        return sum;
    }

    private double MeasureTableHeight(TableNode table, double contentWidth, SectionModel? section = null)
    {
        double[] widths = ResolveColumnWidths(table, contentWidth);
        return table.Rows.Sum(r => MeasureRowHeight(r, widths, table.Properties, section));
    }

    private void DrawTableRow(
        TableNode table,
        TableRowNode row,
        double x,
        double topY,
        double rowHeight,
        double[] colWidths,
        int rowIndex,
        bool isLastRow,
        SectionModel section,
        double contentBottom)
    {
        var props = table.Properties;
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

            // w:vMerge 纵向合并区：底纹与左右边框沿合并区连续，内部横线不画，内容只在起始格绘制一次
            int restartRow = cell.IsVMergeContinue ? FindVMergeRestartRow(table, rowIndex, col) : rowIndex;
            var restartCell = restartRow != rowIndex ? CellAt(table.Rows[restartRow], col) : null;
            // mergeDown 仅表示「下一行仍是同列续格」，决定是否抑制当前格底边；
            // 续格自身的顶边由 IsVMergeContinue 单独抑制，合并区末行底边必须正常绘制。
            bool mergeDown = IsVMergeContinueAt(table, rowIndex, col);
            var shading = cell.Shading ?? restartCell?.Shading;
            if (shading.HasValue)
            {
                page.Commands.Add(new DrawRectangleCommand(
                    cellX, page.Height - (topY + rowHeight), w, rowHeight,
                    shading, null, 0));
            }

            var topBorder = cell.IsVMergeContinue ? null
                : cell.Borders?.Top ?? (rowIndex == 0 ? props.Borders.Top : props.Borders.InsideH);
            var bottomBorder = mergeDown ? null
                : cell.Borders?.Bottom ?? (isLastRow ? props.Borders.Bottom : props.Borders.InsideH);
            var leftBorder = cell.Borders?.Left ?? restartCell?.Borders?.Left
                ?? (col == 0 ? props.Borders.Left : props.Borders.InsideV);
            var rightBorder = cell.Borders?.Right ?? restartCell?.Borders?.Right
                ?? (col + span >= colWidths.Length ? props.Borders.Right : props.Borders.InsideV);

            DrawBorder(page, cellX, topY, cellX + w, topY, topBorder);
            DrawBorder(page, cellX, topY + rowHeight, cellX + w, topY + rowHeight, bottomBorder);
            DrawBorder(page, cellX, topY, cellX, topY + rowHeight, leftBorder);
            DrawBorder(page, cellX + w, topY, cellX + w, topY + rowHeight, rightBorder);

            if (!cell.IsVMergeContinue)
            {
                // 单元格内容默认从行顶内缩一层行边框厚度开始（WPS 实测文本基线随边框厚度下移 0.5pt）；
                // w:vAlign=center/bottom 时在行高（vMerge restart 格为合并区总高）内垂直定位。
                double contentW = Math.Max(10, w - ml - mr);
                double allowance = RowBorderAllowance(props);
                double areaHeight = rowHeight;
                if (mergeDown)
                {
                    double maxArea = Math.Max(rowHeight, contentBottom - topY);
                    areaHeight = MeasureVMergeAreaHeight(table, rowIndex, col, colWidths, props, section, maxArea);
                }
                // 仅居中/底部对齐需要内容高；Top 对齐偏移恒为 0，避免无谓的重复测量
                double contentHeight = cell.VerticalAlign == TableCellVerticalAlign.Top
                    ? 0
                    : MeasureCellContentHeight(cell, contentW, section);
                double free = Math.Max(0, areaHeight - mt - mb - allowance - contentHeight);
                double verticalOffset = cell.VerticalAlign switch
                {
                    TableCellVerticalAlign.Center => free / 2,
                    TableCellVerticalAlign.Bottom => free,
                    _ => 0,
                };
                double cy = topY + mt + allowance + verticalOffset;
                double cellBottom = Math.Min(contentBottom, topY + Math.Max(rowHeight, areaHeight) - mb);
                foreach (var block in cell.Blocks)
                {
                    if (block is ParagraphNode paragraph)
                        cy = LayoutParagraph(paragraph, cellX + ml, contentW,
                            cy, cellBottom, section, allowPageBreak: false, inTableCell: true);
                    else if (block is TableNode nested)
                        cy = LayoutTable(nested, cellX + ml, contentW,
                            cy, cellBottom, section, allowPageBreak: false);
                }
            }
            col += span;
        }
    }

    /// <summary>按网格列号定位一行中的单元格（考虑 gridSpan）。</summary>
    private static TableCellNode? CellAt(TableRowNode row, int targetCol)
    {
        int col = 0;
        foreach (var cell in row.Cells)
        {
            int span = Math.Max(1, cell.GridSpan);
            if (col <= targetCol && targetCol < col + span) return cell;
            col += span;
        }
        return null;
    }

    private static bool IsVMergeContinueAt(TableNode table, int rowIndex, int targetCol)
        => rowIndex + 1 < table.Rows.Count
           && CellAt(table.Rows[rowIndex + 1], targetCol)?.IsVMergeContinue == true;

    private static int FindVMergeRestartRow(TableNode table, int rowIndex, int targetCol)
    {
        int r = rowIndex;
        while (r > 0 && CellAt(table.Rows[r], targetCol)?.IsVMergeContinue == true) r--;
        return r;
    }

    private static void DrawBorder(PageBuilder page, double x1, double topY1, double x2, double topY2, BorderInfo? border)
    {
        if (border is not { Present: true }) return;
        page.Commands.Add(new DrawLineCommand(
            x1, page.Height - topY1, x2, page.Height - topY2, border.Color, border.Width));
    }

    // ---------------- 表格行跨页拆分（1.11） ----------------

    /// <summary>可拆分行的前置条件：未设 cantSplit、非固定行高（w:trHeight hRule=exact）、且单元格有内容。</summary>
    private bool CanSplitRow(TableRowNode row, double[] colWidths, TableProperties props, SectionModel? section = null)
        => !row.CantSplit && !row.HeightExact && MeasureRowContentHeight(row, colWidths, props, section) > 0.01;

    /// <summary>拆分单元格内容的最小不可分片段：段落的一行，或嵌套表格整体。</summary>
    private sealed class SplitSlice
    {
        public LayoutLine? Line;
        public ResolvedParagraph? Resolved;
        /// <summary>该行在段落原始行序列中的序号（决定首行缩进与编号对齐）。</summary>
        public int LineIndex;
        public bool HasPrefix;
        public double LineHeight;
        public double TopGap;
        public double BottomGap;
        public TableNode? Table;
        public double TotalHeight => TopGap + LineHeight + BottomGap;
    }

    private sealed class CellSplitFlow
    {
        public double MarginTop;
        public double MarginBottom;
        public double ContentWidth;
        public List<SplitSlice> Slices = new();
        public int NextSlice;
        public int TakeCount;
        public double TakeHeight;
        public bool HasRemaining => NextSlice < Slices.Count;

        public double RemainingHeight()
        {
            double sum = 0;
            for (int i = NextSlice; i < Slices.Count; i++) sum += Slices[i].TotalHeight;
            return sum;
        }
    }

    /// <summary>
    /// 把一行按单元格内容切成行级片段（段落逐行 + 嵌套表格整体），并沿当前滚动游标分页绘制。
    /// 片段高度由各单元格实际容纳的行数决定（取最大者）；行中点（页底/栏底）不绘制下边框，
    /// 续页片段不绘制上边框，左右边框与底纹在每段延续。最后一个片段补齐 w:trHeight 的最小行高。
    /// </summary>
    private double LayoutSplittableRow(
        TableNode table,
        TableRowNode row,
        int rowIndex,
        bool isLastRow,
        List<TableRowNode> headerRows,
        TableProperties props,
        SectionModel section,
        double contentBottom,
        ref double contentLeft,
        ref double contentWidth,
        ref double[] colWidths,
        double topY)
    {
        var flows = BuildCellFlows(row, colWidths, props, section);
        double drawnHeight = 0;
        bool isFirstFragment = true;
        bool justAdvanced = false;
        int guard = 0;

        while (flows.Any(f => f is { HasRemaining: true }))
        {
            if (++guard > 512)
            {
                _warnings.Add("表格行拆分超过安全页数上限，已截断。");
                return contentBottom;
            }

            bool reserveNotes = !_renderingNotes;
            double addedNotes = reserveNotes ? MeasureRemainingRowAddedNoteHeight(flows) : 0;
            double reservedNotes = reserveNotes ? CurrentPage.NoteHeight : 0;
            double avail = contentBottom - reservedNotes - addedNotes + 0.01 - topY;

            // 1) 剩余内容（含行最小高度补齐）能否完整放进当前区域，作为最后一个片段
            double contentFinal = 0;
            foreach (var flow in flows)
            {
                if (flow is null || !flow.HasRemaining) continue;
                double h = flow.MarginTop + flow.RemainingHeight() + flow.MarginBottom;
                contentFinal = Math.Max(contentFinal, h);
            }
            double minRemaining = row.Height > 0 ? Math.Max(0, row.Height - drawnHeight) : 0;
            // 末片段补齐内容高度并计入一层行边框厚度（与 MeasureRowHeight 的最终行高一致）
            double finalHeight = Math.Max(contentFinal, minRemaining) + RowBorderAllowance(props);

            double fragHeight;
            if (finalHeight <= avail + 0.01)
            {
                foreach (var flow in flows)
                {
                    if (flow is null) continue;
                    flow.TakeCount = flow.Slices.Count - flow.NextSlice;
                    flow.TakeHeight = flow.RemainingHeight();
                }
                fragHeight = finalHeight;
            }
            else
            {
                // 2) 按剩余高度贪心装入尽可能多的完整行；每格独立装入，片段高度取各格实际高度最大值
                bool anyProgress = false;
                foreach (var flow in flows)
                {
                    if (flow is null) continue;
                    flow.TakeCount = 0;
                    flow.TakeHeight = 0;
                    if (!flow.HasRemaining) continue;
                    double budget = avail - flow.MarginTop;
                    if (budget <= 0.5) continue;
                    double sum = 0;
                    int take = 0;
                    for (int i = flow.NextSlice; i < flow.Slices.Count; i++)
                    {
                        double h = flow.Slices[i].TotalHeight;
                        if (sum + h > budget + 0.01) break;
                        sum += h;
                        take++;
                    }
                    flow.TakeCount = take;
                    flow.TakeHeight = sum;
                    if (take > 0) anyProgress = true;
                }

                double candidate = 0;
                foreach (var flow in flows)
                {
                    if (flow is null || flow.TakeCount == 0) continue;
                    bool complete = flow.NextSlice + flow.TakeCount >= flow.Slices.Count;
                    double h = flow.MarginTop + flow.TakeHeight + (complete ? flow.MarginBottom : 0);
                    candidate = Math.Max(candidate, h);
                }
                bool allConsumed = flows.All(f => f is null || !f.HasRemaining || f.NextSlice + f.TakeCount >= f.Slices.Count);

                if (!anyProgress || allConsumed)
                {
                    // 当前区域放不下一个可完整留下余量的片段：先换栏/换页；已在新区域顶部仍放不下则强制放入
                    var currentWidths = colWidths;
                    double headersHeight = headerRows.Sum(h => MeasureRowHeight(h, currentWidths, props, section));
                    bool atFreshArea = justAdvanced
                        || topY <= CurrentPage.ContentTop + 2.5 + headersHeight + 0.1;
                    if (!atFreshArea && drawnHeight <= 0.01)
                    {
                        topY = AdvanceTableArea(table, headerRows, props, section, contentBottom,
                            ref contentLeft, ref contentWidth, ref colWidths);
                        justAdvanced = true;
                        continue;
                    }

                    // 强制：每格至少放入第一个片段（例如单行高度即超过整页），允许超出下边界
                    foreach (var flow in flows)
                    {
                        if (flow is null) continue;
                        flow.TakeCount = flow.HasRemaining ? 1 : 0;
                        flow.TakeHeight = flow.HasRemaining ? flow.Slices[flow.NextSlice].TotalHeight : 0;
                    }
                    double forcedCandidate = 0;
                    foreach (var flow in flows)
                    {
                        if (flow is null || flow.TakeCount == 0) continue;
                        bool complete = flow.NextSlice + flow.TakeCount >= flow.Slices.Count;
                        double h = flow.MarginTop + flow.TakeHeight + (complete ? flow.MarginBottom : 0);
                        forcedCandidate = Math.Max(forcedCandidate, h);
                    }
                    bool forcedFinal = flows.All(f => f is null || !f.HasRemaining || f.NextSlice + f.TakeCount >= f.Slices.Count);
                    fragHeight = forcedFinal ? Math.Max(forcedCandidate, finalHeight) : forcedCandidate;
                    _warnings.Add("表格行内容高于页面可用高度，已允许超出页面下边界。");
                }
                else
                {
                    fragHeight = candidate;
                }
            }

            bool hasRemaining = DrawRowFragment(row, flows, contentLeft, topY, fragHeight,
                isFirstFragment, colWidths, props, rowIndex, isLastRow, section, contentBottom);
            topY += fragHeight;
            drawnHeight += fragHeight;
            isFirstFragment = false;
            justAdvanced = false;
            if (!hasRemaining) break;

            // 3) 还有剩余行：换栏/换页、重复表头后继续下一片段
            topY = AdvanceTableArea(table, headerRows, props, section, contentBottom,
                ref contentLeft, ref contentWidth, ref colWidths);
            justAdvanced = true;
        }
        return topY;
    }

    private List<CellSplitFlow?> BuildCellFlows(TableRowNode row, double[] colWidths,
        TableProperties props, SectionModel section)
    {
        double maxImageHeight = Math.Max(40, section.PageHeight - section.MarginTop - section.MarginBottom);
        var flows = new List<CellSplitFlow?>(row.Cells.Count);
        int col = 0;
        for (int ci = 0; ci < row.Cells.Count; ci++)
        {
            if (col >= colWidths.Length)
            {
                flows.Add(null);
                continue;
            }
            var cell = row.Cells[ci];
            int span = Math.Min(Math.Max(1, cell.GridSpan), colWidths.Length - col);
            double w = colWidths.Skip(col).Take(span).Sum();
            double ml = cell.MarginLeft ?? props.CellMarginLeft;
            double mr = cell.MarginRight ?? props.CellMarginRight;
            double mt = cell.MarginTop ?? props.CellMarginTop;
            double mb = cell.MarginBottom ?? props.CellMarginBottom;
            double contentW = Math.Max(10, w - ml - mr);
            CellSplitFlow? flow = null;
            if (!cell.IsVMergeContinue)
            {
                flow = new CellSplitFlow { MarginTop = mt, MarginBottom = mb, ContentWidth = contentW };
                foreach (var block in cell.Blocks)
                {
                    if (block is ParagraphNode paragraph)
                        AppendParagraphSlices(flow, paragraph, section, maxImageHeight);
                    else if (block is TableNode nested)
                    {
                        flow.Slices.Add(new SplitSlice
                        {
                            Table = nested,
                            LineHeight = MeasureTableHeight(nested, contentW, section),
                        });
                    }
                }
            }
            flows.Add(flow);
            col += span;
        }
        return flows;
    }

    private void AppendParagraphSlices(CellSplitFlow flow, ParagraphNode paragraph,
        SectionModel section, double maxImageHeight)
    {
        var resolved = _styles.ResolveParagraph(paragraph);
        string? prefix = resolved.Numbering is not null ? _numbering.Format(resolved.Numbering) : null;
        var pieces = ExpandInlines(paragraph.Inlines, resolved, prefix);
        double innerWidth = Math.Max(20, flow.ContentWidth - resolved.LeftIndent - resolved.RightIndent);
        var lines = SplitLines(pieces, resolved, innerWidth, maxImageHeight);

        // 与 LayoutParagraph(allowPageBreak=false) 的单元格行为一致：仅含分页/分栏符的空行不占高度也不绘制，
        // 但原始行序号仍递增（影响首行缩进/编号对齐）；位于段尾时直接结束该段
        var kept = new List<(LayoutLine Line, int Index)>();
        for (int i = 0; i < lines.Count; i++)
        {
            var line = lines[i];
            if (line.Items.Count == 0 && (line.PageBreakAfter || line.ColumnBreakAfter))
            {
                if (i == lines.Count - 1) break;
                continue;
            }
            kept.Add((line, i));
        }

        if (kept.Count == 0)
        {
            if (resolved.SpaceBefore > 0.01 || resolved.SpaceAfter > 0.01)
            {
                flow.Slices.Add(new SplitSlice
                {
                    Resolved = resolved,
                    TopGap = resolved.SpaceBefore,
                    BottomGap = resolved.SpaceAfter,
                });
            }
            return;
        }

        bool hasPrefix = !string.IsNullOrEmpty(prefix);
        for (int j = 0; j < kept.Count; j++)
        {
            var (line, index) = kept[j];
            flow.Slices.Add(new SplitSlice
            {
                Line = line,
                Resolved = resolved,
                LineIndex = index,
                HasPrefix = hasPrefix,
                LineHeight = ResolveLineHeight(line, resolved, section, TableGridActive(section, resolved)),
                TopGap = j == 0 ? resolved.SpaceBefore : 0,
                BottomGap = j == kept.Count - 1 ? resolved.SpaceAfter : 0,
            });
        }
    }

    /// <summary>
    /// 绘制表格行的当前片段并推进各单元格游标。返回片段绘制后是否仍有未排完的内容。
    /// 行首片段绘制上边框，末片段绘制下边框；片段间左右边框与底纹连续。
    /// </summary>
    private bool DrawRowFragment(
        TableRowNode row,
        List<CellSplitFlow?> flows,
        double x,
        double topY,
        double height,
        bool isFirstFragment,
        double[] colWidths,
        TableProperties props,
        int rowIndex,
        bool isLastRow,
        SectionModel section,
        double contentBottom)
    {
        var page = CurrentPage;
        int col = 0;
        bool anyRemainingAfter = flows.Any(f => f is not null && f.NextSlice + f.TakeCount < f.Slices.Count);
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
                    cellX, page.Height - (topY + height), w, height,
                    cell.Shading, null, 0));
            }

            // 片段在分页/分栏处切开：续段不画上边框、非末段不画下边框（与 Word 行内分页的开口外观一致）
            var topBorder = cell.Borders?.Top ?? (rowIndex == 0 ? props.Borders.Top : props.Borders.InsideH);
            var bottomBorder = cell.Borders?.Bottom ?? (isLastRow ? props.Borders.Bottom : props.Borders.InsideH);
            var leftBorder = cell.Borders?.Left ?? (col == 0 ? props.Borders.Left : props.Borders.InsideV);
            var rightBorder = cell.Borders?.Right ?? (col + span >= colWidths.Length ? props.Borders.Right : props.Borders.InsideV);

            if (isFirstFragment)
                DrawBorder(page, cellX, topY, cellX + w, topY, topBorder);
            if (!anyRemainingAfter)
                DrawBorder(page, cellX, topY + height, cellX + w, topY + height, bottomBorder);
            DrawBorder(page, cellX, topY, cellX, topY + height, leftBorder);
            DrawBorder(page, cellX + w, topY, cellX + w, topY + height, rightBorder);

            if (!cell.IsVMergeContinue && ci < flows.Count && flows[ci] is { } content)
            {
                double contentX = cellX + ml;
                double cy = topY + mt + (isFirstFragment ? RowBorderAllowance(props) : 0);
                double cellBottom = Math.Min(contentBottom, topY + height - mb);
                int end = Math.Min(content.NextSlice + content.TakeCount, content.Slices.Count);
                for (int s = content.NextSlice; s < end; s++)
                {
                    var slice = content.Slices[s];
                    cy += slice.TopGap;
                    if (slice.Line is not null)
                    {
                        DrawCellLine(content, slice, contentX, cy, section);
                        cy += slice.LineHeight;
                    }
                    else if (slice.Table is not null)
                    {
                        LayoutTable(slice.Table, contentX, content.ContentWidth, cy, cellBottom,
                            section, allowPageBreak: false);
                        cy += slice.LineHeight;
                    }
                    cy += slice.BottomGap;
                }
                content.NextSlice = end;
                content.TakeCount = 0;
                content.TakeHeight = 0;
            }
            col += span;
        }
        return flows.Any(f => f is not null && f.HasRemaining);
    }

    /// <summary>按段落行绘制单元格内的一行（与 LayoutParagraph(allowPageBreak=false) 的缩进/对齐规则一致）。</summary>
    private void DrawCellLine(CellSplitFlow flow, SplitSlice slice, double contentX, double topY, SectionModel section)
    {
        var line = slice.Line!;
        var resolved = slice.Resolved!;
        double remaining = Math.Max(0, flow.ContentWidth - resolved.LeftIndent - resolved.RightIndent - line.Width);
        double alignmentOffset = resolved.Alignment switch
        {
            ParagraphAlignment.Center => remaining / 2,
            ParagraphAlignment.Right => remaining,
            _ => 0,
        };
        if (slice.LineIndex == 0 && slice.HasPrefix)
            alignmentOffset = 0;
        double lineX = contentX + resolved.LeftIndent
            + (slice.LineIndex == 0 ? resolved.FirstLineIndent : 0) + alignmentOffset;
        DrawLine(line, lineX, topY, slice.LineHeight, section,
            ResolveBaselineOffset(line, resolved, section, slice.LineHeight, TableGridActive(section, resolved)));
    }

    /// <summary>拆分行内尚未绘制的脚注引用所需预留高度（只统计剩余片段的行/嵌套表，避免跨页重复预留）。</summary>
    private double MeasureRemainingRowAddedNoteHeight(List<CellSplitFlow?> flows)
    {
        var page = CurrentPage;
        var additions = new List<PageNote>();
        foreach (var flow in flows)
        {
            if (flow is null || !flow.HasRemaining) continue;
            for (int s = flow.NextSlice; s < flow.Slices.Count; s++)
            {
                var slice = flow.Slices[s];
                if (slice.Line is not null)
                {
                    foreach (var (_, piece) in slice.Line.Items)
                    {
                        if (piece.Note is not { } note) continue;
                        TryAddSplitNote(note.Id, note.IsEndnote, note.Number, page, additions);
                    }
                }
                else if (slice.Table is not null)
                {
                    var refs = new List<NoteReferenceNode>();
                    CollectNoteRefs(new BlockNode[] { slice.Table }, refs);
                    foreach (var reference in refs)
                    {
                        if (reference.IsEndnote || !_noteNumbers.TryGetValue(reference, out int number)) continue;
                        TryAddSplitNote(reference.Id, false, number, page, additions);
                    }
                }
            }
        }
        if (additions.Count == 0) return 0;

        var combined = new List<PageNote>(page.Notes.Count + additions.Count);
        combined.AddRange(page.Notes);
        combined.AddRange(additions);
        return MeasureNoteAreaHeight(combined, page.ContentWidth) - page.NoteHeight;
    }

    private void TryAddSplitNote(int id, bool isEndnote, int number, PageBuilder page, List<PageNote> additions)
    {
        if (isEndnote) return;
        if (page.Notes.Any(n => n.Id == id) || additions.Any(n => n.Id == id)) return;
        if (!_model.Footnotes.TryGetValue(id, out var model) || model.IsSeparator || model.IsContinuationSeparator)
            return;
        additions.Add(new PageNote(id, false, number, model));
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

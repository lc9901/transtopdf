using System.Globalization;
using System.Text;
using Transtopdf.Core;

namespace Transtopdf.Docx;

/// <summary>
/// DOCX 布局引擎：唯一几何来源。将文档 IR + 样式表转换为 DrawCommand / PdfPage。
/// 内部使用「距页面顶部的 y」计算，输出时统一转换为 PDF 左下角原点坐标。
/// </summary>
internal sealed partial class LayoutEngine
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    private readonly DocumentModel _model;
    private readonly ConversionOptions _options;
    private readonly StyleResolver _styles;
    private readonly FontResolver _fonts;
    private NumberingFormatter _numbering;
    private readonly List<string> _warnings = new();
    private readonly Dictionary<(ResolvedRun Run, bool EastAsian), FontSource> _fontCache = new();

    private int _currentPageNumber;
    private string _currentPageNumberFormat = "decimal";
    private int _currentPageIndex;
    private int _knownTotalPages;
    private List<PageBuilder> _pages = new();
    private List<int> _pageSectionIndex = new();
    private List<int> _pageNumbers = new();
    private readonly Dictionary<string, (int PageIndex, double Top) > _bookmarks = new(StringComparer.Ordinal);
    /// <summary>
    /// 书签名 →（显示页号、该页所属节的页码格式）。PAGEREF 域求值依赖它：
    /// 第一遍布局时字典为空（目录位于书签之前），域回落缓存，布局结束后写入第一遍结果供第二遍使用。
    /// 节格式必须在第一遍末尾同时缓存，否则第二遍排到目录页时目标页尚未建入 _pageSectionIndex。
    /// </summary>
    private readonly Dictionary<string, (int Number, string Format)> _bookmarkPageNumbers = new(StringComparer.Ordinal);
    private List<List<PdfLinkAnnotation>> _pageAnnotations = new();
    /// <summary>正文标题段落对应的 PDF 大纲条目（按文档顺序，第二遍布局结果为准）。</summary>
    private readonly List<PdfOutlineItem> _outlines = new();

    // 脚注/尾注：编号由文档序预扫描一次分配给每个引用节点实例；
    // _suppressNotes 用于页眉页脚与注内容渲染时不响应正文脚注引用；
    // _renderingNotes/_currentNoteRenderNumber 用于注内容渲染时的编号与分页判断。
    private readonly Dictionary<NoteReferenceNode, int> _noteNumbers =
        new(ReferenceEqualityComparer.Instance);
    private readonly List<(int Id, int Number)> _endnoteOrder = new();
    private int _currentNoteRenderNumber;
    private bool _suppressNotes;
    private bool _renderingNotes;

    /// <summary>脚注区与尾注区的短分隔线上下留白（pt）。</summary>
    private const double NoteSeparatorLead = 8;
    private const double NoteSeparatorGap = 4;

    /// <summary>单栏最小可用宽度（pt）：栏数超过可用宽度能容纳的数量时自动减少栏数。</summary>
    private const double MinColumnWidth = 36;

    /// <summary>
    /// 当前排布区域的分栏几何（每栏左边界与宽度，pt，按从左到右排列）。
    /// 多栏节由 BuildPages 按节重建；单栏节、文末尾注页与页眉页脚区域为单项满宽。
    /// </summary>
    private List<(double Left, double Width)> _columns = new() { (0, 0) };
    /// <summary>块级流当前所在的栏索引（0 起）。</summary>
    private int _columnIndex;

    /// <summary>
    /// 抑制文字环绕避让：文本框、表格单元格、页眉页脚与注区内部的排版不读取当前页的浮动对象避让区。
    /// </summary>
    private bool _suppressWrap;
    /// <summary>本遍布局已发出过的去重告警（避免同类提示重复刷屏）。</summary>
    private readonly HashSet<string> _warned = new(StringComparer.Ordinal);
    /// <summary>浮动对象登记序号：同一层序（relativeHeight）内按文档顺序稳定绘制。</summary>
    private int _floatSequence;

    public LayoutEngine(DocumentModel model, ConversionOptions options, FontResolver fonts)
    {
        _model = model;
        _options = options;
        _fonts = fonts;
        _styles = new StyleResolver(model.Styles);
        _numbering = new NumberingFormatter(model.Numbering);
    }

    public IReadOnlyList<string> Warnings => _warnings;

    /// <summary>PDF 书签（大纲）条目；由 w:outlineLvl 与标题样式继承确定。</summary>
    public IReadOnlyList<PdfOutlineItem> Outlines => _outlines;

    public IReadOnlyList<PdfPage> Layout()
    {
        AssignNoteNumbers();
        // 两遍布局：第一遍确定总页数，第二遍使正文与页眉页脚中的 NUMPAGES 均准确
        BuildPages(0);
        int total = _pages.Count;
        BuildPages(total);

        var result = new List<PdfPage>(_pages.Count);
        for (int i = 0; i < _pages.Count; i++)
        {
            var page = _pages[i];
            IReadOnlyList<PdfLinkAnnotation>? annotations =
                i < _pageAnnotations.Count && _pageAnnotations[i].Count > 0 ? _pageAnnotations[i] : null;
            result.Add(new PdfPage(page.Width, page.Height, page.Commands, annotations));
        }
        return result;
    }

    private void BuildPages(int knownTotalPages)
    {
        _knownTotalPages = knownTotalPages;
        _pages = new List<PageBuilder>();
        _pageSectionIndex = new List<int>();
        _pageNumbers = new List<int>();
        _bookmarks.Clear();
        _outlines.Clear();
        _pageAnnotations = new List<List<PdfLinkAnnotation>>();
        _currentPageIndex = 0;
        _fontCache.Clear();
        _warnings.Clear();
        _warned.Clear();
        _floatSequence = 0;
        _numbering = new NumberingFormatter(_model.Numbering);
        if (_model.Notes.FootnoteRestart != "continuous" || _model.Notes.EndnoteRestart != "continuous")
            _warnings.Add("脚注/尾注编号重启规则暂仅支持 continuous，已按全文连续编号。");

        int nextPageNumber = 1;
        for (int s = 0; s < _model.Sections.Count; s++)
        {
            var section = _model.Sections[s];
            int pageNumber = section.PageNumberStart ?? nextPageNumber;
            _columns = ComputeColumns(section);
            ReportColumnLimitations(section, _columns.Count);
            ReportDocGridLimitations(section);
            _columnIndex = 0;
            NewPage(section, s, pageNumber, firstPageOfSection: true);

            double y = CurrentPage.ContentTop;
            double contentBottom = section.PageHeight - section.MarginBottom;

            // 段距折叠：自动段距与相邻段落显式段距相接时，仅保留显式一侧（WPS 实测：正文—标题之间不计自动段距）
            var resolvedCache = new Dictionary<ParagraphNode, ResolvedParagraph>();
            ResolvedParagraph ResolveCached(ParagraphNode node)
            {
                if (!resolvedCache.TryGetValue(node, out var cached))
                {
                    cached = _styles.ResolveParagraph(node);
                    resolvedCache[node] = cached;
                }
                return cached;
            }

            for (int blockIndex = 0; blockIndex < section.Blocks.Count; blockIndex++)
            {
                BlockNode block = section.Blocks[blockIndex];
                // 每块开始前取当前栏几何：上一块可能已在内部发生换栏/换页
                var (columnLeft, columnWidth) = CurrentColumn;
                switch (block)
                {
                    case ParagraphNode paragraph:
                        var currentResolved = ResolveCached(paragraph);
                        bool suppressBefore = false;
                        bool suppressAfter = false;
                        if (currentResolved.SpaceBeforeIsAuto && blockIndex > 0 &&
                            section.Blocks[blockIndex - 1] is ParagraphNode previousParagraph)
                        {
                            var previousResolved = ResolveCached(previousParagraph);
                            suppressBefore = !previousResolved.SpaceAfterIsAuto && previousResolved.SpaceAfter > 0.01;
                        }
                        if (currentResolved.SpaceAfterIsAuto && blockIndex + 1 < section.Blocks.Count &&
                            section.Blocks[blockIndex + 1] is ParagraphNode nextParagraph)
                        {
                            var nextResolved = ResolveCached(nextParagraph);
                            suppressAfter = !nextResolved.SpaceBeforeIsAuto && nextResolved.SpaceBefore > 0.01;
                        }
                        y = LayoutParagraph(paragraph, columnLeft, columnWidth, y, contentBottom, section,
                            suppressSpaceBefore: suppressBefore, suppressSpaceAfter: suppressAfter);
                        break;
                    case TableNode table:
                        y = LayoutTable(table, columnLeft, columnWidth, y, contentBottom, section);
                        break;
                }
            }

            nextPageNumber = _pageNumbers[^1] + 1;
            RenderHeadersAndFooters(section, s, knownTotalPages > 0 ? knownTotalPages : _pages.Count);
        }

        if (_endnoteOrder.Count > 0)
            RenderEndnotes(_model.Sections[^1]);
        // 浮动对象延后到整页排版结束后按层序绘制（behindDoc 在正文下方、其余按 relativeHeight 升序在上方）；
        // 先于页底脚注区渲染，使浮动文本框内的脚注引用也能被脚注区收集。
        FlushFloatingObjects();
        RenderPageFootnotes();
        FinalizeAnnotations();
        // 记录本遍布局得到的「书签 → 显示页号」，供下一遍布局求值 PAGEREF 域
        _bookmarkPageNumbers.Clear();
        foreach (var (name, dest) in _bookmarks)
        {
            if (dest.PageIndex >= 0 && dest.PageIndex < _pageNumbers.Count)
                _bookmarkPageNumbers[name] = (_pageNumbers[dest.PageIndex],
                    PageNumberFormatForPage(dest.PageIndex));
        }
    }

    /// <summary>同步当前页码及其所属节的显示格式（w:pgNumType@w:fmt）。</summary>
    private void SetCurrentPage(int pageNumber, string format)
    {
        _currentPageNumber = pageNumber;
        _currentPageNumberFormat = format;
    }

    /// <summary>取某页所属节的页码格式；索引越界时回落十进制。</summary>
    private string PageNumberFormatForPage(int pageIndex)
        => pageIndex >= 0 && pageIndex < _pageSectionIndex.Count &&
           _pageSectionIndex[pageIndex] >= 0 && _pageSectionIndex[pageIndex] < _model.Sections.Count
            ? _model.Sections[_pageSectionIndex[pageIndex]].PageNumberFormat
            : "decimal";

    /// <summary>
    /// 按域指令中的 \* 格式开关（优先）或节页码格式输出显示页码。
    /// Word 通用域开关区分大小写：\* ROMAN 大写罗马、\* roman 小写罗马、\* ALPHABETIC/alphabetic 字母、\* ARABIC 阿拉伯数字。
    /// </summary>
    private static string FormatPageNumber(int number, string sectionFormat, string instruction)
    {
        if (number <= 0) return number.ToString(Inv);
        string format = ParseFieldFormatSwitch(instruction) ?? sectionFormat;
        return NoteFormatter.Format(number, format);
    }

    private static string? ParseFieldFormatSwitch(string instruction)
    {
        int i = 0;
        while ((i = instruction.IndexOf("\\*", i, StringComparison.Ordinal)) >= 0)
        {
            i += 2;
            while (i < instruction.Length && char.IsWhiteSpace(instruction[i])) i++;
            int start = i;
            while (i < instruction.Length && char.IsLetter(instruction[i])) i++;
            if (i > start)
            {
                string sw = instruction[start..i];
                if (sw == "ROMAN") return "upperRoman";
                if (sw == "roman") return "lowerRoman";
                if (sw == "ALPHABETIC") return "upperLetter";
                if (sw == "alphabetic") return "lowerLetter";
                if (sw.Equals("ARABIC", StringComparison.OrdinalIgnoreCase)) return "decimal";
            }
        }
        return null;
    }

    private void NewPage(SectionModel section, int sectionIndex, int pageNumber, bool firstPageOfSection = false)
    {
        double contentLeft = section.MarginLeft + section.Gutter;
        double contentWidth = Math.Max(20, section.PageWidth - section.MarginLeft - section.MarginRight);
        double contentBottom = section.PageHeight - section.MarginBottom;
        _pages.Add(new PageBuilder(section.PageWidth, section.PageHeight, contentLeft, contentWidth, contentBottom));
        _pageSectionIndex.Add(sectionIndex);
        _pageNumbers.Add(pageNumber);
        _currentPageIndex = _pages.Count - 1;
        SetCurrentPage(pageNumber, section.PageNumberFormat);
        // 页眉高于上边距时（WPS/Word 行为）正文整体下移到页眉底部之下
        _pages[^1].ContentTop = MeasureHeaderPushedTop(section, pageNumber, firstPageOfSection);
    }

    /// <summary>当前排布区域的栏边界：多栏节为所在栏，单栏节/尾注页/页眉页脚为整个内容区。</summary>
    private (double Left, double Width) CurrentColumn
        => _columns.Count == 0 ? (0, 0) : _columns[Math.Min(_columnIndex, _columns.Count - 1)];

    /// <summary>
    /// 计算节的分栏几何：等宽分栏按 (内容宽 - 栏间距 × (n - 1)) / n 均分；
    /// 栏宽小于 MinColumnWidth 时自动减少栏数。不等宽声明（w:equalWidth=0 且各栏宽度不同）
    /// 当前不支持，同样回落为等宽并在 ReportColumnLimitations 中告警。
    /// </summary>
    private static List<(double Left, double Width)> ComputeColumns(SectionModel section)
    {
        double contentLeft = section.MarginLeft + section.Gutter;
        double contentWidth = Math.Max(20, section.PageWidth - section.MarginLeft - section.MarginRight);
        int count = Math.Max(1, section.ColumnCount);
        double gap = Math.Max(0, section.ColumnSpacing);

        if (count > 1)
        {
            // 可用宽度加一个栏间距，反推满足最小栏宽约束的最大栏数
            int maxCount = Math.Max(1, (int)Math.Floor((contentWidth + gap) / (MinColumnWidth + gap)));
            count = Math.Min(count, maxCount);
        }

        if (count <= 1)
            return new List<(double Left, double Width)> { (contentLeft, contentWidth) };

        double columnWidth = (contentWidth - gap * (count - 1)) / count;
        var columns = new List<(double Left, double Width)>(count);
        double x = contentLeft;
        for (int i = 0; i < count; i++)
        {
            columns.Add((x, columnWidth));
            x += columnWidth + gap;
        }
        return columns;
    }

    /// <summary>
    /// 字符网格（snapToChars 或 linesAndChars 的 charSpace）尚未实现：
    /// snapToChars 按无行网格排布，linesAndChars 仅执行行网格吸附，各记一条告警。
    /// </summary>
    private void ReportDocGridLimitations(SectionModel section)
    {
        string type = (section.DocGridType ?? "default").Trim().ToLowerInvariant();
        if (type == "snapTochars")
            _warnings.Add("文档网格类型 snapToChars（仅字符网格）暂未支持，按无行网格排布。");
        else if (type == "linesandchars" && section.DocGridCharSpace > 0.01)
            _warnings.Add("文档字符网格（docGrid charSpace）暂未支持，仅按行网格排布。");
    }

    /// <summary>对当前未完全支持的分栏组合（栏数过多、不等宽）各记一条告警。</summary>
    private void ReportColumnLimitations(SectionModel section, int effectiveCount)
    {
        if (section.ColumnCount <= 1) return;
        if (effectiveCount < section.ColumnCount)
            _warnings.Add($"分栏数 {section.ColumnCount} 超出页面可用宽度，已减少为 {effectiveCount} 栏。");
        if (!section.EqualColumns && HasUnequalColumnWidths(section))
            _warnings.Add("不等宽分栏暂未支持，已按等宽分栏排布。");
    }

    private static bool HasUnequalColumnWidths(SectionModel section)
    {
        var widths = section.ExplicitColumnWidths;
        if (widths.Count == 0) return false;
        if (widths.Count != section.ColumnCount) return true;
        return widths.Any(w => Math.Abs(w - widths[0]) > 0.5);
    }

    /// <summary>
    /// 块级流纵向溢出时的排布切换：多栏节先切到同页下一栏（自上而下、从左到右），
    /// 已在末栏则新建页面并回到首栏。返回新区域的左边界与宽度，新区域顶部一律为 section.MarginTop。
    /// </summary>
    private void AdvanceFlow(out double contentLeft, out double contentWidth)
    {
        if (_columnIndex + 1 < _columns.Count)
        {
            _columnIndex++;
        }
        else
        {
            var section = _model.Sections[_pageSectionIndex[^1]];
            _columnIndex = 0;
            NewPage(section, _pageSectionIndex[^1], _pageNumbers[^1] + 1);
        }
        (contentLeft, contentWidth) = CurrentColumn;
    }

    /// <summary>硬分页（w:br type="page"、pageBreakBefore）：无视剩余栏位直接新建页面并回到首栏。</summary>
    private void ForceNewPage()
    {
        var section = _model.Sections[_pageSectionIndex[^1]];
        _columnIndex = 0;
        NewPage(section, _pageSectionIndex[^1], _pageNumbers[^1] + 1);
    }

    private PageBuilder CurrentPage => _pages[^1];

    /// <summary>
    /// 按字符脚本解析 run 的字体：东亚字符用 eastAsia 槽、西文用 ascii 槽（缺失时互补），
    /// 目标字体不含中文字形时由 FontResolver 回退到支持 CJK 的字体，避免落到 .notdef。
    /// </summary>
    private FontSource GetFont(ResolvedRun run, bool eastAsian)
    {
        var key = (run, eastAsian);
        if (!_fontCache.TryGetValue(key, out FontSource? font))
        {
            string? family = eastAsian
                ? run.EastAsiaFont ?? run.AsciiFont
                : run.AsciiFont ?? run.EastAsiaFont;
            font = _fonts.ResolveForScript(family, run.Bold, run.Italic, eastAsian);
            _fontCache[key] = font;
        }
        return font;
    }

    /// <summary>run 默认（东亚脚本）字体的升部/降部比例，用于行内基线定位与图片行网格吸附。</summary>
    private (double Ascent, double Descent) GetRunMetrics(ResolvedRun run)
        => _fonts.GetVerticalMetrics(GetFont(run, eastAsian: true));

    /// <summary>run 默认（东亚脚本）字体的自然行高比例（hhea asc − desc + lineGap），用于网格单倍行高吸附。</summary>
    private double GetRunLineRatio(ResolvedRun run)
        => _fonts.GetLineHeightRatio(GetFont(run, eastAsian: true));

    // ---------------- 原子片段与行切分 ----------------

    /// <summary>同一次超链接展开共享的目标对象，用于把跨多个片段的矩形合并为一个链接注释。</summary>
    private sealed class LinkTarget
    {
        public LinkTarget(string? uri, string? anchor)
        {
            Uri = uri;
            Anchor = anchor;
        }

        public string? Uri { get; }
        public string? Anchor { get; }
    }

    /// <summary>布局阶段的链接矩形（距页面顶部坐标系），待全部页面排完后解析书签目标并转 PDF 坐标。</summary>
    private sealed record PendingLink(
        double Left, double Right, double Top, double Bottom, string? Uri, string? Anchor);

    /// <summary>脚注/尾注引用片段的登记信息：注 id、类别与预分配的编号。</summary>
    private sealed record NoteRefInfo(int Id, bool IsEndnote, int Number);

    /// <summary>已登记到某页脚注区的注：模型 + 引用编号。</summary>
    private sealed record PageNote(int Id, bool IsEndnote, int Number, NoteModel Model);

    private sealed class AtomicPiece
    {
        public string Text = "";
        public ResolvedRun Run = new();
        /// <summary>该片段实际使用的字体（按字符脚本选定）；由 AddTextPieces 填充。</summary>
        public FontSource? Font;
        public IReadOnlyList<ShapedGlyph> Glyphs = Array.Empty<ShapedGlyph>();
        public double Width;
        public bool IsSpace;
        public bool IsTab;
        public bool IsLineBreak;
        public bool IsPageBreak;
        public bool IsColumnBreak;
        public UnsupportedObjectNode? Unsupported;
        public PdfImageSource? Image;
        public double ImageHeight;
        public ImageCrop? ImageCrop;
        public bool IsFloatingImage;
        public AnchorPosition? Anchor;
        public bool IsFloatingObject;
        public TextBoxNode? TextBox;
        public double TextBoxHeight;
        public LinkTarget? Link;
        public string? Bookmark;
        public NoteRefInfo? Note;
    }

    private sealed class LayoutLine
    {
        public List<(double X, AtomicPiece Piece)> Items = new();
        public double Width;
        public double Height;
        public double MaxFontSize;
        /// <summary>行内主导字体（最大字号片段）的升部/降部比例，用于网格行高下的基线定位。</summary>
        public double AscentRatio = 0.86;
        public double DescentRatio = 0.14;
        /// <summary>行内主导字体（最大字号片段）的自然行高比例（hhea asc − desc + lineGap / upm），用于网格单倍行高吸附。</summary>
        public double LineHeightRatio = 1.2;
        /// <summary>
        /// 行内主导文字片段的实际字号（CJK 优先、同字号取升部大者）；空行/纯图片行/纯文本框行为 0。
        /// 网格单倍行高必须用「实际片段字号 × 该字体自然行高比例」：表格单元格段落默认 run 为 Normal 12pt
        /// 而实际文字 10.5pt，若混用 MaxFontSize(12) × 文字字体比例会把 1 格误算成 2 格 31.2pt（WPS 实测 23.4pt）。
        /// </summary>
        public double LineFontSize;
        public bool HasImage;
        /// <summary>行内含内联文本框：保持其自然行高、不参与网格吸附（与图片行区分，1.5/1.9 既有约定）。</summary>
        public bool HasTextBox;
        public bool IsParagraphEnd;
        public bool PageBreakAfter;
        /// <summary>该行结束后应切换到下一栏（w:br type="column"）。</summary>
        public bool ColumnBreakAfter;
    }

    private List<AtomicPiece> ExpandInlines(IReadOnlyList<InlineNode> inlines, ResolvedParagraph paragraph,
        string? numberingPrefix)
        => ExpandInlines(inlines, paragraph, numberingPrefix, null);

    private List<AtomicPiece> ExpandInlines(IReadOnlyList<InlineNode> inlines, ResolvedParagraph paragraph,
        string? numberingPrefix, LinkTarget? link)
    {
        var pieces = new List<AtomicPiece>();
        if (!string.IsNullOrEmpty(numberingPrefix))
            AddTextPieces(pieces, numberingPrefix, paragraph.DefaultRun, link);
        foreach (var inline in inlines)
            ExpandInline(inline, paragraph, pieces, link);
        return pieces;
    }

    private void ExpandInline(InlineNode inline, ResolvedParagraph paragraph, List<AtomicPiece> pieces,
        LinkTarget? link)
    {
        switch (inline)
        {
            case RunNode run:
                AddTextPieces(pieces, run.Text, _styles.ResolveRun(run.Properties, paragraph), link);
                break;
            case SymbolNode symbol:
                ExpandSymbol(symbol, paragraph, pieces, link);
                break;
            case TabNode tab:
                pieces.Add(new AtomicPiece
                {
                    IsTab = true,
                    Run = _styles.ResolveRun(tab.Properties, paragraph),
                    Link = link,
                });
                break;
            case BreakNode br:
                pieces.Add(new AtomicPiece
                {
                    Run = _styles.ResolveRun(br.Properties, paragraph),
                    IsLineBreak = !br.PageBreak && !br.ColumnBreak,
                    IsPageBreak = br.PageBreak,
                    IsColumnBreak = br.ColumnBreak,
                });
                break;
            case FieldNode field:
                ExpandField(field, paragraph, pieces, link);
                break;
            case HyperlinkNode hyperlink:
                // 内层嵌套超链接不覆盖外层目标
                LinkTarget target = link ?? new LinkTarget(hyperlink.Uri, hyperlink.Anchor);
                foreach (var child in hyperlink.Children)
                    ExpandInline(child, paragraph, pieces, target);
                break;
            case BookmarkNode bookmark:
                pieces.Add(new AtomicPiece { Bookmark = bookmark.Name, Run = paragraph.DefaultRun, Width = 0 });
                break;
            case NoteReferenceNode noteRef:
                ExpandNoteReference(noteRef, paragraph, pieces, link);
                break;
            case NoteMarkerNode marker:
                ExpandNoteMarker(marker, paragraph, pieces, link);
                break;
            case ImageNode image:
                pieces.Add(new AtomicPiece
                {
                    Run = paragraph.DefaultRun,
                    Width = image.Width,
                    Image = image.Image,
                    ImageHeight = image.Height,
                    ImageCrop = image.Crop,
                    IsFloatingImage = image.IsFloating,
                    Anchor = image.Anchor,
                    IsFloatingObject = image.Anchor is not null,
                    Link = link,
                });
                break;
            case TextBoxNode textBox:
                pieces.Add(new AtomicPiece
                {
                    Run = paragraph.DefaultRun,
                    Width = textBox.Width,
                    TextBox = textBox,
                    TextBoxHeight = textBox.Height,
                    Anchor = textBox.Anchor,
                    IsFloatingObject = textBox.Anchor is not null,
                });
                break;
            case UnsupportedObjectNode unsupported:
                HandleUnsupported(unsupported, pieces, paragraph.DefaultRun);
                break;
        }
    }

    /// <summary>
    /// 域求值：按域指令首词分派。NUMPAGES 取总页数，PAGE 取当前显示页号，
    /// PAGEREF 按书签解析目标页号（首遍布局时字典为空，回落域缓存结果），
    /// HYPERLINK \l 把域结果渲染为指向书签的内部链接；其余域（含 TOC）渲染 Word 保存的缓存结果。
    /// </summary>
    private void ExpandField(FieldNode field, ResolvedParagraph paragraph, List<AtomicPiece> pieces, LinkTarget? link)
    {
        string[] tokens = field.Instruction.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        string name = tokens.Length > 0 ? tokens[0].ToUpperInvariant() : "";
        switch (name)
        {
            case "NUMPAGES":
                AddTextPieces(pieces, FormatPageNumber(_knownTotalPages > 0 ? _knownTotalPages : 1,
                    "decimal", field.Instruction), FieldResultRun(field, paragraph), link);
                return;
            case "PAGE":
                AddTextPieces(pieces, FormatPageNumber(_currentPageNumber, _currentPageNumberFormat,
                    field.Instruction), FieldResultRun(field, paragraph), link);
                return;
            case "PAGEREF":
                string? bookmark = tokens.Length > 1 ? TrimFieldToken(tokens[1]) : null;
                if (bookmark is not null && _bookmarkPageNumbers.TryGetValue(bookmark, out var bookmarkPage))
                {
                    AddTextPieces(pieces, FormatPageNumber(bookmarkPage.Number,
                        bookmarkPage.Format, field.Instruction),
                        FieldResultRun(field, paragraph), link);
                    return;
                }
                break;
            case "HYPERLINK":
                string? anchor = null;
                for (int i = 1; i + 1 < tokens.Length; i++)
                {
                    if (string.Equals(tokens[i], "\\l", StringComparison.OrdinalIgnoreCase))
                        anchor = TrimFieldToken(tokens[i + 1]);
                }
                if (anchor is not null)
                {
                    LinkTarget target = link ?? new LinkTarget(null, anchor);
                    foreach (var child in field.CachedResult)
                        ExpandInline(child, paragraph, pieces, target);
                    return;
                }
                break;
        }
        foreach (var child in field.CachedResult)
            ExpandInline(child, paragraph, pieces, link);
    }

    /// <summary>域结果沿用缓存结果中首个 run 的字符属性（字号、字体、颜色等），缺失时退回段落默认 run。</summary>
    private ResolvedRun FieldResultRun(FieldNode field, ResolvedParagraph paragraph)
    {
        foreach (var child in field.CachedResult)
        {
            if (child is RunNode run)
                return _styles.ResolveRun(run.Properties, paragraph);
        }
        return paragraph.DefaultRun;
    }

    private static string TrimFieldToken(string token) => token.Trim().Trim('"');

    /// <summary>脚注/尾注引用：按预分配编号生成上标片段，片段携带注信息供布局时登记到页脚注区。</summary>
    private void ExpandNoteReference(NoteReferenceNode node, ResolvedParagraph paragraph,
        List<AtomicPiece> pieces, LinkTarget? link)
    {
        if (_suppressNotes) return;
        var models = node.IsEndnote ? _model.Endnotes : _model.Footnotes;
        if (!_noteNumbers.TryGetValue(node, out int number) ||
            !models.TryGetValue(node.Id, out var model) ||
            model.IsSeparator || model.IsContinuationSeparator)
        {
            _warnings.Add($"脚注/尾注引用缺少对应内容：id={node.Id}。");
            return;
        }
        string text = NoteFormatter.Format(number,
            node.IsEndnote ? _model.Notes.EndnoteNumberFormat : _model.Notes.FootnoteNumberFormat);
        if (text.Length == 0) return;
        var run = _styles.ResolveRun(node.Properties, paragraph);
        run.Superscript = true;
        AddTextPieces(pieces, text, run, link, new NoteRefInfo(node.Id, node.IsEndnote, number));
    }

    /// <summary>注内容里的编号占位（w:footnoteRef / w:endnoteRef）：用当前正在渲染的注编号输出上标。</summary>
    private void ExpandNoteMarker(NoteMarkerNode marker, ResolvedParagraph paragraph,
        List<AtomicPiece> pieces, LinkTarget? link)
    {
        if (_currentNoteRenderNumber <= 0) return;
        string text = NoteFormatter.Format(_currentNoteRenderNumber,
            marker.IsEndnote ? _model.Notes.EndnoteNumberFormat : _model.Notes.FootnoteNumberFormat);
        if (text.Length == 0) return;
        var run = _styles.ResolveRun(marker.Properties, paragraph);
        run.Superscript = true;
        AddTextPieces(pieces, text, run, link);
    }

    private void HandleUnsupported(UnsupportedObjectNode node, List<AtomicPiece> pieces, ResolvedRun run)
    {
        switch (_options.ImageFallback)
        {
            case ImageFallbackPolicy.Throw:
                throw new ConversionException($"文档包含暂不支持的对象类型：{node.Kind}。");
            case ImageFallbackPolicy.SkipWithWarning:
                _warnings.Add($"已跳过暂不支持的对象：{node.Kind}。");
                break;
            default:
                string label = $"[{node.Kind}]";
                FontSource font = GetFont(run, label.Any(c => TextScript.IsEastAsian(c)));
                var glyphs = _fonts.Shape(label, font);
                _warnings.Add($"已以占位框替代暂不支持的对象：{node.Kind}。");
                pieces.Add(new AtomicPiece
                {
                    Text = label,
                    Run = run,
                    Font = font,
                    Glyphs = glyphs,
                    Width = _fonts.MeasureWidth(glyphs, font, run.FontSize),
                    Unsupported = node,
                });
                break;
        }
    }

    private void AddTextPieces(List<AtomicPiece> pieces, string text, ResolvedRun run,
        LinkTarget? link = null, NoteRefInfo? note = null)
    {
        if (string.IsNullOrEmpty(text)) return;
        double drawSize = RunDrawSize(run);

        // 先按字符脚本切段（东亚 / 非东亚各自取字体），再在段内按空白、单词、单字切 token
        int i = 0;
        while (i < text.Length)
        {
            bool eastAsian = TextScript.IsEastAsian(text[i]);
            int segmentEnd = i + 1;
            while (segmentEnd < text.Length && TextScript.IsEastAsian(text[segmentEnd]) == eastAsian)
                segmentEnd++;
            FontSource font = GetFont(run, eastAsian);

            while (i < segmentEnd)
            {
                char c = text[i];
                if (char.IsWhiteSpace(c))
                {
                    int start = i;
                    while (i < segmentEnd && char.IsWhiteSpace(text[i])) i++;
                    string token = text[start..i];
                    var glyphs = _fonts.Shape(token, font);
                    pieces.Add(new AtomicPiece
                    {
                        Text = token, Run = run, Font = font, Glyphs = glyphs,
                        Width = _fonts.MeasureWidth(glyphs, font, drawSize), IsSpace = true, Link = link,
                        Note = note,
                    });
                    continue;
                }

                if (IsWordChar(c))
                {
                    int start = i;
                    while (i < segmentEnd && IsWordChar(text[i])) i++;
                    string token = text[start..i];
                    var glyphs = _fonts.Shape(token, font);
                    pieces.Add(new AtomicPiece
                    {
                        Text = token, Run = run, Font = font, Glyphs = glyphs,
                        Width = _fonts.MeasureWidth(glyphs, font, drawSize), Link = link, Note = note,
                    });
                    continue;
                }

                string single = text[i..(i + 1)];
                var singleGlyphs = _fonts.Shape(single, font);
                pieces.Add(new AtomicPiece
                {
                    Text = single, Run = run, Font = font, Glyphs = singleGlyphs,
                    Width = _fonts.MeasureWidth(singleGlyphs, font, drawSize), Link = link, Note = note,
                });
                i++;
            }
        }
    }

    private static bool IsWordChar(char c)
        => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';

    /// <summary>
    /// 符号字符（w:sym）：按 FontResolver.ResolveSymbol 选择符号字体（PUA 原码位）或 Unicode 映射字符 + 系统符号字体；
    /// 无法渲染时告警一次并跳过（与「不静默失败」约定一致，避免输出 .notdef 方块）。
    /// </summary>
    private void ExpandSymbol(SymbolNode symbol, ResolvedParagraph paragraph, List<AtomicPiece> pieces,
        LinkTarget? link)
    {
        var run = _styles.ResolveRun(symbol.Properties, paragraph);
        FontResolver.SymbolResolution? resolution = _fonts.ResolveSymbol(symbol.Font, symbol.CodePoint);
        if (resolution is null)
        {
            WarnOnce($"符号字体 {symbol.Font} 缺失且码位 0x{symbol.CodePoint:X4} 无 Unicode 等价映射，已跳过该符号。");
            return;
        }
        var (font, text) = resolution.Value;
        var glyphs = _fonts.Shape(text, font);
        pieces.Add(new AtomicPiece
        {
            Text = text,
            Run = run,
            Font = font,
            Glyphs = glyphs,
            Width = _fonts.MeasureWidth(glyphs, font, RunDrawSize(run)),
            Link = link,
        });
    }

    /// <summary>上标按 65% 字号排版（与 Word 视觉一致），其余按原字号。</summary>
    private static double RunDrawSize(ResolvedRun run) => run.Superscript ? run.FontSize * 0.65 : run.FontSize;

    /// <summary>上标基线相对于行基线的抬升量（PDF 坐标向上为正）。</summary>
    private static double SuperscriptRaise(ResolvedRun run) => run.Superscript ? run.FontSize * 0.33 : 0;

    /// <summary>自动行距返回倍数；exact/atLeast 为固定磅值下限，自然行高按单倍计算。</summary>
    private static double LineHeightMultiplier(ResolvedParagraph paragraph)
        => paragraph.LineSpacingExact || paragraph.LineSpacingAtLeast ? 1.0 : paragraph.LineSpacing;

    /// <summary>
    /// 按固定宽度把片段整体切分为行（脚注区高度测量、整段保持估算等不需要逐行动态宽度的场景）。
    /// </summary>
    private List<LayoutLine> SplitLines(List<AtomicPiece> pieces, ResolvedParagraph paragraph,
        double availableWidth, double maxImageHeight = 700)
    {
        var lines = new List<LayoutLine>();
        var breaker = new ParagraphLineBreaker(this, pieces, paragraph, availableWidth, maxImageHeight);
        while (!breaker.Finished)
        {
            var line = breaker.Next(availableWidth);
            if (line is null) break;
            line.IsParagraphEnd = breaker.Finished;
            lines.Add(line);
        }
        return lines;
    }

    /// <summary>
    /// 段落内联片段到行的增量切分器：每次 Next 按传入的行可用宽度切出下一行，
    /// 使文字环绕场景能逐行动态收窄可用宽度。断行规则（空格丢弃、制表位、
    /// 图片按最大宽度/高度等比缩放、分页符/分栏符/换行符独占行为）与原整段切分完全一致。
    /// </summary>
    private sealed class ParagraphLineBreaker
    {
        private readonly List<AtomicPiece> _pieces;
        private readonly ResolvedParagraph _paragraph;
        private readonly LayoutEngine _owner;
        private readonly double _maxImageWidth;
        private readonly double _maxImageHeight;
        private int _index;
        private bool _firstLine = true;
        private bool _anyLine;

        public ParagraphLineBreaker(LayoutEngine owner, List<AtomicPiece> pieces, ResolvedParagraph paragraph,
            double maxImageWidth, double maxImageHeight)
        {
            _owner = owner;
            _pieces = pieces;
            _paragraph = paragraph;
            _maxImageWidth = maxImageWidth;
            _maxImageHeight = maxImageHeight;
        }

        /// <summary>全部片段已消费且无待输出的折行片段。</summary>
        public bool Finished { get; private set; }

        public LayoutLine? Next(double availableWidth)
        {
            if (Finished) return null;

            double limit = Math.Max(10, availableWidth - (_firstLine ? _paragraph.FirstLineIndent : 0));
            var line = new LayoutLine();
            double x = 0;
            double lineHeight = 0;
            double maxFontSize = _paragraph.DefaultRun.FontSize;
            var defaultMetrics = _owner.GetRunMetrics(_paragraph.DefaultRun);
            double defaultLineRatio = _owner.GetRunLineRatio(_paragraph.DefaultRun);
            // 基线度量取「行内主导字体」：有东亚字符时按字号最大的东亚片段字体（宋体/黑体等，
            // WPS 实测 22pt 目录条目按宋体 0.8594/0.1406 定基线，而非行内数字的 Arial/Times）；
            // 纯西文行按字号最大的西文片段字体；空行回落默认 run 的字体。
            double bestSize = 0, bestAscent = defaultMetrics.Ascent, bestDescent = defaultMetrics.Descent;
            double bestLineRatio = defaultLineRatio;
            double cjkBestSize = 0, cjkAscent = defaultMetrics.Ascent, cjkDescent = defaultMetrics.Descent;
            double cjkLineRatio = defaultLineRatio;
            bool hasCjk = false;

            void TrackMetrics(AtomicPiece piece, double pieceFontSize)
            {
                if (piece.Font is null) return;
                var metrics = _owner._fonts.GetVerticalMetrics(piece.Font);
                double lineRatio = _owner._fonts.GetLineHeightRatio(piece.Font);
                bool cjk = false;
                for (int i = 0; i < piece.Text.Length; i++)
                {
                    if (TextScript.IsEastAsian(piece.Text[i])) { cjk = true; break; }
                }
                if (cjk)
                {
                    hasCjk = true;
                    if (cjkBestSize <= 0 || pieceFontSize > cjkBestSize + 1e-6 ||
                        (Math.Abs(pieceFontSize - cjkBestSize) <= 1e-6 && metrics.Ascent > cjkAscent + 1e-6))
                    {
                        cjkBestSize = pieceFontSize;
                        cjkAscent = metrics.Ascent;
                        cjkDescent = metrics.Descent;
                        cjkLineRatio = lineRatio;
                    }
                }
                else if (bestSize <= 0 || pieceFontSize > bestSize + 1e-6 ||
                    (Math.Abs(pieceFontSize - bestSize) <= 1e-6 && metrics.Ascent > bestAscent + 1e-6))
                {
                    bestSize = pieceFontSize;
                    bestAscent = metrics.Ascent;
                    bestDescent = metrics.Descent;
                    bestLineRatio = lineRatio;
                }
            }

            LayoutLine Finish(bool pageBreakAfter = false, bool columnBreakAfter = false)
            {
                while (line.Items.Count > 0 && line.Items[^1].Piece.IsSpace)
                    line.Items.RemoveAt(line.Items.Count - 1);
                line.Width = x;
                line.Height = lineHeight > 0
                    ? lineHeight
                    : _paragraph.DefaultRun.FontSize * 1.2 * LineHeightMultiplier(_paragraph);
                line.MaxFontSize = maxFontSize;
                line.AscentRatio = hasCjk ? cjkAscent : bestSize > 0 ? bestAscent : defaultMetrics.Ascent;
                line.DescentRatio = hasCjk ? cjkDescent : bestSize > 0 ? bestDescent : defaultMetrics.Descent;
                line.LineHeightRatio = hasCjk ? cjkLineRatio : bestSize > 0 ? bestLineRatio : defaultLineRatio;
                double dominantSize = hasCjk ? cjkBestSize : bestSize;
                line.LineFontSize = dominantSize > 0 ? dominantSize : 0;
                line.PageBreakAfter = pageBreakAfter;
                line.ColumnBreakAfter = columnBreakAfter;
                if (_index >= _pieces.Count) Finished = true;
                _firstLine = false;
                _anyLine = true;
                return line;
            }

            while (_index < _pieces.Count)
            {
                var piece = _pieces[_index];
                if (piece.IsPageBreak)
                {
                    _index++;
                    return Finish(pageBreakAfter: true);
                }
                if (piece.IsColumnBreak)
                {
                    _index++;
                    return Finish(columnBreakAfter: true);
                }
                if (piece.IsLineBreak)
                {
                    _index++;
                    return Finish();
                }
                if (piece.IsSpace && line.Items.Count == 0)
                {
                    _index++;
                    continue;
                }

                // 浮动对象（wp:anchor 图片/文本框）脱离正文流：不占宽度、不影响换行与行高
                if (piece.IsFloatingObject)
                {
                    line.Items.Add((0, piece));
                    _index++;
                    continue;
                }

                // 制表符：推进到下一个制表位；右/居中对齐会把后续内容整体移到制表位左侧，
                // 中间空隙按制表位 leader 填充前导字符
                if (piece.IsTab)
                {
                    var stop = ResolveTabStop(x, _paragraph);
                    double contentStart = ResolveTabContentStart(stop, x, _index + 1);
                    line.Items.Add((x, piece));
                    if (contentStart > x + 0.5 && !string.IsNullOrEmpty(stop.Leader) && stop.Leader != "none")
                        _owner.AddTabLeader(line, piece, x, contentStart, stop.Leader);
                    x = contentStart;
                    double tabRunSize = RunDrawSize(piece.Run);
                    lineHeight = Math.Max(lineHeight, tabRunSize * 1.2 * LineHeightMultiplier(_paragraph));
                    if (tabRunSize > maxFontSize + 1e-6)
                        maxFontSize = tabRunSize;
                    _index++;
                    continue;
                }

                double pieceWidth = piece.Width;
                if (piece.Image is not null)
                {
                    double maxW = Math.Max(10, _maxImageWidth);
                    if (pieceWidth > maxW)
                    {
                        double ratio = maxW / pieceWidth;
                        piece.Width *= ratio;
                        piece.ImageHeight *= ratio;
                        pieceWidth = piece.Width;
                    }
                    if (piece.ImageHeight > _maxImageHeight)
                    {
                        double ratio = _maxImageHeight / piece.ImageHeight;
                        piece.Width *= ratio;
                        piece.ImageHeight *= ratio;
                        pieceWidth = piece.Width;
                    }
                }
                // 允许 0.5pt 容差：制表位常恰好落在版心右边界（如目录右对齐制表位）
                if (!piece.IsSpace && piece.Bookmark is null && x + pieceWidth > limit + 0.5 && line.Items.Count > 0)
                {
                    // 行尾标点悬挂（WPS/Word「允许标点溢出边界」）：逗号/句号等收尾标点可挂在版心右边界外，
                    // 只要其起点仍在版心内，就放入本行并立即结束该行。WPS 实测：35 字行末的「。」起点 x=498、
                    // 墨迹到 502.26（版心右界 505.28），按全角步进 12 计算会误判为换行。
                    bool hanging = x <= limit + 0.5 && IsHangingPunctuation(piece.Text);
                    if (!hanging) return Finish();
                    line.Items.Add((x, piece));
                    x += pieceWidth;
                    double hangingSize = RunDrawSize(piece.Run);
                    double hangingHeight = piece.ImageHeight > 0
                        ? piece.ImageHeight
                        : piece.TextBox is not null
                            ? piece.TextBoxHeight
                            : hangingSize * 1.2 * LineHeightMultiplier(_paragraph);
                    lineHeight = Math.Max(lineHeight, hangingHeight);
                    if (hangingSize > maxFontSize + 1e-6) maxFontSize = hangingSize;
                    TrackMetrics(piece, hangingSize);
                    line.HasImage |= piece.Image is not null;
                    line.HasTextBox |= piece.TextBox is not null;
                    _index++;
                    return Finish();
                }

                line.Items.Add((x, piece));
                x += pieceWidth;

                double pieceHeight = piece.ImageHeight > 0
                    ? piece.ImageHeight
                    : piece.TextBox is not null
                        ? piece.TextBoxHeight
                        : RunDrawSize(piece.Run) * 1.2 * LineHeightMultiplier(_paragraph);
                lineHeight = Math.Max(lineHeight, pieceHeight);
                double pieceFontSize = RunDrawSize(piece.Run);
                if (pieceFontSize > maxFontSize + 1e-6)
                    maxFontSize = pieceFontSize;
                TrackMetrics(piece, pieceFontSize);
                line.HasImage |= piece.Image is not null;
                line.HasTextBox |= piece.TextBox is not null;
                _index++;
            }

            // 片段耗尽：有未输出内容则输出最后一行；整段无任何行（空段落）时补一个空行
            Finished = true;
            if (line.Items.Count > 0 || !_anyLine)
            {
                _firstLine = false;
                _anyLine = true;
                return Finish();
            }
            return null;
        }

        /// <summary>
        /// 右对齐/居中制表位需要知道制表符之后紧跟的内容宽度，才能把内容整体摆到制表位左侧。
        /// 内容范围为紧随制表符、直到下一个制表符/换行/分页/浮动对象之前的所有行内片段。
        /// </summary>
        private double ResolveTabContentStart(TabStopResolution stop, double x, int nextIndex)
        {
            if (stop.Alignment is not (TabAlignment.Right or TabAlignment.Center))
                return stop.Position;
            double width = 0;
            for (int i = nextIndex; i < _pieces.Count; i++)
            {
                var p = _pieces[i];
                if (p.IsTab || p.IsLineBreak || p.IsPageBreak || p.IsColumnBreak || p.IsFloatingObject) break;
                width += p.Width;
            }
            double start = stop.Alignment == TabAlignment.Right
                ? stop.Position - width
                : stop.Position - width / 2;
            return start > x ? start : x;
        }
    }

    /// <summary>解析后的制表位：目标位置（相对版心左边界，pt）、对齐方式与前导符名称。</summary>
    private readonly record struct TabStopResolution(double Position, TabAlignment Alignment, string Leader);

    /// <summary>取 x 右侧最近的制表位；段落未声明时按默认制表位步长（DefaultTabStop）左对齐推进。</summary>
    private static TabStopResolution ResolveTabStop(double x, ResolvedParagraph paragraph)
    {
        foreach (var stop in paragraph.TabStops)
        {
            if (stop.Position > x + 0.5)
                return new TabStopResolution(stop.Position, stop.Alignment, stop.Leader);
        }
        double step = paragraph.DefaultTabStop > 0 ? paragraph.DefaultTabStop : 36;
        return new TabStopResolution((Math.Floor(x / step + 1e-6) + 1) * step, TabAlignment.Left, "none");
    }

    /// <summary>
    /// 在 [fromX, toX) 内为制表位绘制前导符：以点等字符按制表符所在 run 的字体与字号重复，
    /// 整段作为一个文本片段参与排版（可被文本抽取，与 Word 前导符行为一致）。
    /// </summary>
    private void AddTabLeader(LayoutLine line, AtomicPiece tab, double fromX, double toX, string leader)
    {
        char? ch = leader switch
        {
            "dot" => '.',
            "hyphen" => '-',
            "underscore" => '_',
            "middledot" => '\u00B7',
            _ => null,
        };
        if (ch is null) return;
        var run = tab.Run;
        double drawSize = RunDrawSize(run);
        // 前导符字符本身是 ASCII 字符（'.'、'-'、'_'），按西文槽取字体：
        // 宋体下 '.' 为半宽（0.5em），而 Word/WPS 前导符用西文字体（如 Times New Roman）的
        // 周期字形（0.25em），点距才是参照文档的一半；用东亚槽会导致点距稀一倍。
        FontSource font = GetFont(run, eastAsian: false);
        var single = _fonts.Shape(ch.Value.ToString(), font);
        double pitch = _fonts.MeasureWidth(single, font, drawSize);
        if (pitch < 0.5) return;
        int count = (int)Math.Floor((toX - fromX + 0.01) / pitch);
        if (count <= 0) return;
        string text = new string(ch.Value, count);
        var glyphs = _fonts.Shape(text, font);
        line.Items.Add((fromX, new AtomicPiece
        {
            Text = text,
            Run = run,
            Font = font,
            Glyphs = glyphs,
            Width = _fonts.MeasureWidth(glyphs, font, drawSize),
            Link = tab.Link,
        }));
    }

    // ---------------- 段落绘制 ----------------

    private double LayoutParagraph(
        ParagraphNode paragraph,
        double contentLeft,
        double contentWidth,
        double topY,
        double contentBottom,
        SectionModel section,
        bool allowPageBreak = true,
        bool suppressSpaceBefore = false,
        bool suppressSpaceAfter = false,
        bool inTableCell = false)
    {
        var resolved = _styles.ResolveParagraph(paragraph);
        // 自动段距（beforeAutospacing/afterAutospacing）与相邻带显式段距的段落相接时不计入：
        // WPS 实测正文(自动 7pt) 与标题(显式 before=17/after=16.5) 相邻时只保留标题一侧的段距。
        double effectiveSpaceBefore = suppressSpaceBefore ? 0 : resolved.SpaceBefore;
        double effectiveSpaceAfter = suppressSpaceAfter ? 0 : resolved.SpaceAfter;
        string? prefix = resolved.Numbering is not null ? _numbering.Format(resolved.Numbering) : null;
        double leftIndent = resolved.LeftIndent;
        double avail = Math.Max(20, contentWidth - leftIndent - resolved.RightIndent);

        var pieces = ExpandInlines(paragraph.Inlines, resolved, prefix);
        // 标题大纲：仅正文主流程（排除页眉页脚、文本框、脚注尾注与表格内段落）带大纲级别的段落进入 PDF /Outlines
        string? outlineTitle = null;
        if (resolved.OutlineLevel >= 0 && allowPageBreak && !_suppressNotes && !_renderingNotes)
        {
            var titleText = new StringBuilder();
            foreach (var piece in pieces)
            {
                if (piece.IsTab || piece.Bookmark is not null || piece.IsFloatingObject ||
                    piece.IsLineBreak || piece.IsPageBreak || piece.IsColumnBreak) continue;
                titleText.Append(piece.Text);
            }
            string trimmedTitle = titleText.ToString().Trim();
            if (trimmedTitle.Length > 0) outlineTitle = trimmedTitle;
        }
        double maxImageHeight = Math.Max(40, section.PageHeight - section.MarginTop - section.MarginBottom);
        // 行网格吸附仅作用于正文主流程与正文表格单元格：文本框、页眉页脚与注区内部不吸附
        bool gridActive = allowPageBreak
            ? DocGridActive(resolved, section, allowPageBreak)
            : inTableCell && TableGridActive(section, resolved);

        bool movedToFreshArea = false;
        if (allowPageBreak && resolved.PageBreakBefore && topY > CurrentPage.ContentTop + 0.1)
        {
            ForceNewPage();
            (contentLeft, contentWidth) = CurrentColumn;
            avail = Math.Max(20, contentWidth - leftIndent - resolved.RightIndent);
            topY = CurrentPage.ContentTop;
            movedToFreshArea = true;
        }
        else if (allowPageBreak && resolved.KeepLines && topY > CurrentPage.ContentTop + 0.1)
        {
            // 整段保持：按满宽估算整段高度（含段前段后），当前区域剩余高度不足时换到下一栏/页；
            // 段落本身高于整栏时按普通换行处理
            var fullWidthLines = SplitLines(pieces, resolved, avail, maxImageHeight);
            double totalHeight = fullWidthLines.Sum(l => ResolveLineHeight(l, resolved, section, gridActive))
                + effectiveSpaceBefore + effectiveSpaceAfter;
            if (topY + totalHeight > contentBottom)
            {
                AdvanceFlow(out contentLeft, out contentWidth);
                avail = Math.Max(20, contentWidth - leftIndent - resolved.RightIndent);
                topY = CurrentPage.ContentTop;
                movedToFreshArea = true;
            }
        }

        // 整段被推到新页/新栏顶部时不计段前距（WPS 实测：自动分页后的段前距在页顶丢弃）
        if (!movedToFreshArea) topY += effectiveSpaceBefore;
        var breaker = new ParagraphLineBreaker(this, pieces, resolved, avail, maxImageHeight);
        double estimateHeight = EstimateLineHeight(resolved, section, gridActive);
        int lineIndex = 0;
        // 段落边框（w:pBdr）需要首行与末行的页面/坐标：首行确定顶边与左右竖线起点，末行确定底边
        PageBuilder? firstLinePage = null;
        PageBuilder? lastLinePage = null;
        double firstLineTop = 0, firstLineLeft = 0, firstLineRight = 0;
        double lastLineBottom = 0, lastLineLeft = 0, lastLineRight = 0;

        double FinishParagraphBorders(double endTopY)
        {
            if (firstLinePage is not null && lastLinePage is not null)
                DrawParagraphBorders(resolved, firstLinePage, firstLineTop, firstLineLeft, firstLineRight,
                    lastLinePage, lastLineBottom, lastLineLeft, lastLineRight);
            return endTopY;
        }

        while (true)
        {
            // 1) 本行可用的水平区间：若当前纵向带与已登记的浮动对象避让区相交，
            //    取扣除遮挡矩形后最宽的空档；空档过窄（整栏宽遮挡）时把 topY 下推到遮挡物下方重试
            double bandLeft = contentLeft;
            double bandWidth = contentWidth;
            for (int guard = 0; guard < 64; guard++)
            {
                if (!WrapActive) break;
                var band = ResolveWrapBand(topY, estimateHeight, contentLeft, contentWidth);
                if (!band.Blocked) { bandLeft = band.Left; bandWidth = Math.Max(20, band.Right - band.Left); break; }
                if (band.PushTop <= topY + 0.01) break;
                topY = band.PushTop;
            }

            double lineAvail = Math.Max(20, bandWidth - leftIndent - resolved.RightIndent);
            var line = breaker.Next(lineAvail);
            if (line is null) break;
            bool hasFollowingLine = !breaker.Finished;

            // 仅含分隔符的空行（独占一段的分页符/分栏符）：不占高度，直接切换到新栏/页
            if (line.Items.Count == 0 && (line.PageBreakAfter || line.ColumnBreakAfter))
            {
                if (!allowPageBreak)
                {
                    if (!hasFollowingLine) break;
                    lineIndex++;
                    continue;
                }
                if (line.ColumnBreakAfter)
                {
                    AdvanceFlow(out contentLeft, out contentWidth);
                }
                else
                {
                    ForceNewPage();
                    (contentLeft, contentWidth) = CurrentColumn;
                }
                topY = CurrentPage.ContentTop;
                if (!hasFollowingLine) return FinishParagraphBorders(topY);
                lineIndex++;
                continue;
            }

            double lineHeight = ResolveLineHeight(line, resolved, section, gridActive);
            // 脚注区预留：仅正文流（allowPageBreak=true）参与，表格行/文本框由各自逻辑扣除
            bool reserveNotes = allowPageBreak && !_renderingNotes;
            double addedNotes = reserveNotes ? MeasureAddedNoteHeight(line) : 0;
            double reservedNotes = reserveNotes ? CurrentPage.NoteHeight : 0;
            if (topY + lineHeight > contentBottom - reservedNotes - addedNotes + 0.01)
            {
                if (!allowPageBreak)
                {
                    _warnings.Add("内容超出当前可用区域（表格单元格或文本框），已截断。");
                    return contentBottom;
                }
                if (topY > CurrentPage.ContentTop + 0.1)
                {
                    // 纵向溢出：多栏节先换到同页下一栏，末栏排满才换页；新栏/新页按满栏宽落位
                    AdvanceFlow(out contentLeft, out contentWidth);
                    topY = CurrentPage.ContentTop;
                    addedNotes = MeasureAddedNoteHeight(line);
                    bandLeft = contentLeft;
                    bandWidth = contentWidth;
                }
                if (topY + lineHeight > contentBottom - CurrentPage.NoteHeight - addedNotes + 0.01)
                    _warnings.Add("脚注区域超出页面可用高度，已允许超出下边界。");
            }

            double lineX = bandLeft + leftIndent + (lineIndex == 0 ? resolved.FirstLineIndent : 0);
            // 段落边框范围：从段落左缩进边界到右缩进边界（首行缩进不改变边框横向范围）
            double borderLeftX = bandLeft + leftIndent;
            double borderRightX = bandLeft + Math.Max(leftIndent + 1, bandWidth - resolved.RightIndent);
            if (firstLinePage is null)
            {
                firstLinePage = CurrentPage;
                firstLineTop = topY;
                firstLineLeft = borderLeftX;
                firstLineRight = borderRightX;
            }
            double remaining = Math.Max(0, bandWidth - leftIndent - resolved.RightIndent - line.Width);
            double alignmentOffset = resolved.Alignment switch
            {
                ParagraphAlignment.Center => remaining / 2,
                ParagraphAlignment.Right => remaining,
                _ => 0,
            };
            if (lineIndex == 0 && !string.IsNullOrEmpty(prefix))
                alignmentOffset = 0;

            if (lineIndex == 0 && outlineTitle is not null)
            {
                // 落点与书签一致：取标题首行顶部（PDF 左下角坐标系）作为 /XYZ 目标
                _outlines.Add(new PdfOutlineItem(
                    outlineTitle,
                    new PdfDestination(_currentPageIndex, lineX + alignmentOffset, CurrentPage.Height - topY),
                    resolved.OutlineLevel));
            }

            double baselineOffset = ResolveBaselineOffset(line, resolved, section, lineHeight, gridActive);
            DrawLine(line, lineX + alignmentOffset, topY, lineHeight, section, baselineOffset);
            topY += lineHeight;
            lastLinePage = CurrentPage;
            lastLineBottom = topY;
            lastLineLeft = borderLeftX;
            lastLineRight = borderRightX;
            lineIndex++;

            // 分隔符始终生效：段落以分页符/分栏符结束时，后续块直接落在新页/新栏顶部，不再叠加段后间距
            if (allowPageBreak && line.ColumnBreakAfter)
            {
                AdvanceFlow(out contentLeft, out contentWidth);
                topY = CurrentPage.ContentTop;
                if (!hasFollowingLine) return FinishParagraphBorders(topY);
                continue;
            }
            if (allowPageBreak && line.PageBreakAfter)
            {
                ForceNewPage();
                (contentLeft, contentWidth) = CurrentColumn;
                topY = CurrentPage.ContentTop;
                if (!hasFollowingLine) return FinishParagraphBorders(topY);
            }
        }

        return FinishParagraphBorders(topY) + effectiveSpaceAfter;
    }

    /// <summary>
    /// 绘制段落四边边框（w:pBdr）。横边线与段落文本区同宽（左缩进到右缩进）；
    /// 底边线中心位于段落下边界下方 space + 线宽/2、顶边线中心位于段首行上方 space + 线宽/2，
    /// 使线外沿与文字距离为 w:space（与 Word/WPS 的段落边框内间距一致）。
    /// 段落跨页/跨栏时：顶边画在首行所在页、底边画在末行所在页，左右竖线不跨页绘制（避免竖线伸入页边）。
    /// 坐标为 top 坐标系（距页顶向下），写入时转换为 PDF 左下原点坐标系。
    /// </summary>
    private void DrawParagraphBorders(ResolvedParagraph resolved,
        PageBuilder firstPage, double firstTop, double firstLeft, double firstRight,
        PageBuilder lastPage, double lastBottom, double lastLeft, double lastRight)
    {
        if (resolved.BorderTop is { Present: true } topBorder)
        {
            double y = firstPage.Height - (firstTop - topBorder.Space - topBorder.Width / 2);
            firstPage.Commands.Add(new DrawLineCommand(firstLeft, y, firstRight, y, topBorder.Color, topBorder.Width));
        }
        if (resolved.BorderBottom is { Present: true } bottomBorder)
        {
            double y = lastPage.Height - (lastBottom + bottomBorder.Space + bottomBorder.Width / 2);
            lastPage.Commands.Add(new DrawLineCommand(lastLeft, y, lastRight, y, bottomBorder.Color, bottomBorder.Width));
        }
        if (!ReferenceEquals(firstPage, lastPage)) return;
        if (resolved.BorderLeft is { Present: true } leftBorder)
        {
            double x = firstLeft - leftBorder.Space - leftBorder.Width / 2;
            double lineTop = firstPage.Height - (firstTop - leftBorder.Space);
            double lineBottom = firstPage.Height - (lastBottom + leftBorder.Space);
            firstPage.Commands.Add(new DrawLineCommand(x, lineBottom, x, lineTop, leftBorder.Color, leftBorder.Width));
        }
        if (resolved.BorderRight is { Present: true } rightBorder)
        {
            double x = firstRight + rightBorder.Space + rightBorder.Width / 2;
            double lineTop = firstPage.Height - (firstTop - rightBorder.Space);
            double lineBottom = firstPage.Height - (lastBottom + rightBorder.Space);
            firstPage.Commands.Add(new DrawLineCommand(x, lineBottom, x, lineTop, rightBorder.Color, rightBorder.Width));
        }
    }

    /// <summary>
    /// 当前段落是否参与文档网格吸附：仅正文主流程（allowPageBreak=true 且非文本框/页眉页脚/注区内部）、
    /// 节声明了行网格（w:docGrid type 为 lines 或 linesAndChars 且 linePitch&gt;0）、且段落未关闭
    /// 「对齐到网格」（w:snapToGrid，缺省启用）。
    /// </summary>
    private bool DocGridActive(ResolvedParagraph resolved, SectionModel section, bool allowPageBreak)
        => allowPageBreak && !_suppressWrap && !_renderingNotes && section.HasLineGrid && resolved.SnapToGrid;

    /// <summary>
    /// 表格单元格是否参与行网格：WPS 实测 11pt 1.5 倍行距单元格行高 23.9pt（=1.5×15.6 网格 + 边框），
    /// 说明正文表格单元格与正文一样吸附文档网格；页眉页脚（_suppressWrap）、文本框与注区不吸附。
    /// </summary>
    private bool TableGridActive(SectionModel? section, ResolvedParagraph resolved)
        => section is not null && !_suppressWrap && !_renderingNotes && section.HasLineGrid && resolved.SnapToGrid;

    /// <summary>把自动行高向上取整为行网格间距 linePitch 的整数倍（最小 1 格）。</summary>
    private static double SnapAutoLineHeight(double height, SectionModel section, bool gridActive)
    {
        if (!gridActive) return height;
        double pitch = section.DocGridLinePitch;
        if (pitch <= 0.5) return height;
        if (height <= pitch + 1e-6) return pitch;
        return Math.Ceiling(height / pitch - 1e-6) * pitch;
    }

    /// <summary>
    /// 按段落行距规则给出实际行高：exact 用固定磅值；atLeast 取自然行高与磅值之大者（网格生效时再向上吸附）；
    /// auto 行距在网格生效时：先求自然单倍行高 = max(行内最大字号 × 字体自然行高比例, 行自然高 / 倍数)，
    /// 单倍直接吸附到 linePitch 整数倍；多倍取 max(倍数 × linePitch, 吸附后的单倍行高)。
    /// WPS 实测：华文仿宋 12pt/14pt 1.5 倍均占 2 格 31.2pt，黑体 12pt 1.5 倍为 1.5×15.6=23.4pt，
    /// 黑体 16pt 1.5 倍、22pt 单倍占 2 格 31.2pt；表格单元格与正文同一规则（10.5pt 1.5 倍 23.4pt）。
    /// 含图片的行按「图片高 + 字体降部」向上吸附到 linePitch 整数倍（WPS 实测 171.05pt 图片占 12 格 187.2pt、
    /// 303pt 图片占 20 格 312pt，图片在行内上下居中）。
    /// </summary>
    private static double ResolveLineHeight(LayoutLine line, ResolvedParagraph resolved, SectionModel section,
        bool gridActive)
    {
        if (resolved.LineSpacingExact) return resolved.LineSpacing;
        double pitch = section.DocGridLinePitch;
        if (resolved.LineSpacingAtLeast)
        {
            double atLeast = Math.Max(line.Height, resolved.LineSpacing);
            if (gridActive && pitch > 0.5 && !line.HasImage)
                atLeast = Math.Ceiling(atLeast / pitch - 1e-6) * pitch;
            return atLeast;
        }
        if (!gridActive) return line.Height;
        if (pitch <= 0.5) return line.Height;
        // 内联文本框行保持自然行高，不向上吸附到网格（图片行则吸附，见下）
        if (line.HasTextBox && !line.HasImage) return line.Height;
        if (line.HasImage)
        {
            double natural = line.Height + line.DescentRatio * line.MaxFontSize;
            return Math.Ceiling(natural / pitch - 1e-6) * pitch;
        }
        double multiplier = LineHeightMultiplier(resolved);
        // 单倍自然行高：有文字行取「主导片段实际字号 × 该字体自然行高比例」，空行/无文字行取 0
        // （空段落按 line.Height / 倍数 = 默认字号 × 1.2 回落，WPS 实测封面空段 1.5 倍为 23.4 而非 31.2）。
        // line.Height/倍数 同时兜住 1.2em 基准与混排大字号片段。
        double singleNatural = line.LineFontSize > 0 ? line.LineFontSize * line.LineHeightRatio : 0;
        if (multiplier > 1e-6)
            singleNatural = Math.Max(singleNatural, line.Height / multiplier);
        double single = SnapAutoLineHeight(singleNatural, section, true);
        return multiplier > 1.02 ? Math.Max(multiplier * pitch, single) : single;
    }

    /// <summary>行高估算：用于环绕避让的纵向带判断与整段保持估算，与 ResolveLineHeight 保持同一网格规则。</summary>
    private double EstimateLineHeight(ResolvedParagraph resolved, SectionModel section, bool gridActive)
    {
        double fontSize = resolved.DefaultRun.FontSize;
        double multiplier = LineHeightMultiplier(resolved);
        double lineRatio = GetRunLineRatio(resolved.DefaultRun);
        double natural = fontSize * 1.2 * multiplier;
        if (resolved.LineSpacingExact) return Math.Max(1, resolved.LineSpacing);
        if (resolved.LineSpacingAtLeast)
        {
            double atLeast = Math.Max(fontSize * 1.2, resolved.LineSpacing);
            double pitch = section.DocGridLinePitch;
            if (gridActive && pitch > 0.5)
                atLeast = Math.Ceiling(atLeast / pitch - 1e-6) * pitch;
            return atLeast;
        }
        if (!gridActive) return natural;
        double linePitch = section.DocGridLinePitch;
        if (linePitch <= 0.5) return natural;
        double singleNatural = Math.Max(fontSize * lineRatio, fontSize * 1.2);
        double single = SnapAutoLineHeight(singleNatural, section, true);
        return multiplier > 1.02 ? Math.Max(multiplier * linePitch, single) : single;
    }

    /// <summary>
    /// 行内基线距行顶的偏移（top 坐标系）。
    /// 网格生效时按字体的 hhea 升部/降部把行高在字面上下均分：
    /// <c>偏移 = (行高 - (升部+降部)×字号) / 2 + 升部×字号</c>。
    /// WPS 实测覆盖：12pt 单倍 15.6pt 行基线 12.11、22pt 单倍 31.2pt 基线 23.5、
    /// 22pt 2.4 倍 37.44pt 行基线 26.63、30pt 单倍 46.8pt 基线 34.18、10.5pt atLeast 15.6pt 行基线 11.57。
    /// 无网格/固定磅值行距保持既有规则（多倍/行高放大时行底 - 0.132em，否则 0.82em 顶对齐）。
    /// </summary>
    private static double ResolveBaselineOffset(LayoutLine line, ResolvedParagraph resolved, SectionModel section,
        double lineHeight, bool gridActive)
    {
        double fs = Math.Max(1, line.MaxFontSize);
        if (line.HasImage) return (line.Height + fs * 0.8) / 2;
        bool gridSized = gridActive && !resolved.LineSpacingExact;
        if (gridSized)
        {
            double ascent = line.AscentRatio;
            double descent = line.DescentRatio;
            return (lineHeight - (ascent + descent) * fs) / 2 + ascent * fs;
        }
        bool bottomAligned = !resolved.LineSpacingExact && !resolved.LineSpacingAtLeast &&
            (resolved.LineSpacing > 1.02 || lineHeight > line.Height + 0.5);
        return bottomAligned ? lineHeight - fs * 0.132 : fs * 0.82;
    }

    /// <summary>行尾可悬挂出右边界的中文收尾标点（句号、逗号、顿号等），对应 WPS/Word 的标点悬挂规则。</summary>
    private static bool IsHangingPunctuation(string text)
    {
        if (text.Length == 0) return false;
        foreach (char c in text)
        {
            if ("，。、；：！？）】》」』”’…—·".IndexOf(c) < 0) return false;
        }
        return true;
    }

    private void DrawLine(LayoutLine line, double startX, double topY, double lineHeight, SectionModel section,
        double baselineOffset)
    {
        PageBuilder page = CurrentPage;
        // 网格下行内图片行高比图片本身多 1 个网格行距，图片上下居中放置
        double imageLeading = line.HasImage && lineHeight > line.Height + 0.01 ? (lineHeight - line.Height) / 2 : 0;
        double baselineTop = topY + baselineOffset;
        double baselinePdfY = page.Height - baselineTop;

        // 合并同一行内字体/字号/颜色/装饰一致且位置连续的片段，避免逐字 BT/ET 导致文本抽取断行
        double? runX = null;
        double runWidth = 0;
        double runBaselineY = 0;
        double runDrawSize = 0;
        FontSource? runFont = null;
        ResolvedRun? runStyle = null;
        var runText = new StringBuilder();
        var runGlyphs = new List<ShapedGlyph>();

        void Flush()
        {
            if (runX.HasValue && runGlyphs.Count > 0)
            {
                page.Commands.Add(new DrawTextCommand(
                    runX.Value, runBaselineY, runText.ToString(), runGlyphs.ToArray(),
                    runFont!, runDrawSize, runStyle!.Color));
                if (runStyle.Underline)
                    page.Commands.Add(new DrawLineCommand(
                        runX.Value, runBaselineY - 1.5, runX.Value + runWidth, runBaselineY - 1.5,
                        runStyle.Color, 0.5));
                if (runStyle.Strike)
                {
                    double mid = runBaselineY + runDrawSize * 0.28;
                    page.Commands.Add(new DrawLineCommand(
                        runX.Value, mid, runX.Value + runWidth, mid, runStyle.Color, 0.5));
                }
            }
            runX = null;
            runWidth = 0;
            runBaselineY = 0;
            runDrawSize = 0;
            runFont = null;
            runStyle = null;
            runText.Clear();
            runGlyphs.Clear();
        }

        // 同一行内属于同一超链接的片段合并为一个矩形
        var linkRects = new Dictionary<LinkTarget, (double Left, double Right)>();
        void TrackLink(AtomicPiece piece, double left, double right)
        {
            if (piece.Link is null || right <= left) return;
            if (linkRects.TryGetValue(piece.Link, out var existing))
                linkRects[piece.Link] = (Math.Min(existing.Left, left), Math.Max(existing.Right, right));
            else
                linkRects[piece.Link] = (left, right);
        }

        foreach (var (relativeX, piece) in line.Items)
        {
            double x = startX + relativeX;
            if (piece.Bookmark is not null)
            {
                // 书签目标：取所在行顶部（PDF 坐标系）作为跳转落点，同名书签以首次出现为准
                Flush();
                _bookmarks.TryAdd(piece.Bookmark, (_currentPageIndex, page.Height - topY));
                continue;
            }
            if (piece.IsTab)
            {
                Flush();
                continue;
            }
            if (piece.IsFloatingObject)
            {
                Flush();
                QueueAnchoredPiece(piece, startX, topY, section);
                continue;
            }
            TrackLink(piece, x, x + piece.Width);
            if (piece.Note is not null && !_suppressNotes)
                RegisterNote(piece.Note);
            FontSource? font = piece.Font;

            if (piece.Image is not null)
            {
                Flush();
                if (piece.IsFloatingImage)
                    _warnings.Add("浮动图片缺少有效锚点，已降级为行内排版。");
                page.Commands.Add(new DrawImageCommand(
                    x, page.Height - (topY + imageLeading + piece.ImageHeight),
                    piece.Width, piece.ImageHeight, piece.Image, piece.ImageCrop));
                continue;
            }

            if (piece.TextBox is not null)
            {
                Flush();
                RenderTextBox(piece.TextBox, x, topY, section);
                continue;
            }

            if (piece.Unsupported is not null)
            {
                Flush();
                double boxW = Math.Max(36, piece.Width + 8);
                double boxH = Math.Max(14, piece.Run.FontSize * 1.3);
                page.Commands.Add(new DrawRectangleCommand(
                    x, page.Height - (topY + boxH), boxW, boxH,
                    null, new PdfColor(160, 160, 160), 0.5));
            }

            if (piece.Glyphs.Count == 0)
            {
                Flush();
                continue;
            }

            // 未经 AddTextPieces 创建的文本片段（当前无）按首字符脚本补选字体
            font ??= GetFont(piece.Run, piece.Text.Length > 0 && TextScript.IsEastAsian(piece.Text[0]));

            double drawSize = RunDrawSize(piece.Run);
            double pieceBaselineY = baselinePdfY + SuperscriptRaise(piece.Run);
            bool compatible = runX.HasValue && runFont!.Key == font.Key
                && runStyle!.FontSize == piece.Run.FontSize
                && runStyle.Bold == piece.Run.Bold
                && runStyle.Italic == piece.Run.Italic
                && runStyle.Superscript == piece.Run.Superscript
                && runStyle.Color == piece.Run.Color
                && runStyle.Underline == piece.Run.Underline
                && runStyle.Strike == piece.Run.Strike
                && Math.Abs(pieceBaselineY - runBaselineY) < 0.01
                && Math.Abs(x - (runX.Value + runWidth)) < 0.3;
            if (!compatible)
            {
                Flush();
                runX = x;
                runFont = font;
                runStyle = piece.Run;
                runBaselineY = pieceBaselineY;
                runDrawSize = drawSize;
            }
            runText.Append(piece.Text);
            runGlyphs.AddRange(piece.Glyphs);
            runWidth += piece.Width;
        }
        Flush();

        foreach (var (target, rect) in linkRects)
            page.Links.Add(new PendingLink(rect.Left, rect.Right, topY, topY + lineHeight, target.Uri, target.Anchor));
    }

    // ---------------- 浮动对象与文本框 ----------------

    /// <summary>文字环绕避让区类型：Square 为四周型矩形；TopAndBottom 为上下型（整栏宽，文字只在其上下）。</summary>
    private enum WrapZoneKind { Square, TopAndBottom }

    /// <summary>页面上的文字环绕避让区（页面绝对坐标，top 坐标系）。</summary>
    private sealed record WrapZone(WrapZoneKind Kind, double Left, double Right, double Top, double Bottom);

    /// <summary>已定位、等待整页排版结束后按层序绘制的浮动对象。</summary>
    private sealed class PendingFloat
    {
        public int RelativeHeight;
        public int Sequence;
        public bool BehindDoc;
        public double Left, Top, Width, Height;
        public PdfImageSource? Image;
        public ImageCrop? Crop;
        public TextBoxNode? TextBox;
        public SectionModel Section = null!;
        public List<DrawCommand>? Commands;
    }

    /// <summary>环绕避让区解算结果：Blocked 时表示当前纵向带无足够宽空档，需把行下推到 PushTop。</summary>
    private readonly record struct WrapBand(double Left, double Right, bool Blocked, double PushTop);

    /// <summary>当前段落排版是否读取浮动对象避让区（仅正文主流程启用）。</summary>
    private bool WrapActive => !_suppressWrap && !_renderingNotes && CurrentPage.WrapZones.Count > 0;

    /// <summary>
    /// 核对锚点绝对位置后登记浮动对象：按环绕模式在当前页登记文字避让区，
    /// 实际绘制延后到整页排版结束（FlushFloatingObjects），以便按 behindDoc 与 relativeHeight 决定层序。
    /// </summary>
    private void QueueAnchoredPiece(AtomicPiece piece, double lineLeft, double lineTop, SectionModel section)
    {
        double width;
        double height;
        if (piece.TextBox is not null)
        {
            // 随内容收缩的文本框（a:spAutoFit / mso-fit-shape-to-text）：按实际内容宽高定位，
            // 居中对齐才会以文字自身中心对齐（如页脚居中页码框）
            if (piece.TextBox.AutoFit)
                piece.TextBox = FitTextBoxToContent(piece.TextBox, section);
            width = piece.TextBox.Width;
            height = piece.TextBox.Height;
        }
        else if (piece.Image is not null)
        {
            width = piece.Width;
            height = piece.ImageHeight;
        }
        else return;

        var anchor = piece.Anchor;
        var (left, top) = ResolveAnchorPosition(anchor, section, lineLeft, lineTop, width, height);
        bool behindDoc = anchor?.BehindDoc ?? false;
        // 置于文字下方的对象不参与文字避让（Word 中 behindDoc 通常与 wrapNone 搭配）
        if (!behindDoc && !_suppressWrap)
            RegisterWrapZone(anchor, left, top, width, height);

        CurrentPage.Floats.Add(new PendingFloat
        {
            RelativeHeight = anchor?.RelativeHeight ?? 0,
            Sequence = _floatSequence++,
            BehindDoc = behindDoc,
            Left = left,
            Top = top,
            Width = width,
            Height = height,
            Image = piece.Image,
            Crop = piece.ImageCrop,
            TextBox = piece.TextBox,
            Section = section,
        });
    }

    /// <summary>
    /// 计算自动调整大小文本框（AutoFit）收缩后的尺寸：取内容最大行宽与总行高加上内边距，
    /// 上限不超过声明的原始尺寸（只缩不放）。用于锚点居中对齐时以真实内容尺寸参与布局。
    /// </summary>
    private TextBoxNode FitTextBoxToContent(TextBoxNode box, SectionModel section)
    {
        if (box.Blocks.Count == 0) return box;
        bool savedNotes = _suppressNotes;
        _suppressNotes = true;
        try
        {
            double availableWidth = Math.Max(10, box.Width - box.InsetLeft - box.InsetRight);
            double maxLineWidth = 0;
            double totalHeight = 0;
            foreach (var block in box.Blocks)
            {
                if (block is ParagraphNode paragraph)
                {
                    var resolved = _styles.ResolveParagraph(paragraph);
                    var pieces = ExpandInlines(paragraph.Inlines, resolved, null);
                    var lines = SplitLines(pieces, resolved, availableWidth);
                    totalHeight += resolved.SpaceBefore + resolved.SpaceAfter;
                    foreach (var line in lines)
                    {
                        double lineWidth = 0;
                        foreach (var (itemX, item) in line.Items)
                        {
                            if (item.IsFloatingObject) continue;
                            if (item.IsTab)
                            {
                                lineWidth = Math.Max(lineWidth, ResolveTabStop(itemX, resolved).Position);
                                continue;
                            }
                            lineWidth = Math.Max(lineWidth, itemX + item.Width);
                        }
                        maxLineWidth = Math.Max(maxLineWidth, lineWidth);
                        totalHeight += line.Height;
                    }
                }
                else if (block is TableNode table)
                {
                    totalHeight += MeasureTableHeight(table, availableWidth);
                    maxLineWidth = availableWidth;
                }
            }
            double width = maxLineWidth + box.InsetLeft + box.InsetRight + 0.6;
            double height = totalHeight + box.InsetTop + box.InsetBottom + 0.6;
            return box with
            {
                Width = Math.Clamp(width, box.InsetLeft + box.InsetRight + 1, box.Width),
                Height = Math.Clamp(height, box.InsetTop + box.InsetBottom + 1, box.Height),
            };
        }
        finally
        {
            _suppressNotes = savedNotes;
        }
    }

    /// <summary>
    /// 按锚点声明的环绕方式登记避让区：square 为矩形（四周型；tight/through 按其外接矩形近似并告警一次），
    /// topAndBottom 为整页宽的上下型阻挡带；避让区按 dist* 环绕间距向外扩展。
    /// </summary>
    private void RegisterWrapZone(AnchorPosition? anchor, double left, double top, double width, double height)
    {
        if (anchor is null) return;
        string mode = (anchor.WrapMode ?? "none").Trim().ToLowerInvariant();
        if (mode is "none" or "") return;
        if (mode is "tight" or "through")
        {
            WarnOnce("紧密型/穿越型文字环绕已按矩形（四周型）近似处理。");
            mode = "square";
        }
        double dl = Math.Max(0, anchor.WrapDistanceLeft);
        double dt = Math.Max(0, anchor.WrapDistanceTop);
        double dr = Math.Max(0, anchor.WrapDistanceRight);
        double db = Math.Max(0, anchor.WrapDistanceBottom);
        var page = CurrentPage;
        if (mode == "topandbottom")
            page.WrapZones.Add(new WrapZone(WrapZoneKind.TopAndBottom, 0, page.Width, top - dt, top + height + db));
        else if (mode == "square")
            page.WrapZones.Add(new WrapZone(WrapZoneKind.Square, left - dl, left + width + dr, top - dt, top + height + db));
    }

    private void WarnOnce(string message)
    {
        if (_warned.Add(message))
            _warnings.Add(message);
    }

    /// <summary>
    /// 计算给定纵向带（topY 起 estimateHeight 高）在当前栏内可用的水平区间：
    /// 扣除与该纵向带相交的矩形避让区后取最宽空档；上下型避让区或剩余空档窄于阈值时返回 Blocked 与下推位置。
    /// </summary>
    private WrapBand ResolveWrapBand(double topY, double estimateHeight, double columnLeft, double columnWidth)
    {
        double fullLeft = columnLeft;
        double fullRight = columnLeft + columnWidth;
        var zones = CurrentPage.WrapZones;
        if (zones.Count == 0) return new WrapBand(fullLeft, fullRight, false, 0);

        double probeTop = topY;
        double probeBottom = topY + Math.Max(4, estimateHeight);
        double pushTop = double.NaN;
        var blocked = new List<(double L, double R)>();
        foreach (var zone in zones)
        {
            if (zone.Right <= fullLeft + 0.01 || zone.Left >= fullRight - 0.01) continue;
            if (zone.Bottom <= probeTop + 0.01 || zone.Top >= probeBottom - 0.01) continue;
            if (zone.Kind == WrapZoneKind.TopAndBottom)
            {
                pushTop = double.IsNaN(pushTop) ? zone.Bottom : Math.Max(pushTop, zone.Bottom);
                continue;
            }
            double l = Math.Clamp(zone.Left, fullLeft, fullRight);
            double r = Math.Clamp(zone.Right, fullLeft, fullRight);
            if (r > l + 0.01) blocked.Add((l, r));
        }
        if (!double.IsNaN(pushTop))
            return new WrapBand(fullLeft, fullRight, true, pushTop);
        if (blocked.Count == 0)
            return new WrapBand(fullLeft, fullRight, false, 0);

        blocked.Sort((a, b) => a.L.CompareTo(b.L));
        double bestLeft = fullLeft, bestRight = fullLeft, bestWidth = -1;
        double cursor = fullLeft;
        foreach (var (l, r) in blocked)
        {
            if (l > cursor + 0.01)
            {
                double gap = l - cursor;
                if (gap > bestWidth) { bestWidth = gap; bestLeft = cursor; bestRight = l; }
            }
            if (r > cursor) cursor = r;
        }
        if (fullRight > cursor + 0.01 && fullRight - cursor > bestWidth)
        {
            bestWidth = fullRight - cursor;
            bestLeft = cursor;
            bestRight = fullRight;
        }

        const double minBandWidth = 24;
        if (bestWidth >= minBandWidth)
            return new WrapBand(bestLeft, bestRight, false, 0);

        // 剩余空档过窄：视为整栏被遮挡，把行下推到所有相交阻挡物的下边界之后
        double bottom = double.NaN;
        foreach (var zone in zones)
        {
            if (zone.Right <= fullLeft + 0.01 || zone.Left >= fullRight - 0.01) continue;
            if (zone.Bottom <= probeTop + 0.01 || zone.Top >= probeBottom - 0.01) continue;
            bottom = double.IsNaN(bottom) ? zone.Bottom : Math.Max(bottom, zone.Bottom);
        }
        if (double.IsNaN(bottom)) bottom = probeBottom;
        return new WrapBand(fullLeft, fullRight, true, bottom);
    }

    /// <summary>
    /// 整页排版结束后绘制浮动对象，并按层序合并到页面指令流：
    /// behindDoc 对象合并到最前（在正文下方），其余对象按 relativeHeight 升序追加在正文之后（值大者在上），
    /// 同层按文档出现顺序稳定排序。
    /// </summary>
    private void FlushFloatingObjects()
    {
        var savedPages = _pages;
        int savedPageIndex = _currentPageIndex;
        int savedPageNumber = _currentPageNumber;
        string savedPageNumberFormat = _currentPageNumberFormat;
        var savedColumns = _columns;
        int savedColumnIndex = _columnIndex;
        bool savedSuppressWrap = _suppressWrap;
        bool savedSuppressNotes = _suppressNotes;
        bool savedRenderingNotes = _renderingNotes;
        try
        {
            _suppressWrap = true;
            for (int p = 0; p < savedPages.Count; p++)
            {
                var page = savedPages[p];
                if (page.Floats.Count == 0) continue;
                _pages = new List<PageBuilder> { page };
                _currentPageIndex = p;
                SetCurrentPage(_pageNumbers[p], PageNumberFormatForPage(p));

                var original = page.Commands;
                var behind = new List<PendingFloat>();
                var front = new List<PendingFloat>();
                // 渲染文本框内部可能再登记嵌套浮动对象，按索引遍历以覆盖追加项
                for (int i = 0; i < page.Floats.Count; i++)
                {
                    var pending = page.Floats[i];
                    page.Commands = new List<DrawCommand>();
                    RenderPendingFloat(pending);
                    pending.Commands = page.Commands;
                    (pending.BehindDoc ? behind : front).Add(pending);
                }
                page.Commands = original;

                int total = original.Count;
                foreach (var f in page.Floats) total += f.Commands?.Count ?? 0;
                var merged = new List<DrawCommand>(total);
                foreach (var f in behind.OrderBy(f => f.RelativeHeight).ThenBy(f => f.Sequence))
                    if (f.Commands is not null) merged.AddRange(f.Commands);
                merged.AddRange(original);
                foreach (var f in front.OrderBy(f => f.RelativeHeight).ThenBy(f => f.Sequence))
                    if (f.Commands is not null) merged.AddRange(f.Commands);
                page.Commands = merged;
                page.Floats.Clear();
            }
        }
        finally
        {
            _pages = savedPages;
            _currentPageIndex = savedPageIndex;
            _currentPageNumber = savedPageNumber;
            _currentPageNumberFormat = savedPageNumberFormat;
            _columns = savedColumns;
            _columnIndex = savedColumnIndex;
            _suppressWrap = savedSuppressWrap;
            _suppressNotes = savedSuppressNotes;
            _renderingNotes = savedRenderingNotes;
        }
    }

    private void RenderPendingFloat(PendingFloat pending)
    {
        if (pending.TextBox is not null)
        {
            RenderTextBox(pending.TextBox, pending.Left, pending.Top, pending.Section);
        }
        else if (pending.Image is not null)
        {
            CurrentPage.Commands.Add(new DrawImageCommand(
                pending.Left, CurrentPage.Height - (pending.Top + pending.Height),
                pending.Width, pending.Height, pending.Image, pending.Crop));
        }
    }

    /// <summary>
    /// 递归布局文本框内容：先画填充/描边矩形，再把内部块级流（段落、表格、嵌套文本框）
    /// 按内边距限定在文本框矩形内排版；不发生分页，超出下边界时截断并记告警。
    /// </summary>
    private void RenderTextBox(TextBoxNode box, double left, double top, SectionModel section)
    {
        PageBuilder page = CurrentPage;
        if (box.Fill.HasValue || box.Stroke.HasValue)
        {
            page.Commands.Add(new DrawRectangleCommand(
                left, page.Height - (top + box.Height), box.Width, box.Height,
                box.Fill, box.Stroke, box.StrokeWidth));
        }

        double innerLeft = left + box.InsetLeft;
        double innerWidth = Math.Max(10, box.Width - box.InsetLeft - box.InsetRight);
        double innerBottom = top + box.Height - box.InsetBottom;
        double y = top + box.InsetTop;
        // 文本框内部是独立排版区域：不受页面级浮动对象避让区影响
        bool savedSuppressWrap = _suppressWrap;
        _suppressWrap = true;
        try
        {
            foreach (var block in box.Blocks)
            {
                if (y >= innerBottom - 0.01) break;
                switch (block)
                {
                    case ParagraphNode paragraph:
                        y = LayoutParagraph(paragraph, innerLeft, innerWidth, y, innerBottom, section, allowPageBreak: false);
                        break;
                    case TableNode table:
                        y = LayoutTable(table, innerLeft, innerWidth, y, innerBottom, section, allowPageBreak: false);
                        break;
                }
            }
        }
        finally
        {
            _suppressWrap = savedSuppressWrap;
        }
    }

    /// <summary>
    /// 把锚点相对基准（page/margin/column/character/paragraph/line）与偏移换算为
    /// 距页面左上角的绝对坐标（top 坐标系，与布局引擎内部一致）。
    /// column 基准指向当前栏，因此浮动对象在多栏节中随所在栏定位。
    /// </summary>
    private (double Left, double Top) ResolveAnchorPosition(
        AnchorPosition? anchor, SectionModel section, double lineLeft, double lineTop, double width, double height)
    {
        if (anchor is null) return (lineLeft, lineTop);

        var (columnLeft, columnWidth) = CurrentColumn;
        double fullContentWidth = Math.Max(20, section.PageWidth - section.MarginLeft - section.MarginRight);
        double contentBottom = section.PageHeight - section.MarginBottom;

        double baseX;
        double areaX;
        switch ((anchor.HorizontalFrom ?? "column").Trim().ToLowerInvariant())
        {
            case "page":
                baseX = 0;
                areaX = section.PageWidth;
                break;
            case "margin":
            case "leftmargin":
            case "rightmargin":
            case "insidemargin":
            case "outsidemargin":
                baseX = section.MarginLeft;
                areaX = fullContentWidth;
                break;
            case "character":
            case "char":
            case "text":
            case "paragraph":
            case "line":
                baseX = lineLeft;
                areaX = Math.Max(0, columnLeft + columnWidth - lineLeft);
                break;
            default: // column：当前栏
                baseX = columnLeft;
                areaX = columnWidth;
                break;
        }
        double left = anchor.HorizontalAlign is not null
            ? baseX + AlignOffset(anchor.HorizontalAlign, areaX, width)
            : baseX + anchor.HorizontalOffset;

        double baseY;
        double areaY;
        switch ((anchor.VerticalFrom ?? "paragraph").Trim().ToLowerInvariant())
        {
            case "page":
                baseY = 0;
                areaY = section.PageHeight;
                break;
            case "margin":
            case "topmargin":
            case "bottommargin":
            case "insidemargin":
            case "outsidemargin":
                baseY = section.MarginTop;
                areaY = Math.Max(0, contentBottom - section.MarginTop);
                break;
            default: // paragraph / line / 未知基准：相对当前行顶部，可用高度到正文下边界
                baseY = lineTop;
                areaY = Math.Max(0, contentBottom - lineTop);
                break;
        }
        double top = anchor.VerticalAlign is not null
            ? baseY + AlignOffset(anchor.VerticalAlign, areaY, height)
            : baseY + anchor.VerticalOffset;

        return (left, top);
    }

    /// <summary>按对齐方式返回区域内的偏移：left/top 为 0，center 居中，right/bottom 靠末端。</summary>
    private static double AlignOffset(string? align, double area, double size) => (align ?? "").Trim().ToLowerInvariant() switch
    {
        "center" => (area - size) / 2,
        "right" or "bottom" => area - size,
        _ => 0,
    };

    // ---------------- 页眉页脚 ----------------

    private void RenderHeadersAndFooters(SectionModel section, int sectionIndex, int totalPages)
    {
        int firstIndex = _pages.Count - 1;
        while (firstIndex > 0 && _pageSectionIndex[firstIndex - 1] == sectionIndex)
            firstIndex--;

        RenderHeaderFooterRange(section, firstIndex, _pages.Count - 1, totalPages, firstPageOfSection: true);
        DrawColumnSeparators(section, firstIndex, _pages.Count - 1);
    }

    /// <summary>
    /// 正文可排布区上边界：取节上边距与页眉底部之大者（页眉高于上边距时把正文下推，
    /// 与 WPS/Word 一致；本样例 header2 含两行表格页眉，正文整体下移约 7.7pt）。
    /// 页眉高度用与正式绘制相同的块级管线在临时页上试排得出。
    /// </summary>
    private double MeasureHeaderPushedTop(SectionModel section, int pageNumber, bool firstPageOfSection)
    {
        bool isFirst = firstPageOfSection && section.DifferentFirstPage;
        bool isEven = _model.EvenAndOddHeaders && pageNumber % 2 == 0;
        string? headerId = isFirst ? section.HeaderFirstId
            : isEven ? section.HeaderEvenId ?? section.HeaderDefaultId
            : section.HeaderDefaultId;
        if (headerId is null || !_model.HeaderFooters.TryGetValue(headerId, out var header))
            return section.MarginTop;

        var savedPages = _pages;
        var savedPageSectionIndex = _pageSectionIndex;
        var savedPageNumbers = _pageNumbers;
        var savedColumns = _columns;
        int savedColumnIndex = _columnIndex;
        int savedPageIndex = _currentPageIndex;
        int savedPageNumber = _currentPageNumber;
        string savedPageNumberFormat = _currentPageNumberFormat;
        bool savedSuppressNotes = _suppressNotes;
        bool savedSuppressWrap = _suppressWrap;
        try
        {
            _suppressNotes = true;
            _suppressWrap = true;
            double left = section.MarginLeft + section.Gutter;
            double width = Math.Max(20, section.PageWidth - section.MarginLeft - section.MarginRight);
            _columns = new List<(double Left, double Width)> { (left, width) };
            _columnIndex = 0;
            double contentBottom = section.PageHeight - section.MarginBottom;
            var probe = new PageBuilder(section.PageWidth, section.PageHeight, left, width, contentBottom)
            {
                ContentTop = section.MarginTop,
            };
            _pages = new List<PageBuilder> { probe };
            _pageSectionIndex = new List<int> { 0 };
            _pageNumbers = new List<int> { pageNumber };
            _currentPageIndex = 0;
            SetCurrentPage(pageNumber, section.PageNumberFormat);
            double bottom = RenderHeaderFooterBlocks(header.Blocks, left, width, section.HeaderDistance, section);
            return Math.Max(section.MarginTop, bottom);
        }
        finally
        {
            _pages = savedPages;
            _pageSectionIndex = savedPageSectionIndex;
            _pageNumbers = savedPageNumbers;
            _columns = savedColumns;
            _columnIndex = savedColumnIndex;
            _currentPageIndex = savedPageIndex;
            _currentPageNumber = savedPageNumber;
            _currentPageNumberFormat = savedPageNumberFormat;
            _suppressNotes = savedSuppressNotes;
            _suppressWrap = savedSuppressWrap;
        }
    }

    /// <summary>
    /// 多栏节 w:cols@sep：在本节每页的栏间距中线绘制贯通正文高度的竖向分隔线。
    /// </summary>
    private void DrawColumnSeparators(SectionModel section, int firstIndex, int lastIndex)
    {
        if (!section.ColumnSeparator) return;
        var columns = ComputeColumns(section);
        if (columns.Count < 2) return;

        double topY = section.MarginTop;
        double bottomY = section.PageHeight - section.MarginBottom;
        for (int p = firstIndex; p <= lastIndex; p++)
        {
            var page = _pages[p];
            for (int c = 0; c + 1 < columns.Count; c++)
            {
                double x = (columns[c].Left + columns[c].Width + columns[c + 1].Left) / 2;
                page.Commands.Add(new DrawLineCommand(x, page.Height - topY, x, page.Height - bottomY,
                    PdfColor.Black, 0.5));
            }
        }
    }

    private void RenderHeaderFooterRange(SectionModel section, int firstIndex, int lastIndex,
        int totalPages, bool firstPageOfSection)
    {
        var savedPages = _pages;
        var savedPageSectionIndex = _pageSectionIndex;
        var savedPageNumbers = _pageNumbers;
        var savedColumns = _columns;
        int savedColumnIndex = _columnIndex;
        int savedPageIndex = _currentPageIndex;
        int savedPageNumber = _currentPageNumber;
        string savedPageNumberFormat = _currentPageNumberFormat;
        int savedTotalPages = _knownTotalPages;
        bool savedSuppressNotes = _suppressNotes;
        bool savedSuppressWrap = _suppressWrap;
        try
        {
            _suppressNotes = true;
            // 页眉页脚不参与正文浮动对象的文字环绕
            _suppressWrap = true;
            // 页眉页脚始终按整页内容宽度排布，不继承节的栏数
            double headerFooterLeft = section.MarginLeft + section.Gutter;
            double headerFooterWidth = Math.Max(20, section.PageWidth - section.MarginLeft - section.MarginRight);
            _columns = new List<(double Left, double Width)> { (headerFooterLeft, headerFooterWidth) };
            _columnIndex = 0;
            for (int p = firstIndex; p <= lastIndex; p++)
            {
                int pageNo = _pageNumbers[p];
                bool isFirst = p == firstIndex && firstPageOfSection && section.DifferentFirstPage;
                bool isEven = _model.EvenAndOddHeaders && pageNo % 2 == 0;

                string? headerId = isFirst ? section.HeaderFirstId
                    : isEven ? section.HeaderEvenId ?? section.HeaderDefaultId
                    : section.HeaderDefaultId;
                string? footerId = isFirst ? section.FooterFirstId
                    : isEven ? section.FooterEvenId ?? section.FooterDefaultId
                    : section.FooterDefaultId;

                SetCurrentPage(pageNo, section.PageNumberFormat);
                _currentPageIndex = p;
                _knownTotalPages = totalPages;
                _pages = new List<PageBuilder> { savedPages[p] };

                double contentLeft = headerFooterLeft;
                double contentWidth = headerFooterWidth;
                // 页眉自页面上边距起按「页眉距顶端距离」定位；页脚整体贴底，底边距页面底端「页脚距离」
                // （w:pgMar@header/@footer，缺省 36pt），因此页脚需先量出内容总高再确定起点
                double headerTop = section.HeaderDistance;
                double footerBottomLimit = section.PageHeight - section.FooterDistance;

                if (headerId is not null && _model.HeaderFooters.TryGetValue(headerId, out var header))
                    RenderHeaderFooterBlocks(header.Blocks, contentLeft, contentWidth, headerTop, section);
                if (footerId is not null && _model.HeaderFooters.TryGetValue(footerId, out var footer))
                {
                    double footerHeight = MeasureNoteBlocksHeight(footer.Blocks, contentWidth);
                    double footerTop = Math.Max(0, footerBottomLimit - footerHeight);
                    RenderHeaderFooterBlocks(footer.Blocks, contentLeft, contentWidth, footerTop, section);
                }
            }
        }
        finally
        {
            _pages = savedPages;
            _pageSectionIndex = savedPageSectionIndex;
            _pageNumbers = savedPageNumbers;
            _columns = savedColumns;
            _columnIndex = savedColumnIndex;
            _currentPageNumber = savedPageNumber;
            _currentPageNumberFormat = savedPageNumberFormat;
            _currentPageIndex = savedPageIndex;
            _knownTotalPages = savedTotalPages;
            _suppressNotes = savedSuppressNotes;
            _suppressWrap = savedSuppressWrap;
        }
    }

    /// <summary>
    /// 顺序排布页眉或页脚内联／表格块：按正常段落、表格管线绘制，不分页也不启用行网格。
    /// 页眉页脚可含表格（如页眉信息表）与浮动文本框（如居中的页码框），二者都须完整处理。
    /// </summary>
    private double RenderHeaderFooterBlocks(IReadOnlyList<BlockNode> blocks, double left, double width,
        double topY, SectionModel section)
    {
        double bottom = section.PageHeight;
        double y = topY;
        foreach (var block in blocks)
        {
            switch (block)
            {
                case ParagraphNode paragraph:
                    y = LayoutParagraph(paragraph, left, width, y, bottom, section, allowPageBreak: false);
                    break;
                case TableNode table:
                    y = LayoutTable(table, left, width, y, bottom, section, allowPageBreak: false);
                    break;
            }
        }
        return y;
    }

    // ---------------- 脚注与尾注 ----------------

    /// <summary>
    /// 文档序预扫描全部块级与内联树，为每个脚注/尾注引用节点实例分配连续编号，
    /// 并记录尾注引用顺序（用于文末尾注页）。IR 只构造一次、两遍布局复用，因此编号稳定。
    /// </summary>
    private void AssignNoteNumbers()
    {
        _noteNumbers.Clear();
        _endnoteOrder.Clear();
        int footnote = _model.Notes.FootnoteStart;
        int endnote = _model.Notes.EndnoteStart;
        foreach (var section in _model.Sections)
            CollectNoteNumbers(section.Blocks, ref footnote, ref endnote);
    }

    private void CollectNoteNumbers(IReadOnlyList<BlockNode> blocks, ref int footnote, ref int endnote)
    {
        foreach (var block in blocks)
        {
            switch (block)
            {
                case ParagraphNode paragraph:
                    CollectInlineNumbers(paragraph.Inlines, ref footnote, ref endnote);
                    break;
                case TableNode table:
                    foreach (var row in table.Rows)
                        foreach (var cell in row.Cells)
                            CollectNoteNumbers(cell.Blocks, ref footnote, ref endnote);
                    break;
            }
        }
    }

    private void CollectInlineNumbers(IReadOnlyList<InlineNode> inlines, ref int footnote, ref int endnote)
    {
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case NoteReferenceNode reference:
                    int number = reference.IsEndnote ? endnote++ : footnote++;
                    _noteNumbers[reference] = number;
                    if (reference.IsEndnote)
                        _endnoteOrder.Add((reference.Id, number));
                    break;
                case HyperlinkNode hyperlink:
                    CollectInlineNumbers(hyperlink.Children, ref footnote, ref endnote);
                    break;
                case FieldNode field:
                    CollectInlineNumbers(field.CachedResult, ref footnote, ref endnote);
                    break;
                case TextBoxNode textBox:
                    CollectNoteNumbers(textBox.Blocks, ref footnote, ref endnote);
                    break;
            }
        }
    }

    /// <summary>
    /// 把脚注登记到当前页脚注区（幂等），并刷新该页为脚注区预留的总高度。
    /// 尾注不进入页底脚注区（由 RenderEndnotes 在文末单独成页），否则会被重复渲染。
    /// </summary>
    private void RegisterNote(NoteRefInfo info)
    {
        if (info.IsEndnote) return;
        var page = CurrentPage;
        if (page.Notes.Any(n => n.Id == info.Id)) return;
        var models = _model.Footnotes;
        if (!models.TryGetValue(info.Id, out var model) || model.IsSeparator || model.IsContinuationSeparator)
            return;
        page.Notes.Add(new PageNote(info.Id, info.IsEndnote, info.Number, model));
        page.NoteHeight = MeasureNoteAreaHeight(page.Notes, page.ContentWidth);
    }

    /// <summary>计算某一行新增脚注（排除当前页已登记的）将带来的脚注区高度增量。</summary>
    private double MeasureAddedNoteHeight(LayoutLine line)
    {
        if (line.Items.Count == 0) return 0;
        var page = CurrentPage;
        var additions = new List<PageNote>();
        foreach (var (_, piece) in line.Items)
        {
            if (piece.Note is null || piece.Note.IsEndnote) continue;
            var info = piece.Note;
            if (page.Notes.Any(n => n.Id == info.Id) || additions.Any(n => n.Id == info.Id))
                continue;
            if (!_model.Footnotes.TryGetValue(info.Id, out var model) || model.IsSeparator || model.IsContinuationSeparator)
                continue;
            additions.Add(new PageNote(info.Id, false, info.Number, model));
        }
        if (additions.Count == 0) return 0;
        var combined = new List<PageNote>(page.Notes.Count + additions.Count);
        combined.AddRange(page.Notes);
        combined.AddRange(additions);
        return MeasureNoteAreaHeight(combined, page.ContentWidth) - page.NoteHeight;
    }

    /// <summary>脚注区高度 = 分隔线上下留白 + 各条注的块级内容高度之和。</summary>
    private double MeasureNoteAreaHeight(IReadOnlyList<PageNote> notes, double contentWidth)
    {
        if (notes.Count == 0) return 0;
        return NoteSeparatorLead + NoteSeparatorGap + MeasureNoteContentHeight(notes, contentWidth);
    }

    private double MeasureNoteContentHeight(IReadOnlyList<PageNote> notes, double contentWidth)
    {
        bool savedSuppress = _suppressNotes;
        _suppressNotes = true; // 注内容通常不含嵌套脚注引用，测量时不触发引用告警/登记
        try
        {
            double total = 0;
            foreach (var note in notes)
            {
                int savedNumber = _currentNoteRenderNumber;
                _currentNoteRenderNumber = note.Number;
                total += MeasureNoteBlocksHeight(note.Model.Blocks, contentWidth);
                _currentNoteRenderNumber = savedNumber;
            }
            return total;
        }
        finally
        {
            _suppressNotes = savedSuppress;
        }
    }

    private double MeasureNoteBlocksHeight(IReadOnlyList<BlockNode> blocks, double contentWidth)
    {
        double total = 0;
        foreach (var block in blocks)
        {
            switch (block)
            {
                case ParagraphNode paragraph:
                    var resolved = _styles.ResolveParagraph(paragraph);
                    var pieces = ExpandInlines(paragraph.Inlines, resolved, null);
                    var lines = SplitLines(pieces, resolved,
                        Math.Max(20, contentWidth - resolved.LeftIndent - resolved.RightIndent));
                    total += resolved.SpaceBefore + resolved.SpaceAfter;
                    foreach (var line in lines)
                    {
                        total += resolved.LineSpacingExact
                            ? resolved.LineSpacing
                            : resolved.LineSpacingAtLeast
                                ? Math.Max(line.Height, resolved.LineSpacing)
                                : line.Height;
                    }
                    break;
                case TableNode table:
                    total += MeasureTableHeight(table, contentWidth) + 6; // LayoutTable 上下各留 2/4pt
                    break;
            }
        }
        return total;
    }

    /// <summary>在每页正文下方绘制脚注区：短分隔线 + 按引用顺序排列的各条脚注块级内容。</summary>
    private void RenderPageFootnotes()
    {
        var savedPages = _pages;
        int savedPageIndex = _currentPageIndex;
        int savedPageNumber = _currentPageNumber;
        string savedPageNumberFormat = _currentPageNumberFormat;
        bool savedSuppress = _suppressNotes;
        bool savedRendering = _renderingNotes;
        try
        {
            _suppressNotes = true;
            _renderingNotes = true;
            for (int p = 0; p < savedPages.Count; p++)
            {
                var page = savedPages[p];
                if (page.Notes.Count == 0) continue;
                var section = _model.Sections[_pageSectionIndex[p]];
                _pages = new List<PageBuilder> { page };
                _currentPageIndex = p;
                SetCurrentPage(_pageNumbers[p], PageNumberFormatForPage(p));

                double areaHeight = MeasureNoteAreaHeight(page.Notes, page.ContentWidth);
                double areaTop = page.ContentBottom - areaHeight;
                double sepTop = areaTop + NoteSeparatorLead;
                double sepWidth = Math.Min(144, page.ContentWidth * 0.35);
                page.Commands.Add(new DrawLineCommand(
                    page.ContentLeft, page.Height - sepTop,
                    page.ContentLeft + sepWidth, page.Height - sepTop,
                    PdfColor.Black, 0.5));

                double y = sepTop + NoteSeparatorGap;
                foreach (var note in page.Notes)
                {
                    _currentNoteRenderNumber = note.Number;
                    y = RenderNoteBlocks(note.Model.Blocks, page.ContentLeft, page.ContentWidth,
                        y, page.ContentBottom, section, allowPageBreak: false);
                }
            }
        }
        finally
        {
            _pages = savedPages;
            _currentPageIndex = savedPageIndex;
            _currentPageNumber = savedPageNumber;
            _currentPageNumberFormat = savedPageNumberFormat;
            _suppressNotes = savedSuppress;
            _renderingNotes = savedRendering;
            _currentNoteRenderNumber = 0;
        }
    }

    /// <summary>
    /// 文末尾注页：在最后一节之后另起新页，先画分隔线，再按引用顺序排列各条尾注内容；
    /// 内容超出页高时按正常分页换页，并为新追加的页补齐页眉页脚。
    /// </summary>
    private void RenderEndnotes(SectionModel lastSection)
    {
        bool savedSuppress = _suppressNotes;
        bool savedRendering = _renderingNotes;
        var savedColumns = _columns;
        int savedColumnIndex = _columnIndex;
        try
        {
            _suppressNotes = true;
            _renderingNotes = true;
            int sectionIndex = _model.Sections.Count - 1;
            int pageNumber = _pageNumbers.Count > 0 ? _pageNumbers[^1] + 1 : 1;
            int firstEndnotePage = _pages.Count;

            // 尾注页固定按整个内容区满宽排布，不继承最后一节的栏数（续页同样保持满宽）
            double contentLeft = lastSection.MarginLeft + lastSection.Gutter;
            double contentWidth = Math.Max(20, lastSection.PageWidth - lastSection.MarginLeft - lastSection.MarginRight);
            _columns = new List<(double Left, double Width)> { (contentLeft, contentWidth) };
            _columnIndex = 0;
            NewPage(lastSection, sectionIndex, pageNumber);

            double contentBottom = lastSection.PageHeight - lastSection.MarginBottom;
            double y = CurrentPage.ContentTop;
            double sepWidth = Math.Min(144, contentWidth * 0.35);
            CurrentPage.Commands.Add(new DrawLineCommand(
                contentLeft, CurrentPage.Height - y,
                contentLeft + sepWidth, CurrentPage.Height - y,
                PdfColor.Black, 0.5));
            y += NoteSeparatorGap + 2;

            foreach (var (id, number) in _endnoteOrder)
            {
                if (!_model.Endnotes.TryGetValue(id, out var note) ||
                    note.IsSeparator || note.IsContinuationSeparator) continue;
                _currentNoteRenderNumber = number;
                y = RenderNoteBlocks(note.Blocks, contentLeft, contentWidth, y, contentBottom,
                    lastSection, allowPageBreak: true);
                y += 4;
            }

            RenderHeaderFooterRange(lastSection, firstEndnotePage, _pages.Count - 1,
                _knownTotalPages > 0 ? _knownTotalPages : _pages.Count, firstPageOfSection: false);
        }
        finally
        {
            _columns = savedColumns;
            _columnIndex = savedColumnIndex;
            _suppressNotes = savedSuppress;
            _renderingNotes = savedRendering;
            _currentNoteRenderNumber = 0;
        }
    }

    private double RenderNoteBlocks(IReadOnlyList<BlockNode> blocks, double left, double width,
        double topY, double bottom, SectionModel section, bool allowPageBreak)
    {
        double y = topY;
        foreach (var block in blocks)
        {
            switch (block)
            {
                case ParagraphNode paragraph:
                    y = LayoutParagraph(paragraph, left, width, y, bottom, section, allowPageBreak);
                    break;
                case TableNode table:
                    y = LayoutTable(table, left, width, y, bottom, section, allowPageBreak);
                    break;
            }
        }
        return y;
    }

    /// <summary>
    /// 全部页面排完后统一把待定链接矩形转为 PDF 链接注释：
    /// 外部链接校验协议，内部链接解析书签所在页与纵向位置（缺目标时告警并跳过）。
    /// </summary>
    private void FinalizeAnnotations()
    {
        var resolved = new List<List<PdfLinkAnnotation>>(_pages.Count);
        foreach (var page in _pages)
        {
            var annotations = new List<PdfLinkAnnotation>();
            double pageHeight = page.Height;
            foreach (var link in page.Links)
            {
                if (link.Right - link.Left < 0.5) continue;
                double bottom = pageHeight - link.Bottom;
                double top = pageHeight - link.Top;
                if (link.Uri is not null)
                {
                    annotations.Add(new PdfLinkAnnotation(link.Left, bottom, link.Right, top, link.Uri, null));
                }
                else if (link.Anchor is not null)
                {
                    if (_bookmarks.TryGetValue(link.Anchor, out var dest))
                        annotations.Add(new PdfLinkAnnotation(
                            link.Left, bottom, link.Right, top, null,
                            new PdfDestination(dest.PageIndex, 0, dest.Top)));
                    else
                        _warnings.Add($"内部超链接指向的书签不存在：{link.Anchor}。");
                }
            }
            resolved.Add(annotations);
        }
        _pageAnnotations = resolved;
    }

    private sealed class PageBuilder
    {
        public double Width { get; }
        public double Height { get; }
        public double ContentLeft { get; }
        public double ContentWidth { get; }
        public double ContentBottom { get; }
        /// <summary>正文排布区上边界（节上边距与页眉底部之大者），由 NewPage 计算。</summary>
        public double ContentTop { get; set; } = 0;
        public List<DrawCommand> Commands { get; set; } = new();
        public List<PendingLink> Links { get; } = new();
        /// <summary>本页脚注区登记的注（按引用出现顺序）。</summary>
        public List<PageNote> Notes { get; } = new();
        /// <summary>本页脚注区当前预留高度（含分隔线留白），用于正文分页与行落点限制。</summary>
        public double NoteHeight { get; set; }
        /// <summary>本页已登记的浮动对象文字环绕避让区。</summary>
        public List<WrapZone> WrapZones { get; } = new();
        /// <summary>本页已登记的浮动对象（延迟到整页排版结束后按层序绘制）。</summary>
        public List<PendingFloat> Floats { get; } = new();

        public PageBuilder(double width, double height, double contentLeft, double contentWidth, double contentBottom)
        {
            Width = width;
            Height = height;
            ContentLeft = contentLeft;
            ContentWidth = contentWidth;
            ContentBottom = contentBottom;
        }
    }
}

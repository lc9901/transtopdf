using Transtopdf.Core;

namespace Transtopdf.Docx;

internal sealed class ResolvedRun
{
    /// <summary>西文字体家族名（ascii/hAnsi）。</summary>
    public string? AsciiFont { get; set; }
    /// <summary>东亚字体家族名（eastAsia）。</summary>
    public string? EastAsiaFont { get; set; }
    public double FontSize { get; set; } = 10.5;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }
    public bool Strike { get; set; }
    public bool Superscript { get; set; }
    public PdfColor Color { get; set; } = PdfColor.Black;
    public double CharacterSpacing { get; set; }

    public ResolvedRun Clone() => new()
    {
        AsciiFont = AsciiFont,
        EastAsiaFont = EastAsiaFont,
        FontSize = FontSize,
        Bold = Bold,
        Italic = Italic,
        Underline = Underline,
        Strike = Strike,
        Superscript = Superscript,
        Color = Color,
        CharacterSpacing = CharacterSpacing,
    };
}

internal sealed class ResolvedParagraph
{
    public ParagraphAlignment Alignment { get; set; }
    public double LeftIndent { get; set; }
    public double RightIndent { get; set; }
    public double FirstLineIndent { get; set; }
    public double SpaceBefore { get; set; }
    public double SpaceAfter { get; set; }
    /// <summary>段前/段后是否来自自动段距（beforeAutospacing/afterAutospacing）。</summary>
    public bool SpaceBeforeIsAuto { get; set; }
    public bool SpaceAfterIsAuto { get; set; }
    public double LineSpacing { get; set; } = 1.0;
    public bool LineSpacingExact { get; set; }
    public bool LineSpacingAtLeast { get; set; }
    /// <summary>大纲层级（0..8）；-1 表示正文，不进入 PDF 大纲。</summary>
    public int OutlineLevel { get; set; } = -1;
    public bool KeepNext { get; set; }
    public bool KeepLines { get; set; }
    public bool PageBreakBefore { get; set; }
    /// <summary>是否对齐文档行网格（w:snapToGrid，缺省 true；仅在节声明了行网格时生效）。</summary>
    public bool SnapToGrid { get; set; } = true;
    /// <summary>段落四边边框（w:pBdr）；null 表示无边框。</summary>
    public ParagraphBorder? BorderTop { get; set; }
    public ParagraphBorder? BorderBottom { get; set; }
    public ParagraphBorder? BorderLeft { get; set; }
    public ParagraphBorder? BorderRight { get; set; }
    public NumberingRef? Numbering { get; set; }
    public double DefaultTabStop { get; set; } = 36;
    public List<TabStopDef> TabStops { get; set; } = new();
    public ResolvedRun DefaultRun { get; set; } = new();
}

/// <summary>按「默认样式 → basedOn 链 → 段落样式 → 直接 pPr → 字符样式 → 直接 rPr」合并属性。</summary>
internal sealed class StyleResolver
{
    private readonly StyleSheet _styles;

    public StyleResolver(StyleSheet styles) => _styles = styles;

    public ResolvedParagraph ResolveParagraph(ParagraphNode paragraph)
    {
        var p = new ParagraphProperties
        {
            DefaultTabStop = paragraph.Properties.DefaultTabStop,
            Alignment = _styles.DefaultParagraph.Alignment,
            LeftIndent = _styles.DefaultParagraph.LeftIndent,
            RightIndent = _styles.DefaultParagraph.RightIndent,
            FirstLineIndent = _styles.DefaultParagraph.FirstLineIndent,
            SpaceBefore = _styles.DefaultParagraph.SpaceBefore,
            SpaceAfter = _styles.DefaultParagraph.SpaceAfter,
            LineSpacing = _styles.DefaultParagraph.LineSpacing,
            LineSpacingExact = _styles.DefaultParagraph.LineSpacingExact,
            LineSpacingAtLeast = _styles.DefaultParagraph.LineSpacingAtLeast,
            OutlineLevel = _styles.DefaultParagraph.OutlineLevel ?? -1,
            KeepNext = _styles.DefaultParagraph.KeepNext,
            KeepLines = _styles.DefaultParagraph.KeepLines,
            PageBreakBefore = _styles.DefaultParagraph.PageBreakBefore,
            KeepNextSet = _styles.DefaultParagraph.KeepNextSet,
            KeepLinesSet = _styles.DefaultParagraph.KeepLinesSet,
            PageBreakBeforeSet = _styles.DefaultParagraph.PageBreakBeforeSet,
            SnapToGrid = _styles.DefaultParagraph.SnapToGrid,
            BorderTop = _styles.DefaultParagraph.BorderTop,
            BorderBottom = _styles.DefaultParagraph.BorderBottom,
            BorderLeft = _styles.DefaultParagraph.BorderLeft,
            BorderRight = _styles.DefaultParagraph.BorderRight,
            TabStops = new List<TabStopDef>(_styles.DefaultParagraph.TabStops),
        };

        string? styleId = paragraph.Properties.StyleId ?? _styles.DefaultParagraphStyleId;
        var defaultRun = new ResolvedRun();
        MergeRun(defaultRun, _styles.DefaultRun);
        var chain = CollectParagraphChain(styleId);
        foreach (var def in chain)
        {
            MergeParagraph(p, def.Paragraph);
            MergeRun(defaultRun, def.Run);
        }
        MergeParagraph(p, paragraph.Properties);

        // 段距（pt）：beforeAutospacing/afterAutospacing 为真时取自动段距（WPS 实测 12pt 正文为 7pt，
        // 即 7/12 em）；否则 beforeLines/afterLines > 0（百分之一行，1 行 = 1.2em）
        // 优先于 before/after 的 twips 值。
        // beforeLines=0 视为「未以行指定」（中文 Word 仅写 before/after 时也会同时写 *Lines="0"），回落 before/after。
        double singleLineHeight = defaultRun.FontSize * 1.2;
        double autoSpacing = defaultRun.FontSize * (7.0 / 12.0);
        bool spaceBeforeIsAuto = p.SpaceBeforeAuto == true;
        bool spaceAfterIsAuto = p.SpaceAfterAuto == true;
        double spaceBefore = spaceBeforeIsAuto
            ? autoSpacing
            : p.SpaceBeforeLines is > 0
                ? p.SpaceBeforeLines.Value / 100.0 * singleLineHeight
                : p.SpaceBefore;
        double spaceAfter = spaceAfterIsAuto
            ? autoSpacing
            : p.SpaceAfterLines is > 0
                ? p.SpaceAfterLines.Value / 100.0 * singleLineHeight
                : p.SpaceAfter;

        return new ResolvedParagraph
        {
            Alignment = p.Alignment,
            LeftIndent = p.LeftIndent,
            RightIndent = p.RightIndent,
            FirstLineIndent = p.FirstLineIndent,
            SpaceBefore = spaceBefore,
            SpaceAfter = spaceAfter,
            SpaceBeforeIsAuto = spaceBeforeIsAuto,
            SpaceAfterIsAuto = spaceAfterIsAuto,
            LineSpacing = p.LineSpacing > 0 ? p.LineSpacing : 1.0,
            LineSpacingExact = p.LineSpacingExact,
            LineSpacingAtLeast = p.LineSpacingAtLeast,
            OutlineLevel = p.OutlineLevel ?? -1,
            KeepNext = p.KeepNext,
            KeepLines = p.KeepLines,
            PageBreakBefore = p.PageBreakBefore,
            SnapToGrid = p.SnapToGrid ?? true,
            BorderTop = p.BorderTop,
            BorderBottom = p.BorderBottom,
            BorderLeft = p.BorderLeft,
            BorderRight = p.BorderRight,
            Numbering = p.Numbering,
            DefaultTabStop = p.DefaultTabStop > 0 ? p.DefaultTabStop : 36,
            TabStops = p.TabStops,
            DefaultRun = defaultRun,
        };
    }

    public ResolvedRun ResolveRun(RunProperties? direct, ResolvedParagraph paragraph)
    {
        var run = paragraph.DefaultRun.Clone();
        if (direct is null) return run;

        if (!string.IsNullOrEmpty(direct.StyleId))
        {
            foreach (var def in CollectCharacterChain(direct.StyleId))
                MergeRun(run, def.Run);
        }
        MergeRun(run, direct);
        return run;
    }

    private List<ParagraphStyleDef> CollectParagraphChain(string? styleId)
    {
        var chain = new List<ParagraphStyleDef>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string? current = styleId;
        while (!string.IsNullOrEmpty(current) && visited.Add(current) &&
               _styles.ParagraphStyles.TryGetValue(current, out var def))
        {
            chain.Add(def);
            current = def.BasedOn;
        }
        chain.Reverse();
        return chain;
    }

    private List<CharacterStyleDef> CollectCharacterChain(string? styleId)
    {
        var chain = new List<CharacterStyleDef>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string? current = styleId;
        while (!string.IsNullOrEmpty(current) && visited.Add(current) &&
               _styles.CharacterStyles.TryGetValue(current, out var def))
        {
            chain.Add(def);
            current = def.BasedOn;
        }
        chain.Reverse();
        return chain;
    }

    private static void MergeParagraph(ParagraphProperties target, ParagraphProperties delta)
    {
        if (delta.StyleId is not null) target.StyleId = delta.StyleId;
        if (delta.AlignmentSet)
        {
            target.Alignment = delta.Alignment;
            target.AlignmentSet = true;
        }
        if (delta.LeftIndent != 0) target.LeftIndent = delta.LeftIndent;
        if (delta.RightIndent != 0) target.RightIndent = delta.RightIndent;
        if (delta.FirstLineIndent != 0) target.FirstLineIndent = delta.FirstLineIndent;
        if (delta.SpaceBeforeSet || delta.SpaceBefore != 0)
        {
            target.SpaceBefore = delta.SpaceBefore;
            target.SpaceBeforeSet = target.SpaceBeforeSet || delta.SpaceBeforeSet;
        }
        if (delta.SpaceAfterSet || delta.SpaceAfter != 0)
        {
            target.SpaceAfter = delta.SpaceAfter;
            target.SpaceAfterSet = target.SpaceAfterSet || delta.SpaceAfterSet;
        }
        if (delta.SpaceBeforeAuto.HasValue) target.SpaceBeforeAuto = delta.SpaceBeforeAuto;
        if (delta.SpaceAfterAuto.HasValue) target.SpaceAfterAuto = delta.SpaceAfterAuto;
        if (delta.SpaceBeforeLines.HasValue) target.SpaceBeforeLines = delta.SpaceBeforeLines;
        if (delta.SpaceAfterLines.HasValue) target.SpaceAfterLines = delta.SpaceAfterLines;
        if (delta.LineSpacingSet || delta.LineSpacing != 1.0 || delta.LineSpacingExact || delta.LineSpacingAtLeast)
        {
            target.LineSpacing = delta.LineSpacing;
            target.LineSpacingExact = delta.LineSpacingExact;
            target.LineSpacingAtLeast = delta.LineSpacingAtLeast;
            target.LineSpacingSet = delta.LineSpacingSet;
        }
        if (delta.OutlineLevel.HasValue) target.OutlineLevel = delta.OutlineLevel.Value;
        // 显式声明（含 w:val="0"）覆盖样式继承；未声明时仅在值为 true 时置真（兼容测试直接构造的增量）
        if (delta.KeepNextSet)
        {
            target.KeepNext = delta.KeepNext;
            target.KeepNextSet = true;
        }
        else if (delta.KeepNext)
        {
            target.KeepNext = true;
        }
        if (delta.KeepLinesSet)
        {
            target.KeepLines = delta.KeepLines;
            target.KeepLinesSet = true;
        }
        else if (delta.KeepLines)
        {
            target.KeepLines = true;
        }
        if (delta.PageBreakBeforeSet)
        {
            target.PageBreakBefore = delta.PageBreakBefore;
            target.PageBreakBeforeSet = true;
        }
        else if (delta.PageBreakBefore)
        {
            target.PageBreakBefore = true;
        }
        if (delta.SnapToGrid.HasValue) target.SnapToGrid = delta.SnapToGrid;
        if (delta.BorderTop is not null) target.BorderTop = delta.BorderTop;
        if (delta.BorderBottom is not null) target.BorderBottom = delta.BorderBottom;
        if (delta.BorderLeft is not null) target.BorderLeft = delta.BorderLeft;
        if (delta.BorderRight is not null) target.BorderRight = delta.BorderRight;
        if (delta.Numbering is not null) target.Numbering = delta.Numbering;
        if (delta.TabStops.Count > 0) target.TabStops = new List<TabStopDef>(delta.TabStops);
    }

    private static void MergeRun(ResolvedRun target, RunProperties delta)
    {
        if (!string.IsNullOrWhiteSpace(delta.AsciiFont)) target.AsciiFont = delta.AsciiFont;
        if (!string.IsNullOrWhiteSpace(delta.EastAsiaFont)) target.EastAsiaFont = delta.EastAsiaFont;
        if (delta.FontSize.HasValue && delta.FontSize.Value > 0) target.FontSize = delta.FontSize.Value;
        if (delta.BoldSet) target.Bold = delta.Bold;
        if (delta.ItalicSet) target.Italic = delta.Italic;
        if (delta.Underline) target.Underline = true;
        if (delta.Strike) target.Strike = true;
        if (delta.Superscript) target.Superscript = true;
        if (delta.Color.HasValue) target.Color = delta.Color.Value;
        if (delta.CharacterSpacing != 0) target.CharacterSpacing = delta.CharacterSpacing;
    }
}

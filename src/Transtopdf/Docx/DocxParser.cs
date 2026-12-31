using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Transtopdf.Core;

namespace Transtopdf.Docx;

/// <summary>
/// OOXML 包解析入口：先做 ZIP 安全校验，再借助 OpenXmlPart 关系读取各 part，
/// 产出与几何无关的文档 IR。
/// </summary>
internal static partial class DocxParser
{
    internal static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    internal static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    internal static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    internal static readonly XNamespace PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    internal static readonly XNamespace WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    internal static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    public static DocumentModel Parse(Stream docx, ConversionOptions options)
    {
        if (docx is null) throw new ArgumentNullException(nameof(docx));
        if (options is null) throw new ArgumentNullException(nameof(options));

        byte[] packageBytes = ReadBounded(docx, options);
        ValidateZip(packageBytes, options);

        using var ms = new MemoryStream(packageBytes, writable: false);
        using var package = WordprocessingDocument.Open(ms, false);
        var mainPart = package.MainDocumentPart
            ?? throw new ConversionException("DOCX 缺少主文档部件 word/document.xml。");

        var theme = ParseTheme(LoadPart(mainPart.ThemePart
            ?? mainPart.GetPartsOfType<ThemePart>().FirstOrDefault()));
        var styles = ParseStyles(LoadPart(mainPart.StyleDefinitionsPart
            ?? mainPart.GetPartsOfType<StyleDefinitionsPart>().FirstOrDefault()), theme);
        var numbering = ParseNumbering(LoadPart(mainPart.NumberingDefinitionsPart
            ?? mainPart.GetPartsOfType<NumberingDefinitionsPart>().FirstOrDefault()));
        var settings = LoadPart(mainPart.DocumentSettingsPart
            ?? mainPart.GetPartsOfType<DocumentSettingsPart>().FirstOrDefault());
        // XDocument.Element(name) 只匹配根元素文档节点，读取 settings 子元素必须经 Root
        var settingsRoot = settings?.Root;
        bool evenAndOdd = ReadOnOff(settingsRoot?.Element(W + "evenAndOddHeaders"));
        double defaultTabStop = TwipsToPt(Attr(settingsRoot?.Element(W + "defaultTabStop"), "val") ?? "720");

        var noteSettings = ParseNoteSettings(settings);
        var footnotes = ParseNotes(
            mainPart.FootnotesPart ?? mainPart.GetPartsOfType<FootnotesPart>().FirstOrDefault(),
            isEndnote: false, defaultTabStop, options);
        var endnotes = ParseNotes(
            mainPart.EndnotesPart ?? mainPart.GetPartsOfType<EndnotesPart>().FirstOrDefault(),
            isEndnote: true, defaultTabStop, options);

        var mainContext = CreateParseContext(mainPart, defaultTabStop, options, theme);
        var headerFooters = new Dictionary<string, HeaderFooterModel>(StringComparer.Ordinal);
        foreach (var part in mainPart.HeaderParts)
            headerFooters[mainPart.GetIdOfPart(part)] = new HeaderFooterModel
            {
                Blocks = ParseBlocks(LoadPart(part)?.Root ?? throw new ConversionException("页眉部件为空。"),
                    CreateParseContext(part, defaultTabStop, options, theme))
            };
        foreach (var part in mainPart.FooterParts)
            headerFooters[mainPart.GetIdOfPart(part)] = new HeaderFooterModel
            {
                Blocks = ParseBlocks(LoadPart(part)?.Root ?? throw new ConversionException("页脚部件为空。"),
                    CreateParseContext(part, defaultTabStop, options, theme))
            };

        var fontAliases = ParseFontAliases(mainPart.FontTablePart
            ?? mainPart.GetPartsOfType<FontTablePart>().FirstOrDefault());

        var documentRoot = LoadPart(mainPart)?.Root
            ?? throw new ConversionException("主文档部件为空。");
        var body = documentRoot.Element(W + "body")
            ?? throw new ConversionException("DOCX 缺少 w:body 元素。");

        var sections = ParseBodySections(body, mainContext);
        return new DocumentModel
        {
            Sections = sections,
            Styles = styles,
            Numbering = numbering,
            HeaderFooters = headerFooters,
            FontAliases = fontAliases,
            Footnotes = footnotes,
            Endnotes = endnotes,
            Notes = noteSettings,
            EvenAndOddHeaders = evenAndOdd,
            DefaultTabStop = defaultTabStop,
        };
    }

    /// <summary>读取 settings.xml 的 footnotePr / endnotePr：编号格式、起始值与重启规则。</summary>
    private static NoteSettings ParseNoteSettings(XDocument? settings)
    {
        var result = new NoteSettings();
        var root = settings?.Root;
        if (root is null) return result;

        static void Apply(XElement? pr, bool isEndnote, NoteSettings target)
        {
            if (pr is null) return;
            string? fmt = Attr(pr.Element(W + "numFmt"), "val");
            string? restart = Attr(pr.Element(W + "numRestart"), "val");
            int? start = int.TryParse(Attr(pr.Element(W + "numStart"), "val"),
                NumberStyles.Integer, Inv, out int s) ? s : null;
            if (isEndnote)
            {
                if (!string.IsNullOrWhiteSpace(fmt)) target.EndnoteNumberFormat = fmt;
                if (!string.IsNullOrWhiteSpace(restart)) target.EndnoteRestart = restart;
                if (start.HasValue) target.EndnoteStart = Math.Max(0, start.Value);
            }
            else
            {
                if (!string.IsNullOrWhiteSpace(fmt)) target.FootnoteNumberFormat = fmt;
                if (!string.IsNullOrWhiteSpace(restart)) target.FootnoteRestart = restart;
                if (start.HasValue) target.FootnoteStart = Math.Max(0, start.Value);
            }
        }

        Apply(root.Element(W + "footnotePr"), isEndnote: false, result);
        Apply(root.Element(W + "endnotePr"), isEndnote: true, result);
        return result;
    }

    /// <summary>
    /// 解析 footnotes.xml / endnotes.xml：按 w:id 建立注字典，内部块级流复用主解析逻辑，
    /// 图片与超链接关系使用注部件自身的 ParseContext。编号为 -1/0 的 separator 与
    /// continuationSeparator 保留标记但由布局阶段统一绘制分隔线。
    /// </summary>
    private static Dictionary<int, NoteModel> ParseNotes(
        OpenXmlPart? part, bool isEndnote, double defaultTabStop, ConversionOptions options)
    {
        var result = new Dictionary<int, NoteModel>();
        if (part is null) return result;
        var root = LoadPart(part)?.Root;
        if (root is null) return result;

        var ctx = CreateParseContext(part, defaultTabStop, options);
        string elementName = isEndnote ? "endnote" : "footnote";
        foreach (var element in root.Elements(W + elementName))
        {
            if (!int.TryParse(Attr(element, "id"), NumberStyles.Integer, Inv, out int id)) continue;
            string type = Attr(element, "type") ?? "";
            result[id] = new NoteModel
            {
                Id = id,
                IsEndnote = isEndnote,
                IsSeparator = type == "separator",
                IsContinuationSeparator = type == "continuationSeparator",
                Blocks = ParseBlocks(element, ctx),
            };
        }
        return result;
    }

    private static byte[] ReadBounded(Stream input, ConversionOptions options)
        => ReadBounded(input, Math.Max(1024, options.MaxTotalUncompressedBytes));

    private static byte[] ReadBounded(Stream input, long maxBytes)
    {
        using var ms = new MemoryStream();
        byte[] buffer = new byte[81920];
        long total = 0;
        int read;
        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
        {
            total += read;
            if (total > maxBytes)
                throw new ConversionException("DOCX 内容超过允许的最大体积上限。");
            ms.Write(buffer, 0, read);
        }
        return ms.ToArray();
    }

    /// <summary>按当前 part 的 rId 关系解析内嵌图片字节；不支持的格式返回 null。</summary>
    private static Func<string, PdfImageSource?> CreateImageResolver(OpenXmlPart part, ConversionOptions options)
    {
        var cache = new Dictionary<string, PdfImageSource?>(StringComparer.Ordinal);
        long maxBytes = Math.Max(1024, Math.Min(options.MaxUncompressedEntryBytes, options.MaxTotalUncompressedBytes));

        return rId =>
        {
            if (string.IsNullOrEmpty(rId)) return null;
            if (cache.TryGetValue(rId, out var cached)) return cached;

            PdfImageSource? result = null;
            var pair = part.Parts.FirstOrDefault(x => x.RelationshipId == rId);
            if (pair.OpenXmlPart is ImagePart imagePart)
            {
                try
                {
                    using var stream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
                    result = PdfImageSource.TryCreate(ReadBounded(stream, maxBytes));
                }
                catch (ConversionException) { throw; }
                catch (Exception ex)
                {
                    throw new ConversionException("读取文档插图失败。", ex);
                }
            }
            cache[rId] = result;
            return result;
        };
    }

    private static void ValidateZip(byte[] data, ConversionOptions options)
    {
        try
        {
            using var archive = new ZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
            if (archive.Entries.Count > options.MaxZipEntries)
                throw new ConversionException("DOCX ZIP 条目数超过安全上限。");

            long totalUncompressed = 0;
            foreach (var entry in archive.Entries)
            {
                string name = entry.FullName.Replace('\\', '/');
                if (name.StartsWith("/", StringComparison.Ordinal) ||
                    name.Contains("..", StringComparison.Ordinal) ||
                    name.Contains(":"))
                    throw new ConversionException("DOCX ZIP 包含非法条目路径。");
                if (entry.Length > options.MaxUncompressedEntryBytes)
                    throw new ConversionException("DOCX ZIP 单条目解压大小超过安全上限。");
                totalUncompressed += entry.Length;
                if (totalUncompressed > options.MaxTotalUncompressedBytes)
                    throw new ConversionException("DOCX ZIP 总解压大小超过安全上限。");
            }
        }
        catch (InvalidDataException ex)
        {
            throw new ConversionException("DOCX 不是有效的 ZIP/OOXML 包。", ex);
        }
    }

    private static XDocument? LoadPart(OpenXmlPart? part)
    {
        if (part is null) return null;
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = 50_000_000,
        };
        using var reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader);
    }

    /// <summary>
    /// 为单个 part 建立解析上下文：图片按该 part 的 rId 关系解析，
    /// 超链接按该 part 的 HyperlinkRelationship 解析并做协议白名单校验。
    /// </summary>
    private static ParseContext CreateParseContext(OpenXmlPart part, double defaultTabStop,
        ConversionOptions options, ThemeFonts? theme = null)
    {
        var imageResolver = CreateImageResolver(part, options);
        var linkCache = new Dictionary<string, string?>(StringComparer.Ordinal);

        string? ResolveHyperlink(string rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            if (linkCache.TryGetValue(rId, out string? cached)) return cached;
            string? result = null;
            try
            {
                foreach (var rel in part.HyperlinkRelationships)
                {
                    if (rel.Id != rId) continue;
                    if (rel.IsExternal && LinkUriPolicy.TryNormalize(rel.Uri.OriginalString, out string normalized))
                        result = normalized;
                    break;
                }
            }
            catch (Exception ex) when (ex is UriFormatException or InvalidOperationException)
            {
                result = null; // 损坏的外部关系按无链接处理，不影响正文渲染
            }
            linkCache[rId] = result;
            return result;
        }

        return new ParseContext
        {
            DefaultTabStop = defaultTabStop,
            ResolveImage = imageResolver,
            ResolveHyperlink = ResolveHyperlink,
            Theme = theme,
        };
    }

    private static List<SectionModel> ParseBodySections(XElement body, ParseContext ctx)
    {
        var sections = new List<SectionModel>();
        var current = new SectionModel();

        foreach (var child in body.Elements())
        {
            if (child.Name == W + "p")
            {
                current.Blocks.Add(ParseParagraph(child, ctx));
                var sectPr = child.Element(W + "pPr")?.Element(W + "sectPr");
                if (sectPr is not null)
                {
                    ApplySection(current, sectPr);
                    sections.Add(current);
                    current = new SectionModel();
                }
            }
            else if (child.Name == W + "tbl")
            {
                current.Blocks.Add(ParseTable(child, ctx));
            }
            else if (child.Name == W + "sdt")
            {
                var content = child.Element(W + "sdtContent");
                if (content is not null)
                {
                    foreach (var block in ParseBlocks(content, ctx))
                        current.Blocks.Add(block);
                }
            }
            else if (child.Name == W + "sectPr")
            {
                ApplySection(current, child);
                sections.Add(current);
                current = new SectionModel();
            }
        }

        if (current.Blocks.Count > 0)
            sections.Add(current);
        if (sections.Count == 0)
            sections.Add(new SectionModel());

        // OOXML：节未声明某类型 header/footerReference 表示「链接到前一节」，需逐类型继承；
        // 显式声明（哪怕指向空部件）表示断开链接，不得覆盖。
        for (int i = 1; i < sections.Count; i++)
        {
            var prev = sections[i - 1];
            var cur = sections[i];
            cur.HeaderDefaultId ??= prev.HeaderDefaultId;
            cur.HeaderFirstId ??= prev.HeaderFirstId;
            cur.HeaderEvenId ??= prev.HeaderEvenId;
            cur.FooterDefaultId ??= prev.FooterDefaultId;
            cur.FooterFirstId ??= prev.FooterFirstId;
            cur.FooterEvenId ??= prev.FooterEvenId;
        }
        return sections;
    }

    /// <summary>
    /// 解析 word/fontTable.xml 的 w:altName（如「华文仿宋」声明替代名「仿宋」），
    /// 供 FontResolver 在本机缺失原字体时按源文档声明的替代字体就近回退。
    /// </summary>
    private static Dictionary<string, string> ParseFontAliases(OpenXmlPart? part)
    {
        var aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var root = LoadPart(part)?.Root;
        if (root is null) return aliases;
        foreach (var font in root.Elements(W + "font"))
        {
            string? name = Attr(font, "name");
            string? alt = Attr(font.Element(W + "altName"), "val");
            if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(alt)) continue;
            string key = name.Trim().Replace(" ", "", StringComparison.Ordinal);
            string value = alt.Trim().Replace(" ", "", StringComparison.Ordinal);
            if (key.Length > 0 && value.Length > 0 &&
                !string.Equals(key, value, StringComparison.OrdinalIgnoreCase))
                aliases[key] = value;
        }
        return aliases;
    }

    private static void ApplySection(SectionModel section, XElement sectPr)
    {
        var pgSz = sectPr.Element(W + "pgSz");
        if (pgSz is not null)
        {
            double w = TwipsToPt(Attr(pgSz, "w") ?? "11906");
            double h = TwipsToPt(Attr(pgSz, "h") ?? "16838");
            if (string.Equals(Attr(pgSz, "orient"), "landscape", StringComparison.OrdinalIgnoreCase))
            {
                section.PageWidth = Math.Max(w, h);
                section.PageHeight = Math.Min(w, h);
            }
            else
            {
                section.PageWidth = w;
                section.PageHeight = h;
            }
        }

        var pgMar = sectPr.Element(W + "pgMar");
        if (pgMar is not null)
        {
            section.MarginTop = TwipsToPt(Attr(pgMar, "top") ?? "1440");
            section.MarginBottom = TwipsToPt(Attr(pgMar, "bottom") ?? "1440");
            section.MarginLeft = TwipsToPt(Attr(pgMar, "left") ?? "1440");
            section.MarginRight = TwipsToPt(Attr(pgMar, "right") ?? "1440");
            section.Gutter = TwipsToPt(Attr(pgMar, "gutter") ?? "0");
            // 页眉/页脚距页面边界的距离（缺省各 720 twips = 36pt）
            if (Attr(pgMar, "header") is { } headerDist)
                section.HeaderDistance = TwipsToPt(headerDist);
            if (Attr(pgMar, "footer") is { } footerDist)
                section.FooterDistance = TwipsToPt(footerDist);
        }

        if (sectPr.Element(W + "cols") is { } cols)
            ApplyColumns(section, cols);

        if (sectPr.Element(W + "docGrid") is { } docGrid)
        {
            string? gridType = Attr(docGrid, "type");
            if (!string.IsNullOrWhiteSpace(gridType))
                section.DocGridType = gridType.Trim();
            if (Attr(docGrid, "linePitch") is { } pitch &&
                double.TryParse(pitch, NumberStyles.Float, Inv, out double pitchTwips) && pitchTwips > 0)
                section.DocGridLinePitch = pitchTwips / 20.0;
            if (Attr(docGrid, "charSpace") is { } charSpace &&
                double.TryParse(charSpace, NumberStyles.Float, Inv, out double charTwips))
                section.DocGridCharSpace = charTwips / 20.0;
        }

        section.DifferentFirstPage = ReadOnOff(sectPr.Element(W + "titlePg"));
        var pgNum = sectPr.Element(W + "pgNumType");
        if (pgNum is not null)
        {
            string? fmt = Attr(pgNum, "fmt");
            if (!string.IsNullOrWhiteSpace(fmt))
                section.PageNumberFormat = fmt.Trim();
            if (int.TryParse(Attr(pgNum, "start"), NumberStyles.Integer, Inv, out int start))
                section.PageNumberStart = start;
        }

        foreach (var reference in sectPr.Elements(W + "headerReference"))
        {
            string id = Attr(reference, R + "id") ?? "";
            if (id.Length == 0) continue;
            switch (Attr(reference, "type") ?? "default")
            {
                case "first": section.HeaderFirstId = id; break;
                case "even": section.HeaderEvenId = id; break;
                default: section.HeaderDefaultId = id; break;
            }
        }
        foreach (var reference in sectPr.Elements(W + "footerReference"))
        {
            string id = Attr(reference, R + "id") ?? "";
            if (id.Length == 0) continue;
            switch (Attr(reference, "type") ?? "default")
            {
                case "first": section.FooterFirstId = id; break;
                case "even": section.FooterEvenId = id; break;
                default: section.FooterDefaultId = id; break;
            }
        }
    }

    /// <summary>栏数安全上限（Word 允许最多 45 栏），防止异常输入导致极窄分栏。</summary>
    private const int MaxColumnCount = 45;

    /// <summary>
    /// 解析 w:cols：栏数、栏间距、是否等宽、竖向分隔线与 w:col 显式栏宽。
    /// 属性缺省时 num 取 w:col 数量（无子元素则 1），space 默认 720 twips（36pt）。
    /// </summary>
    private static void ApplyColumns(SectionModel section, XElement cols)
    {
        int count = int.TryParse(Attr(cols, "num"), NumberStyles.Integer, Inv, out int num) ? num : 0;
        if (Attr(cols, "space") is { } space && double.TryParse(space, NumberStyles.Float, Inv, out double spaceTwips))
            section.ColumnSpacing = Math.Max(0, spaceTwips / 20.0);
        string? equal = Attr(cols, "equalWidth");
        section.EqualColumns = equal is null || (equal != "0" && equal != "false");
        string? sep = Attr(cols, "sep");
        section.ColumnSeparator = sep == "1" || sep == "true" || sep == "on";

        section.ExplicitColumnWidths.Clear();
        foreach (var col in cols.Elements(W + "col"))
        {
            if (double.TryParse(Attr(col, "w"), NumberStyles.Float, Inv, out double widthTwips) && widthTwips > 0)
                section.ExplicitColumnWidths.Add(widthTwips / 20.0);
        }

        if (count <= 0)
            count = section.ExplicitColumnWidths.Count > 0 ? section.ExplicitColumnWidths.Count : 1;
        section.ColumnCount = Math.Clamp(count, 1, MaxColumnCount);
    }

    /// <summary>
    /// 解析主题字体部件 word/theme/theme1.xml 的 a:fontScheme（majorFont / minorFont）。
    /// 多数 Office 主题的 a:ea 为空，此时按 script="Hans"（简中）→ Hant → Jpan → Hang 取东亚字体；
    /// 主题缺失或结构不完整返回 null，调用方回退到显式字体与默认字体链。
    /// </summary>
    private static ThemeFonts? ParseTheme(XDocument? doc)
    {
        var fontScheme = doc?.Root?.Element(A + "themeElements")?.Element(A + "fontScheme");
        if (fontScheme is null) return null;

        static (string? Latin, string? EastAsian) ReadEntry(XElement? entry)
        {
            if (entry is null) return (null, null);
            string? latin = NormalizeTypeface(Attr(entry.Element(A + "latin"), "typeface"));
            string? eastAsian = NormalizeTypeface(Attr(entry.Element(A + "ea"), "typeface"));
            if (eastAsian is null)
            {
                foreach (string script in new[] { "Hans", "Hant", "Jpan", "Hang" })
                {
                    var font = entry.Elements(A + "font").FirstOrDefault(e =>
                        string.Equals(Attr(e, "script"), script, StringComparison.OrdinalIgnoreCase));
                    eastAsian = NormalizeTypeface(Attr(font, "typeface"));
                    if (eastAsian is not null) break;
                }
            }
            return (latin, eastAsian);
        }

        static string? NormalizeTypeface(string? face)
            => string.IsNullOrWhiteSpace(face) ? null : face.Trim();

        var major = ReadEntry(fontScheme.Element(A + "majorFont"));
        var minor = ReadEntry(fontScheme.Element(A + "minorFont"));
        if (major.Latin is null && major.EastAsian is null && minor.Latin is null && minor.EastAsian is null)
            return null;
        return new ThemeFonts
        {
            MajorLatin = major.Latin,
            MajorEastAsian = major.EastAsian,
            MinorLatin = minor.Latin,
            MinorEastAsian = minor.EastAsian,
        };
    }

    private static StyleSheet ParseStyles(XDocument? doc, ThemeFonts? theme = null)
    {
        var sheet = new StyleSheet();
        var root = doc?.Root;
        if (root is null)
        {
            ApplyThemeDefaults(sheet, theme);
            return sheet;
        }

        var defaults = root.Element(W + "docDefaults");
        var pPrDefault = defaults?.Element(W + "pPrDefault")?.Element(W + "pPr");
        var rPrDefault = defaults?.Element(W + "rPrDefault")?.Element(W + "rPr");
        if (pPrDefault is not null) ApplyParagraphXml(sheet.DefaultParagraph, pPrDefault);
        if (rPrDefault is not null) ApplyRunXml(sheet.DefaultRun, rPrDefault, theme);

        foreach (var style in root.Elements(W + "style"))
        {
            string type = Attr(style, "type") ?? "";
            string id = Attr(style, "styleId") ?? "";
            if (id.Length == 0) continue;
            bool isDefault = Attr(style, "default") == "1" || Attr(style, "default") == "true";

            if (type == "paragraph")
            {
                var def = new ParagraphStyleDef
                {
                    BasedOn = Attr(style.Element(W + "basedOn"), "val"),
                };
                var pPr = style.Element(W + "pPr");
                if (pPr is not null) ApplyParagraphXml(def.Paragraph, pPr);
                var rPr = style.Element(W + "rPr");
                if (rPr is not null) ApplyRunXml(def.Run, rPr, theme);
                sheet.ParagraphStyles[id] = def;
                if (isDefault) sheet.DefaultParagraphStyleId = id;
            }
            else if (type == "character")
            {
                var def = new CharacterStyleDef
                {
                    BasedOn = Attr(style.Element(W + "basedOn"), "val"),
                };
                var rPr = style.Element(W + "rPr");
                if (rPr is not null) ApplyRunXml(def.Run, rPr, theme);
                sheet.CharacterStyles[id] = def;
                if (isDefault) sheet.DefaultCharacterStyleId = id;
            }
        }
        ApplyThemeDefaults(sheet, theme);
        return sheet;
    }

    /// <summary>docDefaults 未声明字体时，以主题次字体（正文默认）补齐，使未指定字体的文档按 Word 默认字形渲染。</summary>
    private static void ApplyThemeDefaults(StyleSheet sheet, ThemeFonts? theme)
    {
        if (theme is null) return;
        if (string.IsNullOrWhiteSpace(sheet.DefaultRun.AsciiFont))
            sheet.DefaultRun.AsciiFont = theme.MinorLatin;
        if (string.IsNullOrWhiteSpace(sheet.DefaultRun.EastAsiaFont))
            sheet.DefaultRun.EastAsiaFont = theme.MinorEastAsian;
    }

    private static NumberingModel ParseNumbering(XDocument? doc)
    {
        var model = new NumberingModel();
        var root = doc?.Root;
        if (root is null) return model;

        foreach (var abstractNum in root.Elements(W + "abstractNum"))
        {
            if (!int.TryParse(Attr(abstractNum, "abstractNumId"), NumberStyles.Integer, Inv, out int abstractId))
                continue;
            var levels = new Dictionary<int, NumberingLevelDef>();
            foreach (var lvl in abstractNum.Elements(W + "lvl"))
            {
                if (!int.TryParse(Attr(lvl, "ilvl"), NumberStyles.Integer, Inv, out int ilvl)) continue;
                var ind = lvl.Element(W + "pPr")?.Element(W + "ind");
                string? font = lvl.Element(W + "rPr")?.Element(W + "rFonts") is { } fonts
                    ? Attr(fonts, "eastAsia") ?? Attr(fonts, "ascii")
                    : null;
                levels[ilvl] = new NumberingLevelDef
                {
                    LevelIndex = ilvl,
                    NumberFormat = Attr(lvl.Element(W + "numFmt"), "val") ?? "decimal",
                    LevelText = Attr(lvl.Element(W + "lvlText"), "val") ?? "%1.",
                    LeftIndent = TwipsToPt(Attr(ind, "left") ?? "0"),
                    Hanging = TwipsToPt(Attr(ind, "hanging") ?? "0"),
                    FontFamily = font,
                };
            }
            model.AbstractNums[abstractId] = levels;
        }

        foreach (var num in root.Elements(W + "num"))
        {
            if (!int.TryParse(Attr(num, "numId"), NumberStyles.Integer, Inv, out int numId)) continue;
            if (!int.TryParse(Attr(num.Element(W + "abstractNumId"), "val"), NumberStyles.Integer, Inv, out int abstractId))
                continue;
            model.NumToAbstract[numId] = abstractId;
        }
        return model;
    }

    /// <summary>OOXML 属性通常带 w: 命名空间；同时兼容无命名空间调用与显式命名空间调用。</summary>
    internal static string? Attr(XElement? element, XName name)
    {
        if (element is null) return null;
        return element.Attribute(name)?.Value
            ?? (name.Namespace == XNamespace.None
                ? element.Attribute(W + name.LocalName)?.Value
                : null);
    }

    internal static double TwipsToPt(string? twips)
        => double.TryParse(twips, NumberStyles.Float, Inv, out double v) ? v / 20.0 : 0;

    internal static double HalfPointsToPt(string? halfPoints)
        => double.TryParse(halfPoints, NumberStyles.Float, Inv, out double v) ? v / 2.0 : 0;

    internal static PdfColor? ParseHexColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex) || hex.Length != 6) return null;
        if (!byte.TryParse(hex.AsSpan(0, 2), NumberStyles.HexNumber, Inv, out byte r)) return null;
        if (!byte.TryParse(hex.AsSpan(2, 2), NumberStyles.HexNumber, Inv, out byte g)) return null;
        if (!byte.TryParse(hex.AsSpan(4, 2), NumberStyles.HexNumber, Inv, out byte b)) return null;
        return new PdfColor(r, g, b);
    }

    /// <summary>OOXML 布尔属性（ST_OnOff）：1/true/on 为真，0/false/off 为假。</summary>
    private static bool IsOnOff(string value)
        => value.Trim().ToLowerInvariant() is "1" or "true" or "on";

    /// <summary>
    /// 读取 ST_OnOff 开关元素：元素缺失或 w:val 省略时为 true，w:val 为 0/false/off 时为 false。
    /// 不能仅凭元素存在判真——WPS 会显式写出 &lt;w:pageBreakBefore w:val="0"/&gt; 等，
    /// 误判会把普通段落当成强制分页（真实样本 手工测试文档_04.docx，39 个段落全部带 val="0"）。
    /// </summary>
    internal static bool ReadOnOff(XElement? element)
        => element is not null && (Attr(element, "val") is null || IsOnOff(Attr(element, "val")!));

    /// <summary>
    /// 解析单条段落边框（w:pBdr/top|bottom|left|right）：元素缺省返回 null；
    /// w:val 为 none/nil 时返回 Present=false（用于覆盖样式继承的边框）；
    /// w:sz 单位为 1/8 pt（缺省 0.5pt），w:space 为线到文字距离 pt（缺省 0），w:color 为 auto 或 6 位十六进制。
    /// </summary>
    private static ParagraphBorder? ParseParagraphBorder(XElement? element)
    {
        if (element is null) return null;
        string? val = Attr(element, "val");
        bool off = val is "none" or "nil";
        if (off) return new ParagraphBorder(false, PdfColor.Black, 0, 0);

        double width = 0.5;
        if (double.TryParse(Attr(element, "sz"), NumberStyles.Float, Inv, out double eighths) && eighths > 0)
            width = eighths / 8.0;
        double space = 0;
        if (double.TryParse(Attr(element, "space"), NumberStyles.Float, Inv, out double spaceValue))
            space = Math.Clamp(spaceValue, 0, 31);
        PdfColor color = ParseHexColor(Attr(element, "color")) ?? PdfColor.Black;
        return new ParagraphBorder(true, color, width, space);
    }

    internal static void ApplyParagraphXml(ParagraphProperties target, XElement pPr)
    {
        target.StyleId = Attr(pPr.Element(W + "pStyle"), "val") ?? target.StyleId;
        var jc = Attr(pPr.Element(W + "jc"), "val");
        if (jc is not null) target.AlignmentSet = true;
        target.Alignment = jc switch
        {
            "center" => ParagraphAlignment.Center,
            "right" or "end" => ParagraphAlignment.Right,
            "both" or "distribute" => ParagraphAlignment.Justify,
            _ => target.Alignment,
        };

        if (pPr.Element(W + "ind") is { } ind)
        {
            string? left = Attr(ind, "left") ?? Attr(ind, "start");
            string? right = Attr(ind, "right") ?? Attr(ind, "end");
            if (left is not null) target.LeftIndent = TwipsToPt(left);
            if (right is not null) target.RightIndent = TwipsToPt(right);
            if (Attr(ind, "firstLine") is { } fl) target.FirstLineIndent = TwipsToPt(fl);
            else if (Attr(ind, "hanging") is { } hang) target.FirstLineIndent = -TwipsToPt(hang);
        }

        if (pPr.Element(W + "spacing") is { } spacing)
        {
            if (Attr(spacing, "before") is { } before)
            {
                target.SpaceBefore = TwipsToPt(before);
                target.SpaceBeforeSet = true;
            }
            if (Attr(spacing, "after") is { } after)
            {
                target.SpaceAfter = TwipsToPt(after);
                target.SpaceAfterSet = true;
            }
            // 自动段距（HTML 粘贴段落 Normal (Web) 常见）与以行为单位的段距：
            // beforeAutospacing/afterAutospacing 为 0 时需显式覆盖样式继承来的自动段距，故保留 null/true/false 三态。
            if (Attr(spacing, "beforeAutospacing") is { } beforeAuto) target.SpaceBeforeAuto = IsOnOff(beforeAuto);
            if (Attr(spacing, "afterAutospacing") is { } afterAuto) target.SpaceAfterAuto = IsOnOff(afterAuto);
            if (Attr(spacing, "beforeLines") is { } beforeLines &&
                double.TryParse(beforeLines, NumberStyles.Float, Inv, out double beforeLineVal))
                target.SpaceBeforeLines = beforeLineVal;
            if (Attr(spacing, "afterLines") is { } afterLines &&
                double.TryParse(afterLines, NumberStyles.Float, Inv, out double afterLineVal))
                target.SpaceAfterLines = afterLineVal;
            string? line = Attr(spacing, "line");
            string? lineRule = Attr(spacing, "lineRule");
            if (line is not null && double.TryParse(line, NumberStyles.Float, Inv, out double lineVal))
            {
                target.LineSpacingSet = true;
                if (lineRule == "exact" || lineRule == "atLeast")
                {
                    target.LineSpacing = lineVal / 20.0;
                    target.LineSpacingExact = lineRule == "exact";
                    target.LineSpacingAtLeast = lineRule == "atLeast";
                }
                else
                {
                    target.LineSpacing = lineVal / 240.0;
                    target.LineSpacingExact = false;
                    target.LineSpacingAtLeast = false;
                }
            }
        }

        if (pPr.Element(W + "keepNext") is { } keepNextElement)
        {
            target.KeepNextSet = true;
            target.KeepNext = ReadOnOff(keepNextElement);
        }
        if (pPr.Element(W + "keepLines") is { } keepLinesElement)
        {
            target.KeepLinesSet = true;
            target.KeepLines = ReadOnOff(keepLinesElement);
        }
        if (pPr.Element(W + "pageBreakBefore") is { } pageBreakElement)
        {
            target.PageBreakBeforeSet = true;
            target.PageBreakBefore = ReadOnOff(pageBreakElement);
        }
        if (pPr.Element(W + "outlineLvl") is { } outlineLvl &&
            int.TryParse(Attr(outlineLvl, "val"), NumberStyles.Integer, Inv, out int outlineLevel) &&
            outlineLevel >= 0 && outlineLevel <= 9)
        {
            // OOXML 约定 9 为「正文级」，用于显式取消样式继承的标题大纲级别
            target.OutlineLevel = outlineLevel == 9 ? -1 : outlineLevel;
        }
        if (pPr.Element(W + "snapToGrid") is { } snapToGrid)
        {
            string? val = Attr(snapToGrid, "val");
            target.SnapToGrid = val is null || (val != "0" && val != "false" && val != "off");
        }

        // 段落边框（w:pBdr）：页眉横线、引用块竖线等常见形态；四边独立声明与覆盖
        if (pPr.Element(W + "pBdr") is { } pBdr)
        {
            target.BorderTop = ParseParagraphBorder(pBdr.Element(W + "top")) ?? target.BorderTop;
            target.BorderBottom = ParseParagraphBorder(pBdr.Element(W + "bottom")) ?? target.BorderBottom;
            target.BorderLeft = ParseParagraphBorder(pBdr.Element(W + "left")) ?? target.BorderLeft;
            target.BorderRight = ParseParagraphBorder(pBdr.Element(W + "right")) ?? target.BorderRight;
        }

        if (pPr.Element(W + "numPr") is { } numPr)
        {
            if (int.TryParse(Attr(numPr.Element(W + "numId"), "val"), NumberStyles.Integer, Inv, out int numId)
                && numId > 0)
            {
                int level = int.TryParse(Attr(numPr.Element(W + "ilvl"), "val"), NumberStyles.Integer, Inv, out int ilvl)
                    ? ilvl : 0;
                target.Numbering = new NumberingRef(numId, level);
            }
        }

        foreach (var tab in pPr.Elements(W + "tabs")?.Elements(W + "tab") ?? Enumerable.Empty<XElement>())
        {
            if (!double.TryParse(Attr(tab, "pos"), NumberStyles.Float, Inv, out double pos)) continue;
            string? rawVal = Attr(tab, "val");
            // clear/bar 不产生对齐目标（clear 用于取消样式继承的制表位，bar 仅画竖线），跳过
            if (rawVal is "clear" or "bar") continue;
            var alignment = rawVal switch
            {
                "right" or "end" => TabAlignment.Right,
                "center" => TabAlignment.Center,
                "decimal" => TabAlignment.Decimal,
                _ => TabAlignment.Left,
            };
            string leader = (Attr(tab, "leader") ?? "none").Trim().ToLowerInvariant();
            target.TabStops.Add(new TabStopDef(TwipsToPt(pos.ToString(Inv)), alignment, leader));
        }
        // 制表位按位置升序，查找「下一个制表位」时顺序扫描即可
        target.TabStops = target.TabStops.OrderBy(t => t.Position).ToList();
    }

    internal static void ApplyRunXml(RunProperties target, XElement rPr, ThemeFonts? theme = null)
    {
        target.StyleId = Attr(rPr.Element(W + "rStyle"), "val") ?? target.StyleId;
        if (rPr.Element(W + "rFonts") is { } fonts)
        {
            // 西文槽取 ascii → hAnsi → asciiTheme → hAnsiTheme，东亚槽取 eastAsia → eastAsiaTheme；
            // 两槽分离保存，排版时按字符脚本分别取字体（中文用东亚字体、拉丁字母用西文字体）。
            string? ascii = FirstNonEmpty(
                Attr(fonts, "ascii"), Attr(fonts, "hAnsi"),
                theme?.Resolve(Attr(fonts, "asciiTheme"), eastAsian: false),
                theme?.Resolve(Attr(fonts, "hAnsiTheme"), eastAsian: false));
            string? eastAsia = FirstNonEmpty(
                Attr(fonts, "eastAsia"),
                theme?.Resolve(Attr(fonts, "eastAsiaTheme"), eastAsian: true));
            if (ascii is not null) target.AsciiFont = ascii;
            if (eastAsia is not null) target.EastAsiaFont = eastAsia;
        }
        if (rPr.Element(W + "sz") is { } sz && double.TryParse(Attr(sz, "val"), NumberStyles.Float, Inv, out double size))
            target.FontSize = size / 2.0;
        if (rPr.Element(W + "b") is { } b)
        {
            target.BoldSet = true;
            string? val = Attr(b, "val");
            target.Bold = val is null || (val != "0" && val != "false" && val != "off");
        }
        if (rPr.Element(W + "i") is { } i)
        {
            target.ItalicSet = true;
            string? val = Attr(i, "val");
            target.Italic = val is null || (val != "0" && val != "false" && val != "off");
        }
        if (rPr.Element(W + "u") is { } u && Attr(u, "val") != "none")
            target.Underline = true;
        if (rPr.Element(W + "strike") is { } strike && Attr(strike, "val") != "0" && Attr(strike, "val") != "false")
            target.Strike = true;
        if (rPr.Element(W + "color") is { } color)
            target.Color = ParseHexColor(Attr(color, "val"));
        if (rPr.Element(W + "spacing") is { } spacing &&
            double.TryParse(Attr(spacing, "val"), NumberStyles.Float, Inv, out double sp))
            target.CharacterSpacing = sp / 20.0;
        if (rPr.Element(W + "vertAlign") is { } vertAlign)
            target.Superscript = Attr(vertAlign, "val") == "superscript";
    }

    private static string? FirstNonEmpty(params string?[] values)
    {
        foreach (string? value in values)
            if (!string.IsNullOrWhiteSpace(value)) return value;
        return null;
    }
}

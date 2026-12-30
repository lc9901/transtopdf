using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Transtopdf.Tests;

/// <summary>
/// S1–S11 合成验收样本（OpenXml SDK 构造，确定性内容，用于视觉回归基线与端到端回归）。
/// 与真实 Word 样本相比结构等价但更可控；真实样本到位后可替换 Build 实现而无需改基线比对逻辑。
/// </summary>
internal static class VisualSamples
{
    public static MemoryStream Build(string sampleId) => sampleId switch
    {
        "S1" => BuildS1Text(),
        "S2" => BuildS2Table(),
        "S3" => BuildS3Images(),
        "S4" => BuildS4Sections(),
        "S5" => BuildS5HeaderTocLinks(),
        "S6" => BuildS6LongDocument(),
        "S7" => BuildS7TextBoxes(),
        "S8" => BuildS8Footnotes(),
        "S9" => BuildS9Columns(),
        "S10" => BuildS10WrapAndLayers(),
        "S11" => BuildS11DocGrid(),
        _ => throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知样本编号。"),
    };

    // ---------------- 通用构造辅助 ----------------

    private static RunProperties RunProps(bool bold = false, bool italic = false, int? halfPoints = null,
        string? color = null, bool underline = false)
    {
        var rPr = new RunProperties();
        if (bold) rPr.AppendChild(new Bold());
        if (italic) rPr.AppendChild(new Italic());
        if (color is not null) rPr.AppendChild(new Color { Val = color });
        if (halfPoints.HasValue) rPr.AppendChild(new FontSize { Val = halfPoints.Value.ToString() });
        if (underline) rPr.AppendChild(new Underline { Val = UnderlineValues.Single });
        return rPr;
    }

    private static Run TextRun(string text, RunProperties? rPr = null)
    {
        var run = new Run();
        if (rPr is not null) run.AppendChild(rPr);
        run.AppendChild(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return run;
    }

    private static Paragraph Para(string text, Action<ParagraphProperties>? configureP = null,
        Func<RunProperties>? configureR = null)
    {
        var p = new Paragraph();
        if (configureP is not null)
        {
            var pPr = new ParagraphProperties();
            configureP(pPr);
            p.AppendChild(pPr);
        }
        p.AppendChild(TextRun(text, configureR?.Invoke()));
        return p;
    }

    private static SectionProperties PortraitSection() => new(
        new PageSize { Width = 11906, Height = 16838 },
        new PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 });

    private static MemoryStream Finish(DocumentPackage doc, SectionProperties finalSection)
    {
        doc.Body.AppendChild(finalSection);
        doc.Main.Document!.Save();
        doc.Package.Dispose();
        doc.Stream.Position = 0;
        return doc.Stream;
    }

    private sealed class DocumentPackage
    {
        public MemoryStream Stream { get; } = new();
        public WordprocessingDocument Package { get; }
        public MainDocumentPart Main { get; }
        public Body Body { get; }

        public DocumentPackage()
        {
            Package = WordprocessingDocument.Create(Stream, WordprocessingDocumentType.Document);
            Main = Package.AddMainDocumentPart();
            Main.Document = new Document();
            Body = Main.Document.AppendChild(new Body())!;
        }
    }

    // ---------------- S1：纯中文文本与样式 ----------------

    private static MemoryStream BuildS1Text()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;

        body.AppendChild(Para("综合验收样本一：中文排版基线",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Center }); pp.AppendChild(new SpacingBetweenLines { After = "240" }); },
            () => RunProps(bold: true, halfPoints: 44)));

        body.AppendChild(Para("一、段落对齐与行距",
            pp => pp.AppendChild(new SpacingBetweenLines { Before = "200", After = "120" }),
            () => RunProps(bold: true, halfPoints: 30, color: "1F4E79")));

        body.AppendChild(Para(
            "这是一段用于验证两端对齐、首行缩进与行距排版的中文正文。文档转换引擎需要在进程内完成 OOXML 解析、样式继承、字形整形、断行与分页，并把中文字体按实际使用字形裁剪为子集后嵌入 PDF，确保文本可检索、可复制且文件体积可控。",
            pp =>
            {
                pp.AppendChild(new Justification { Val = JustificationValues.Both });
                pp.AppendChild(new Indentation { FirstLine = "420" });
                pp.AppendChild(new SpacingBetweenLines { Line = "360", LineRule = LineSpacingRuleValues.Auto, After = "120" });
            }));

        body.AppendChild(Para(
            "居中对齐段落：用于验证对齐偏移计算，以及中英文混排 Host 2026 与数字 0123456789 的字距表现。",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Center }); pp.AppendChild(new SpacingBetweenLines { After = "120" }); }));

        body.AppendChild(Para(
            "右对齐段落：用于验证右边界对齐与右侧缩进共同作用时的落点。",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Right }); pp.AppendChild(new SpacingBetweenLines { After = "120" }); }));

        // 混合字符样式：常规 + 加粗 + 彩色下划线 + 斜体
        var mixed = new Paragraph();
        mixed.AppendChild(new ParagraphProperties(new SpacingBetweenLines { Line = "300", LineRule = LineSpacingRuleValues.Auto, After = "160" }));
        mixed.AppendChild(TextRun("混合样式："));
        mixed.AppendChild(TextRun("加粗文字", RunProps(bold: true)));
        mixed.AppendChild(TextRun("，"));
        mixed.AppendChild(TextRun("蓝色下划线", RunProps(color: "0563C1", underline: true)));
        mixed.AppendChild(TextRun("，"));
        mixed.AppendChild(TextRun("斜体文字", RunProps(italic: true)));
        mixed.AppendChild(TextRun("，以及红色强调内容。", RunProps(color: "C00000")));
        body.AppendChild(mixed);

        body.AppendChild(Para("二、多级缩进",
            pp => pp.AppendChild(new SpacingBetweenLines { Before = "200", After = "100" }),
            () => RunProps(bold: true, halfPoints: 26)));

        body.AppendChild(Para(
            "左侧缩进一段：缩进量用于检验文本起点与右边界的联动，文本过宽时应自动换行而不是溢出页面边界。",
            pp => { pp.AppendChild(new Indentation { Left = "720" }); pp.AppendChild(new SpacingBetweenLines { After = "100" }); }));

        body.AppendChild(Para(
            "左右同时缩进一段：两侧均留出空白，可观察段落宽度收窄后的换行结果。",
            pp => { pp.AppendChild(new Indentation { Left = "720", Right = "720" }); pp.AppendChild(new SpacingBetweenLines { After = "100" }); }));

        body.AppendChild(Para(
            "样本一结束。剩余区域可用于确认空白页面与页边距的正确留白。",
            pp => pp.AppendChild(new SpacingBetweenLines { Before = "240" })));

        return Finish(doc, PortraitSection());
    }

    // ---------------- S2：多页表格 ----------------

    private static MemoryStream BuildS2Table()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;

        body.AppendChild(Para("综合验收样本二：多页表格",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Center }); pp.AppendChild(new SpacingBetweenLines { After = "200" }); },
            () => RunProps(bold: true, halfPoints: 36)));

        var table = new Table();
        var tblPr = new TableProperties(
            new TableWidth { Width = "9026", Type = TableWidthUnitValues.Dxa },
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 8, Color = "7F7F7F" },
                new BottomBorder { Val = BorderValues.Single, Size = 8, Color = "7F7F7F" },
                new LeftBorder { Val = BorderValues.Single, Size = 8, Color = "7F7F7F" },
                new RightBorder { Val = BorderValues.Single, Size = 8, Color = "7F7F7F" },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 6, Color = "BFBFBF" },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 6, Color = "BFBFBF" }));
        table.AppendChild(tblPr);
        table.AppendChild(new TableGrid(
            new GridColumn { Width = "1400" },
            new GridColumn { Width = "2600" },
            new GridColumn { Width = "5026" }));

        var header = new TableRow(new TableRowProperties(new TableHeader()));
        header.AppendChild(TableCell("序号", shading: "D9E2F3", bold: true, center: true));
        header.AppendChild(TableCell("项目名称", shading: "D9E2F3", bold: true, center: true));
        header.AppendChild(TableCell("说明文字", shading: "D9E2F3", bold: true, center: true));
        table.AppendChild(header);

        for (int i = 1; i <= 45; i++)
        {
            var row = new TableRow();
            row.AppendChild(TableCell(i.ToString(), center: true));
            row.AppendChild(TableCell($"验收条目 {(i - 1) % 6 + 1}"));
            row.AppendChild(TableCell($"第 {i} 行：用于验证跨页重复表头、边框与底纹渲染的表格说明文字。"));
            table.AppendChild(row);

            if (i == 6)
            {
                // 横向合并单元格（gridSpan = 2）
                var merged = new TableRow();
                merged.AppendChild(TableCell("合并说明"));
                var spanCell = new TableCell(
                    new TableCellProperties(new GridSpan { Val = 2 }, new Shading { Val = ShadingPatternValues.Clear, Fill = "FFF2CC" }),
                    new Paragraph(new Run(new Text("横向合并两列的整行说明文字，覆盖 6 行之后的分页区域。"))));
                merged.AppendChild(spanCell);
                table.AppendChild(merged);
            }
        }

        body.AppendChild(table);
        return Finish(doc, PortraitSection());
    }

    private static TableCell TableCell(string text, string? shading = null, bool bold = false, bool center = false)
    {
        var tcPr = new TableCellProperties();
        if (shading is not null)
            tcPr.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Fill = shading });
        var cell = new TableCell(tcPr);
        var paragraph = new Paragraph();
        if (center)
            paragraph.AppendChild(new ParagraphProperties(new Justification { Val = JustificationValues.Center }));
        paragraph.AppendChild(TextRun(text, RunProps(bold: bold, halfPoints: 21)));
        cell.AppendChild(paragraph);
        return cell;
    }

    // ---------------- S3：图文混排 ----------------

    private static MemoryStream BuildS3Images()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;

        body.AppendChild(Para("综合验收样本三：图文混排",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Center }); pp.AppendChild(new SpacingBetweenLines { After = "200" }); },
            () => RunProps(bold: true, halfPoints: 36)));

        body.AppendChild(Para("下图 1：32×24 像素 RGB PNG，以 120×90 pt 等比放置，可见颜色渐变。"));
        body.AppendChild(ImageParagraph(doc, ImageConversionTests.MakeRgbPng(32, 24), ImagePartType.Png, 120, 90));

        body.AppendChild(Para("下图 2：1×1 灰度 JPEG 透传，以 60×60 pt 放大显示。"));
        body.AppendChild(ImageParagraph(doc, ImageConversionTests.MakeMinimalJpeg(), ImagePartType.Jpeg, 60, 60));

        body.AppendChild(Para("下图 3：4×4 RGBA PNG（含透明通道），以 80×80 pt 放置。"));
        body.AppendChild(ImageParagraph(doc, ImageConversionTests.MakeRgbaPng(4, 4), ImagePartType.Png, 80, 80));

        body.AppendChild(Para("下图 4：同上 RGB 渐变图经 a:srcRect 裁掉左半后，以 60×90 pt 放置。"));
        body.AppendChild(ImageParagraph(doc, ImageConversionTests.MakeRgbPng(32, 24), ImagePartType.Png, 60, 90, leftCrop: 50000));

        body.AppendChild(Para("图后说明：所有图片均按行内对象参与行高计算与分页。"));
        return Finish(doc, PortraitSection());
    }

    private static Paragraph ImageParagraph(DocumentPackage doc, byte[] bytes, PartTypeInfo contentType,
        long widthPt, long heightPt, int leftCrop = 0)
    {
        var imagePart = doc.Main.AddImagePart(contentType);
        imagePart.FeedData(new MemoryStream(bytes));
        string rId = doc.Main.GetIdOfPart(imagePart);
        return new Paragraph(new Run(BuildDrawing(rId, widthPt, heightPt, leftCrop)));
    }

    private static Drawing BuildDrawing(string rId, long widthPt, long heightPt, int leftCrop = 0)
    {
        long cx = widthPt * 12700;
        long cy = heightPt * 12700;
        var blipFill = new Pic.BlipFill(new A.Blip { Embed = rId });
        if (leftCrop > 0)
        {
            var srcRect = new A.SourceRectangle();
            srcRect.SetAttribute(new OpenXmlAttribute("l", string.Empty, leftCrop.ToString()));
            blipFill.AppendChild(srcRect);
        }
        blipFill.AppendChild(new A.Stretch(new A.FillRectangle()));
        var picture = new Pic.Picture(
            new Pic.NonVisualPictureProperties(
                new Pic.NonVisualDrawingProperties { Id = 1U, Name = "SamplePicture" },
                new Pic.NonVisualPictureDrawingProperties()),
            blipFill,
            new Pic.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = 0, Y = 0 },
                    new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
        var inline = new Wp.Inline(
            new Wp.Extent { Cx = cx, Cy = cy },
            new Wp.EffectExtent(),
            new Wp.DocProperties { Id = 1U, Name = "SamplePicture" },
            new Wp.NonVisualGraphicFrameDrawingProperties(),
            new A.Graphic(new A.GraphicData(picture)
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }));
        return new Drawing(inline);
    }

    // ---------------- S4：横竖混排 ----------------

    private static MemoryStream BuildS4Sections()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;

        // 第一节：纵向。OOXML 中节属性写在「该节最后一段」的 pPr/sectPr，后续段落属于下一节。
        body.AppendChild(Para("纵向页面（第一节）",
            null,
            () => RunProps(bold: true, halfPoints: 32)));
        body.AppendChild(Para("第一节正文：A4 纵向页面，页边距 72 pt。用于验证节切换时页面尺寸与正文起点重新计算。"));
        body.AppendChild(new Paragraph(
            new ParagraphProperties(PortraitSection()),
            TextRun("第一节第二段：横向页面应从新的一页开始，且纸张宽高与纵向相反。")));

        // 第二节内容
        body.AppendChild(Para("横向页面（第二节）",
            pp => pp.AppendChild(new Justification { Val = JustificationValues.Center }),
            () => RunProps(bold: true, halfPoints: 32)));
        body.AppendChild(Para("第二节正文：A4 横向页面，宽 841.9 pt、高 595.3 pt。用于验证多节不同纸型与方向。"));
        body.AppendChild(Para("样式表与页码计数在节切换后应保持连续，不因新节而重置。"));

        var landscape = new SectionProperties(
            new PageSize { Width = 16838, Height = 11906, Orient = PageOrientationValues.Landscape },
            new PageMargin { Top = 1080, Bottom = 1080, Left = 1440, Right = 1440 });
        return Finish(doc, landscape);
    }

    // ---------------- S5：页眉页脚、目录域缓存与超链接 ----------------

    private static MemoryStream BuildS5HeaderTocLinks()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;
        var main = doc.Main;

        var headerPart = main.AddNewPart<HeaderPart>();
        headerPart.Header = new Header(Para("验收样本五 · 页眉",
            pp => pp.AppendChild(new Justification { Val = JustificationValues.Center }),
            () => RunProps(halfPoints: 18, color: "808080")));

        var footerPart = main.AddNewPart<FooterPart>();
        var footerParagraph = new Paragraph(new ParagraphProperties(new Justification { Val = JustificationValues.Center }));
        footerParagraph.AppendChild(TextRun("第 "));
        footerParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
        footerParagraph.AppendChild(new Run(new FieldCode(" PAGE ") { Space = SpaceProcessingModeValues.Preserve }));
        footerParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
        footerParagraph.AppendChild(TextRun("1"));
        footerParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        footerParagraph.AppendChild(TextRun(" 页"));
        footerPart.Footer = new Footer(footerParagraph);

        body.AppendChild(Para("目录",
            pp => { pp.AppendChild(new Justification { Val = JustificationValues.Center }); pp.AppendChild(new SpacingBetweenLines { After = "200" }); },
            () => RunProps(bold: true, halfPoints: 36)));

        // TOC 域缓存：只渲染 separate 与 end 之间的缓存结果
        var tocParagraph = new Paragraph();
        tocParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
        tocParagraph.AppendChild(new Run(new FieldCode(" TOC \\o \"1-3\" \\h \\z \\u ") { Space = SpaceProcessingModeValues.Preserve }));
        tocParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
        tocParagraph.AppendChild(TextRun("第一章 概述"));
        tocParagraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        body.AppendChild(tocParagraph);

        // 外部超链接（蓝色下划线）
        var rel = main.AddHyperlinkRelationship(new Uri("https://example.com/"), true);
        var external = new Paragraph(new Hyperlink(
            TextRun("访问示例网站", RunProps(color: "0563C1", underline: true)))
        {
            Id = rel.Id,
            History = true,
        });
        body.AppendChild(external);

        // 书签 + 内部链接
        var bookmarked = new Paragraph();
        bookmarked.AppendChild(new BookmarkStart { Id = "1", Name = "_S5Bookmark" });
        bookmarked.AppendChild(TextRun("第一章 概述", RunProps(bold: true, halfPoints: 28)));
        bookmarked.AppendChild(new BookmarkEnd { Id = "1" });
        body.AppendChild(bookmarked);

        body.AppendChild(new Paragraph(new Hyperlink(
            TextRun("返回第一章", RunProps(color: "0563C1", underline: true)))
        {
            Anchor = "_S5Bookmark",
            History = true,
        }));

        body.AppendChild(Para("正文内容：用于验证页眉、页脚页码域、目录缓存与链接注释在同一页内的布局结果。"));

        var section = PortraitSection();
        section.AppendChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) });
        section.AppendChild(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
        return Finish(doc, section);
    }

    // ---------------- S6：长文档（100+ 页） ----------------

    private static MemoryStream BuildS6LongDocument()
    {
        var doc = new DocumentPackage();
        var body = doc.Body;
        // 单倍行距下约 96 页，3000 段确保页数稳定超过 100 页，不依赖默认行距倍数。
        for (int i = 1; i <= 3000; i++)
        {
            body.AppendChild(i == 3000
                ? Para("长文档结束标记：用于确认全文分页、文本抽取与 xref 完整性。", null, () => RunProps(bold: true))
                : Para($"第 {i} 段：这是用于验证长文档分页稳定性与交叉引用表完整性的中文段落内容，包含数字 {i * 7 % 1000} 与中英文混排 Token{i % 97}。"));
        }
        return Finish(doc, PortraitSection());
    }

    // ---------------- S7：文本框与浮动对象 ----------------

    private static MemoryStream BuildS7TextBoxes()
    {
        const string body = """
            <w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>文本框与浮动对象样本</w:t></w:r></w:p>
            <w:p><w:r><w:t>正文第一段：下方是一个内联文本框（浅蓝填充、深蓝描边），内部为递归排版的完整段落流。</w:t></w:r></w:p>
            <w:p><w:r>
              <w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="3556000" cy="1219200"/>
                  <wp:docPr id="1" name="S7InlineBox"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr>
                          <a:solidFill><a:srgbClr val="E8F1FB"/></a:solidFill>
                          <a:ln w="12700"><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></a:ln>
                        </wps:spPr>
                        <wps:txbx><w:txbxContent>
                          <w:p><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>内联文本框标题</w:t></w:r></w:p>
                          <w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>这是文本框内部的递归段落，支持自动换行与样式继承，文本会在 280×96pt 的框内重新排版。</w:t></w:r></w:p>
                          <w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>第二段：用于验证多段落间距与行高计算。</w:t></w:r></w:p>
                        </w:txbxContent></wps:txbx>
                        <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r></w:p>
            <w:p><w:r><w:t>正文第二段：右侧有一个页面绝对定位（360pt, 300pt）的浮动文本框，它不占正文流空间，也不参与文字环绕。</w:t></w:r></w:p>
            <w:p><w:r>
              <w:drawing>
                <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                  <wp:simplePos x="0" y="0"/>
                  <wp:positionH relativeFrom="page"><wp:posOffset>4572000</wp:posOffset></wp:positionH>
                  <wp:positionV relativeFrom="page"><wp:posOffset>3810000</wp:posOffset></wp:positionV>
                  <wp:extent cx="1905000" cy="939800"/>
                  <wp:wrapNone/>
                  <wp:docPr id="2" name="S7FloatingBox"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr>
                          <a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill>
                          <a:ln w="12700"><a:solidFill><a:srgbClr val="BF9000"/></a:solidFill></a:ln>
                        </wps:spPr>
                        <wps:txbx><w:txbxContent>
                          <w:p><w:r><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:t>浮动文本框</w:t></w:r></w:p>
                          <w:p><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>位于页面 (360, 300)pt</w:t></w:r></w:p>
                        </w:txbxContent></wps:txbx>
                        <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:anchor>
              </w:drawing>
            </w:r></w:p>
            <w:p><w:r><w:t>正文末段：浮动对象之后的段落继续按正常页边距排版，用于确认浮动定位不会挤占正文流。</w:t></w:r></w:p>
            """;
        return RawDocx.Build(body);
    }

    // ---------------- S8：脚注与尾注 ----------------

    private static MemoryStream BuildS8Footnotes()
    {
        const string body = """
            <w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>综合验收样本八：脚注与尾注</w:t></w:r></w:p>
            <w:p><w:r><w:t>本节演示脚注引用在正文中的上标编号</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>，以及页面底部脚注区的短分隔线与编号占位。</w:t></w:r></w:p>
            <w:p><w:r><w:t>第二处脚注引用</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:t>用于验证同一页多条脚注按引用顺序堆叠，且脚注区不会侵占正文行。</w:t></w:r></w:p>
            <w:p><w:r><w:t>尾注引用</w:t></w:r><w:r><w:endnoteReference w:id="2"/></w:r><w:r><w:t>的内容将出现在文末独立成页，编号采用小写罗马数字。</w:t></w:r></w:p>
            <w:p><w:r><w:t>正文末段：脚注区高度参与分页判断，尾注页会补齐页眉页脚与页码域。</w:t></w:r></w:p>
            """;

        const string decl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
        const string ns = RawDocx.NoteNamespaces;
        string footnotes = decl + $"<w:footnotes {ns}>" +
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"2\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> 脚注一：用于验证页面底部脚注区分隔线、编号占位与正文分页预留。</w:t></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"3\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> 脚注二：用于验证同一页多条脚注按引用顺序堆叠，且编号连续。</w:t></w:r></w:p></w:footnote>" +
            "</w:footnotes>";
        string endnotes = decl + $"<w:endnotes {ns}>" +
            "<w:endnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>" +
            "<w:endnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>" +
            "<w:endnote w:id=\"2\"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> 尾注一：采用 lowerRoman 编号格式，位于文末独立成页。</w:t></w:r></w:p></w:endnote>" +
            "</w:endnotes>";
        string settings = decl + $"<w:settings {ns}>" +
            "<w:footnotePr><w:numFmt w:val=\"decimal\"/><w:numStart w:val=\"1\"/></w:footnotePr>" +
            "<w:endnotePr><w:numFmt w:val=\"lowerRoman\"/><w:numStart w:val=\"1\"/></w:endnotePr>" +
            "</w:settings>";
        return RawDocx.Build(body, footnotesXml: footnotes, endnotesXml: endnotes, settingsXml: settings);
    }

    // ---------------- S9：多栏排版 ----------------

    private static MemoryStream BuildS9Columns()
    {
        const string run = "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/>{0}</w:rPr><w:t xml:space=\"preserve\">{1}</w:t></w:r>";
        const string bodySpacing = "<w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"120\"/>";

        var sb = new StringBuilder();
        sb.Append("<w:p><w:pPr><w:jc w:val=\"center\"/><w:spacing w:after=\"240\"/></w:pPr>")
          .Append(string.Format(run, "<w:b/><w:sz w:val=\"28\"/>", "综合验收样本九：多栏排版"))
          .Append("</w:p>");
        sb.Append("<w:p><w:pPr>").Append(bodySpacing).Append("</w:pPr>")
          .Append(string.Format(run, "<w:sz w:val=\"21\"/>",
              "本样本演示两栏等宽排版：正文先自上而下填满第一栏，再流到第二栏；两栏之间保留栏间距，并由竖向分隔线隔开。"))
          .Append("</w:p>");

        // 第一栏：5 段带首行缩进的正文 + 一个独占段落的分栏符
        for (int i = 1; i <= 5; i++)
        {
            sb.Append("<w:p><w:pPr>").Append(bodySpacing).Append("<w:ind w:firstLine=\"420\"/></w:pPr>")
              .Append(string.Format(run, "<w:sz w:val=\"21\"/>",
                  $"第{i}段：分栏正文用于验证栏内换行、栏间距留白与栏满后的自动续排，文本在较窄的栏宽中应正确折行而不越界。"))
              .Append("</w:p>");
        }
        sb.Append("<w:p><w:r><w:br w:type=\"column\"/></w:r></w:p>");

        // 第二栏：从栏顶重新开始，填满后自动换页并回到新页第一栏
        sb.Append("<w:p><w:pPr>").Append(bodySpacing).Append("</w:pPr>")
          .Append(string.Format(run, "<w:sz w:val=\"21\"/>",
              "分栏符之后的段落：下列内容从第二栏顶部重新开始排版，用于验证手动换栏与栏满自动续排协同工作。"))
          .Append("</w:p>");
        for (int i = 6; i <= 20; i++)
        {
            sb.Append("<w:p><w:pPr>").Append(bodySpacing).Append("<w:ind w:firstLine=\"420\"/></w:pPr>")
              .Append(string.Format(run, "<w:sz w:val=\"21\"/>",
                  $"第{i}段：跨栏续排内容，验证第二栏填满后自动换页并从新页第一栏继续排版，同时保持栏内行距与缩进一致。"))
              .Append("</w:p>");
        }

        return RawDocx.Build(sb.ToString(),
            sectionPropsXml: "<w:cols w:num=\"2\" w:space=\"720\" w:sep=\"1\"/>");
    }

    // ---------------- S10：文字环绕与层序 ----------------

    private static MemoryStream BuildS10WrapAndLayers()
    {
        static string Emu(double pt) => (pt * 12700.0).ToString("F0", System.Globalization.CultureInfo.InvariantCulture);

        static string Box(double x, double y, double w, double h, string wrapXml, string fill,
            string label, bool behindDoc = false, int relativeHeight = 1)
        {
            return "<w:r><w:drawing>" +
                $"<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{relativeHeight}\" " +
                $"behindDoc=\"{(behindDoc ? 1 : 0)}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                "<wp:simplePos x=\"0\" y=\"0\"/>" +
                $"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emu(x)}</wp:posOffset></wp:positionH>" +
                $"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emu(y)}</wp:posOffset></wp:positionV>" +
                $"<wp:extent cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/>" +
                wrapXml +
                "<wp:docPr id=\"1\" name=\"S10Box\"/>" +
                "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                "<wps:wsp><wps:cNvSpPr txBox=\"1\"/>" +
                $"<wps:spPr><a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill>" +
                "<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"4472C4\"/></a:solidFill></a:ln></wps:spPr>" +
                "<wps:txbx><w:txbxContent>" +
                // behindDoc 底纹框：标签段落前置若干空段，使标签落在底纹框下部，避免与上层正文示范文字混叠
                (behindDoc ? string.Concat(Enumerable.Repeat("<w:p/>", 6)) : "") +
                "<w:p><w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:sz w:val=\"18\"/></w:rPr>" +
                $"<w:t>{label}</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
                "<wps:bodyPr lIns=\"45720\" tIns=\"22860\" rIns=\"45720\" bIns=\"22860\"/></wps:wsp>" +
                "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
        }

        static string Para(string text, string extraPPr = "", string extraRPr = "")
            => "<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/>" + extraPPr + "</w:pPr>" +
               "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/>" + extraRPr + "</w:rPr>" +
               $"<w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

        static string Repeat(string unit, int times)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < times; i++) sb.Append(unit);
            return sb.ToString();
        }

        var body = new StringBuilder();
        body.Append(Para("综合验收样本十：文字环绕与层序", "<w:jc w:val=\"center\"/>", "<w:b/><w:sz w:val=\"30\"/>"));
        body.Append(Para("本样本在同一页上演示四周型环绕、上下型环绕、置于文字下方的底纹框（behindDoc）以及多个浮动文本框按 relativeHeight 叠放的层序效果。"));
        body.Append("<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/></w:pPr>" +
                    "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>右侧环绕锚点段：</w:t></w:r>" +
                    Box(380, 130, 120, 90, "<wp:wrapSquare wrapText=\"bothSides\"/>", "FFF2CC", "四周型环绕（右侧）") +
                    "</w:p>");
        for (int i = 1; i <= 3; i++)
            body.Append(Para($"第{i}段：" + Repeat("环绕正文在避让区左侧逐行折转，行宽收窄至对象左沿，离开对象纵向范围后恢复整栏宽度继续排版。", 1)));
        body.Append("<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/></w:pPr>" +
                    "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>上下型环绕锚点段：</w:t></w:r>" +
                    Box(72, 330, 150, 50, "<wp:wrapTopAndBottom/>", "E2EFDA", "上下型环绕") +
                    "</w:p>");
        body.Append(Para("后续段落继续推进页面流，为下方的底纹框与叠放对象腾出纵向空间，使各浮动对象的定位基准保持可读。"));
        body.Append(Para("上下型对象之后的正文被整体下推到对象下边界之下，然后恢复整栏宽度继续排版，不会与对象重叠。"));
        body.Append("<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/></w:pPr>" +
                    "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>底纹层锚点段：</w:t></w:r>" +
                    Box(72, 500, 320, 110, "<wp:wrapNone/>", "EFEFEF", "底纹框：behindDoc 置于文字下方", behindDoc: true, relativeHeight: 0) +
                    "</w:p>");
        body.Append(Para("这两段正文压在 behindDoc 底纹框之上绘制：因为底纹框合并到页面指令流最前，文字在上层清晰可见，底纹只作为背景填充。"));
        body.Append(Para("层序按 relativeHeight 升序绘制：先绘制的对象在下层，后绘制的对象覆盖其上，与文档中出现的先后顺序无关。"));
        body.Append("<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/></w:pPr>" +
                    "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>叠放锚点一：</w:t></w:r>" +
                    Box(300, 650, 160, 85, "<wp:wrapNone/>", "FDE9D9", "上层（relativeHeight=4）", relativeHeight: 4) +
                    "</w:p>");
        body.Append("<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" w:after=\"80\"/></w:pPr>" +
                    "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/><w:b/></w:rPr><w:t>叠放锚点二：</w:t></w:r>" +
                    Box(260, 675, 160, 85, "<wp:wrapNone/>", "DDEBF7", "下层（relativeHeight=2）", relativeHeight: 2) +
                    "</w:p>");
        body.Append(Para("样本十结束：四周型与上下型环绕、behindDoc 层与 relativeHeight 叠放均已生效。"));

        return RawDocx.Build(body.ToString());
    }

    // ---------------- S11：文档网格行距 ----------------

    private static MemoryStream BuildS11DocGrid()
    {
        static string Run(string text, string extraRPr = "")
            => "<w:r><w:rPr><w:rFonts w:eastAsia=\"SimHei\"/>" + extraRPr + "</w:rPr>" +
               $"<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

        static string Para(string text, string extraPPr = "", string extraRPr = "")
            => "<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\" w:after=\"0\"/>" + extraPPr + "</w:pPr>" +
               Run(text, extraRPr) + "</w:p>";

        var body = new StringBuilder();
        body.Append(Para("综合验收样本十一：文档网格行距", "<w:jc w:val=\"center\"/>", "<w:b/><w:sz w:val=\"30\"/>"));
        body.Append("<w:p><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\" w:after=\"240\"/></w:pPr>" +
                    Run("本节声明行网格 w:docGrid type=\"lines\" linePitch=\"420\"（每格 21pt）：自动行距的正文行高统一向上取整为网格间距的整数倍，使各行基线落在网格线上。", "<w:sz w:val=\"21\"/>") +
                    "</w:p>");

        body.Append(Para("一、网格吸附正文（10.5pt，单倍行距吸附为 21pt）", "", "<w:b/><w:sz w:val=\"24\"/>"));
        for (int i = 1; i <= 2; i++)
        {
            body.Append(Para($"第{i}段：自动行距下的自然行高（约 14.5pt）小于网格间距 21pt，因此每一行都被吸附为一格 21pt；" +
                             "多行折行时行与行之间保持稳定间距，与 Word 中启用「如果定义了文档网格，则对齐到网格」的排版效果一致。", "",
                "<w:sz w:val=\"21\"/>"));
        }

        body.Append(Para("二、关闭对齐网格（snapToGrid=0）的紧凑段落", "", "<w:b/><w:sz w:val=\"24\"/>"));
        body.Append(Para("本段在段落属性中设置 w:snapToGrid val=\"0\"，不参与行网格吸附，恢复按自然行高排布，" +
                         "因此行距明显比上方网格段落紧凑，用于对照自动行距吸附前后的差异。",
            "<w:snapToGrid w:val=\"0\"/>", "<w:sz w:val=\"21\"/>"));

        body.Append(Para("三、大字号跨多条网格线（18pt 字号 → 42pt）", "", "<w:b/><w:sz w:val=\"24\"/>"));
        body.Append(Para("18pt 字号自然行高约 21.6pt，超过一格 21pt，因此向上取整为两格共 42pt，文字行间留出更宽的空白。",
            "", "<w:sz w:val=\"36\"/>"));

        body.Append(Para("样本十一结束：网格吸附、关闭吸附与大字号跨格三种情形均按规则排布。", "", "<w:sz w:val=\"21\"/>"));

        return RawDocx.Build(body.ToString(),
            sectionPropsXml: "<w:docGrid w:type=\"lines\" w:linePitch=\"420\"/>");
    }

    // ---------------- PPTX 样本 ----------------

    /// <summary>构建 PPTX 阶段视觉样本（P1…）。</summary>
    public static MemoryStream BuildPptx(string sampleId) => sampleId switch
    {
        "P1" => BuildP1PptxSlide(),
        "P2" => BuildP2ThemedPptxSlide(),
        "P3" => BuildP3TableAndGroupPptxSlide(),
        _ => throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 PPTX 样本编号。"),
    };

    /// <summary>
    /// P1：阶段 2.1 基础幻灯片——纯色背景、标题栏矩形、多段文本框（对齐/换行/中英混排/粗斜下划线）、
    /// PNG 图片、水平连接符与底对齐文本框。
    /// </summary>
    private static MemoryStream BuildP1PptxSlide()
    {
        static string Emu(double pt) => ((long)Math.Round(pt * 12700)).ToString();
        static string Xfrm(double x, double y, double w, double h)
            => $"<a:xfrm><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/></a:xfrm>";
        static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";
        static string Run(string text, string attrs, string children = "")
            => $"<a:r><a:rPr{attrs}>{children}</a:rPr><a:t>{text}</a:t></a:r>";
        static string Para(string runs, string pPrChildren = "", string algn = "")
            => $"<a:p>{(pPrChildren.Length > 0 || algn.Length > 0 ? $"<a:pPr{(algn.Length > 0 ? $" algn=\"{algn}\"" : "")}>{pPrChildren}</a:pPr>" : "")}{runs}</a:p>";
        static string Rect(int id, double x, double y, double w, double h, string spPrExtra, string txBody = "")
            => $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Shape{id}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
               $"<p:spPr>{Xfrm(x, y, w, h)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{spPrExtra}</p:spPr>" +
               txBody + "</p:sp>";

        string ea = "<a:ea typeface=\"SimHei\"/>";
        string latin = "<a:latin typeface=\"Arial\"/>";

        var shapes = new StringBuilder();

        // 顶部深蓝标题栏（垂直居中标题）
        shapes.Append(Rect(2, 0, 0, 720, 84, Solid("1F4E79"),
            $"<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"{Emu(32)}\" rIns=\"{Emu(32)}\"/><a:lstStyle/>" +
            Para(Run("PPTX 视觉基线样本 P1 · 中文标题与文本框", " sz=\"2800\" b=\"1\"", Solid("FFFFFF") + latin + ea)) +
            "</p:txBody>"));

        // 副标题
        shapes.Append(Rect(3, 32, 96, 656, 32, "",
            "<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
            Para(Run("阶段 2.1：sldSz 页面尺寸、形状与文本框、PNG 图片、纯色背景", " sz=\"1400\"", Solid("595959") + latin + ea)) +
            "</p:txBody>"));

        // 左侧白色面板（填充 + 描边）
        shapes.Append(Rect(4, 32, 140, 400, 232, Solid("FFFFFF") + $"<a:ln w=\"{Emu(1)}\">{Solid("8EA9DB")}</a:ln>"));

        // 面板内多段文本：标题、自动换行正文、中英混排样式、居中行
        shapes.Append(Rect(5, 48, 152, 368, 208, "",
            $"<p:txBody><a:bodyPr lIns=\"{Emu(4)}\" rIns=\"{Emu(4)}\" tIns=\"{Emu(2)}\" bIns=\"{Emu(2)}\"/><a:lstStyle/>" +
            Para(Run("一、基础形状与文本排版", " sz=\"1800\" b=\"1\"", Solid("1F4E79") + latin + ea),
                "<a:spcAft><a:spcPts val=\"600\"/></a:spcAft>") +
            Para(Run("本样本由 RawPptx 拼装最小 PPTX 包，验证矩形填充与描边、文本框内边距、多段排版、中文自动换行与中英文混排字体选择；文本超出形状时按顶端对齐向下溢出。",
                    " sz=\"1400\"", Solid("333333") + latin + ea),
                "<a:lnSpc><a:spcPct val=\"120000\"/></a:lnSpc><a:spcAft><a:spcPts val=\"600\"/></a:spcAft>") +
            Para(Run("混排样式：", " sz=\"1400\"", Solid("333333") + latin + ea) +
                 Run("Bold English", " sz=\"1400\" b=\"1\"", Solid("C00000") + latin) +
                 Run("、", " sz=\"1400\"", Solid("333333") + ea) +
                 Run("下划线 Underline", " sz=\"1400\" u=\"sng\"", Solid("1F4E79") + latin + ea),
                "<a:spcAft><a:spcPts val=\"400\"/></a:spcAft>") +
            Para(Run("居中对齐的结束行：样本 P1", " sz=\"1400\" i=\"1\"", Solid("595959") + latin + ea), algn: "ctr") +
            "</p:txBody>"));

        // 右侧渐变 PNG 图片与说明
        int iw = 48, ih = 28;
        byte[] rgb = new byte[iw * ih * 3];
        for (int y = 0; y < ih; y++)
        {
            for (int x = 0; x < iw; x++)
            {
                double t = (double)x / (iw - 1);
                int o = (y * iw + x) * 3;
                rgb[o] = (byte)Math.Round(0x2E + (0xF4 - 0x2E) * t);
                rgb[o + 1] = (byte)Math.Round(0x86 + (0x8C - 0x86) * t);
                rgb[o + 2] = (byte)Math.Round(0xAB + (0x06 - 0xAB) * t);
            }
        }
        byte[] png = TestPng.EncodeRgb(iw, ih, rgb);
        shapes.Append("<p:pic><p:nvPicPr><p:cNvPr id=\"6\" name=\"Gradient\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>" +
                      "<p:blipFill><a:blip r:embed=\"rId1\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
                      $"<p:spPr>{Xfrm(456, 146, 224, 126)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
                      "</p:pic>");
        shapes.Append(Rect(7, 456, 280, 224, 24, "",
            $"<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
            Para(Run("内嵌 PNG 图片（渐变）与图注", " sz=\"1200\"", Solid("595959") + latin + ea), algn: "ctr") +
            "</p:txBody>"));

        // 水平连接符
        shapes.Append("<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=\"8\" name=\"Separator\"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>" +
                      $"<p:spPr>{Xfrm(32, 392, 656, 0)}<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>" +
                      $"<a:ln w=\"{Emu(1)}\">{Solid("8EA9DB")}</a:ln></p:spPr></p:cxnSp>");

        // 底部底对齐文本框：左/中/右对齐三行
        shapes.Append(Rect(9, 32, 410, 656, 92, "",
            "<p:txBody><a:bodyPr anchor=\"b\" lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
            Para(Run("左对齐：PPTX → PDF，每张幻灯片一页，页面尺寸由 p:sldSz 决定。", " sz=\"1300\"", Solid("262626") + latin + ea)) +
            Para(Run("居中对齐：矩形填充与描边、连接符、图片裁剪按 2.3 扩展。", " sz=\"1300\"", Solid("262626") + latin + ea), algn: "ctr") +
            Para(Run("右对齐：P1 · 阶段 2.1 视觉回归基线", " sz=\"1300\"", Solid("262626") + latin + ea), algn: "r") +
            "</p:txBody>"));

        string bg = $"<p:bg><p:bgPr>{Solid("F7F3E8")}</p:bgPr></p:bg>";
        return RawPptx.Build(shapes.ToString(), 720, 540, png, bg,
            new RawPackageOptions(ThemeXml: RawPptx.OfficeThemeXml));
    }

    /// <summary>
    /// P2：阶段 2.2 主题与继承样本——自定义 theme clrScheme/fontScheme/fmtScheme、
    /// 母版背景与 txStyles、版式占位符几何与 bodyPr 继承、项目符号与二级缩进、
    /// p:style fillRef 主题着色、normAutofit 字号缩放与超链接注释。
    /// </summary>
    private static MemoryStream BuildP2ThemedPptxSlide()
    {
        static string Emu(double pt) => ((long)Math.Round(pt * 12700)).ToString();
        static string Xfrm(double x, double y, double w, double h)
            => $"<a:xfrm><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/></a:xfrm>";
        static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";
        static string Scheme(string val, string extra = "")
            => $"<a:solidFill><a:schemeClr val=\"{val}\">{extra}</a:schemeClr></a:solidFill>";
        static string Run(string text, string attrs = "", string children = "")
            => $"<a:r><a:rPr{attrs}>{children}</a:rPr><a:t>{text}</a:t></a:r>";
        static string Para(string runs, string pPrChildren = "", string algn = "", string pPrAttrs = "")
            => $"<a:p>{(pPrChildren.Length > 0 || algn.Length > 0 || pPrAttrs.Length > 0 ? $"<a:pPr{pPrAttrs}{(algn.Length > 0 ? $" algn=\"{algn}\"" : "")}>{pPrChildren}</a:pPr>" : "")}{runs}</a:p>";

        string theme =
            "<a:clrScheme name=\"P2\">" +
            "<a:dk1><a:srgbClr val=\"1F2937\"/></a:dk1><a:lt1><a:srgbClr val=\"FAF8F2\"/></a:lt1>" +
            "<a:dk2><a:srgbClr val=\"334155\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E5DF\"/></a:lt2>" +
            "<a:accent1><a:srgbClr val=\"1F6FB2\"/></a:accent1><a:accent2><a:srgbClr val=\"D97706\"/></a:accent2>" +
            "<a:accent3><a:srgbClr val=\"6B7280\"/></a:accent3><a:accent4><a:srgbClr val=\"0F766E\"/></a:accent4>" +
            "<a:accent5><a:srgbClr val=\"7C3AED\"/></a:accent5><a:accent6><a:srgbClr val=\"65A30D\"/></a:accent6>" +
            "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>" +
            "</a:clrScheme>" +
            "<a:fontScheme name=\"P2\">" +
            "<a:majorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/><a:cs typeface=\"\"/><a:font script=\"Hans\" typeface=\"SimHei\"/></a:majorFont>" +
            "<a:minorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/><a:cs typeface=\"\"/><a:font script=\"Hans\" typeface=\"SimHei\"/></a:minorFont>" +
            "</a:fontScheme>" +
            "<a:fmtScheme name=\"P2\">" +
            "<a:fillStyleLst>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "</a:fillStyleLst>" +
            "<a:lnStyleLst>" +
            "<a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
            "<a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
            "<a:ln w=\"38100\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>" +
            "</a:lnStyleLst>" +
            "<a:effectStyleLst>" +
            "<a:effectStyle><a:effectLst/></a:effectStyle>" +
            "<a:effectStyle><a:effectLst/></a:effectStyle>" +
            "<a:effectStyle><a:effectLst/></a:effectStyle>" +
            "</a:effectStyleLst>" +
            "<a:bgFillStyleLst>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>" +
            "</a:bgFillStyleLst>" +
            "</a:fmtScheme>";

        string master =
            "<p:cSld><p:bg><p:bgPr>" + Scheme("bg1") + "</p:bgPr></p:bg>" +
            "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
            "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" +
            "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>" +
            "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" " +
            "accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>" +
            "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" +
            "<p:txStyles>" +
            "<p:titleStyle><a:lvl1pPr algn=\"l\">" +
            "<a:defRPr sz=\"3000\" b=\"1\">" + Scheme("accent1") + "<a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mj-ea\"/></a:defRPr>" +
            "</a:lvl1pPr></p:titleStyle>" +
            "<p:bodyStyle>" +
            "<a:lvl1pPr marL=\"342900\" indent=\"-342900\" algn=\"l\">" +
            "<a:lnSpc><a:spcPct val=\"130000\"/></a:lnSpc><a:spcAft><a:spcPts val=\"800\"/></a:spcAft><a:buChar char=\"•\"/>" +
            "<a:defRPr sz=\"1600\">" + Scheme("dk1") + "<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/></a:defRPr></a:lvl1pPr>" +
            "<a:lvl2pPr marL=\"685800\" indent=\"-342900\" algn=\"l\">" +
            "<a:lnSpc><a:spcPct val=\"120000\"/></a:lnSpc><a:spcAft><a:spcPts val=\"400\"/></a:spcAft><a:buChar char=\"–\"/>" +
            "<a:defRPr sz=\"1400\">" + Scheme("dk2") + "<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/></a:defRPr></a:lvl2pPr>" +
            "</p:bodyStyle>" +
            "<p:otherStyle><a:lvl1pPr><a:defRPr sz=\"1400\">" + Scheme("dk1") +
            "<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/></a:defRPr></a:lvl1pPr></p:otherStyle>" +
            "</p:txStyles>";

        string layout =
            "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
            "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>" +
            "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>" +
            "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title Placeholder\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\" idx=\"0\"/></p:nvPr></p:nvSpPr>" +
            "<p:spPr>" + Xfrm(40, 28, 640, 62) + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p/></p:txBody></p:sp>" +
            "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Body Placeholder\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr>" +
            "<p:spPr>" + Xfrm(40, 102, 440, 320) + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/><a:p/></p:txBody></p:sp>" +
            "</p:spTree></p:cSld>" +
            "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

        var shapes = new StringBuilder();
        // 标题占位符：无 xfrm/rPr，几何与文本样式继承版式与母版标题样式（bodyPr 显式与版式一致）
        shapes.Append("<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title 1\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr>" +
                      "<p:spPr/>" +
                      "<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
                      "<a:p>" + Run("主题与版式继承 · P2") + "</a:p></p:txBody></p:sp>");

        // 正文占位符：项目符号/二级缩进/颜色/字体均来自母版 bodyStyle
        string bodyParagraphs =
            Para(Run("主题色与主题字体来自 theme1.xml，") + Run("accent2 强调", " b=\"1\"", Scheme("accent2")),
                "<a:lnSpc><a:spcPct val=\"130000\"/></a:lnSpc>") +
            Para(Run("母版 txStyles 提供标题与正文默认字号、颜色及缩进。")) +
            Para(Run("二级项目符号用于补充说明演示文稿的继承链：", " sz=\"1400\""), "", "", " lvl=\"1\"") +
            Para(Run("Slide → Layout → Master → Theme 逐级覆盖。", " sz=\"1400\""), "", "", " lvl=\"1\"") +
            Para(Run("标准链接：https://example.com", " u=\"sng\"", Scheme("hlink") + "<a:hlinkClick r:id=\"rId10\"/>"));
        shapes.Append("<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Content Placeholder 2\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr>" +
                      "<p:spPr/>" +
                      $"<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>{bodyParagraphs}</p:txBody></p:sp>");

        // 右侧主题着色卡片：p:style fillRef + normAutofit 缩放
        shapes.Append("<p:sp><p:nvSpPr><p:cNvPr id=\"4\" name=\"Theme Card\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
                      $"<p:spPr>{Xfrm(500, 102, 180, 180)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
                      "<p:style><a:lnRef idx=\"0\"/><a:fillRef idx=\"1\">" +
                      "<a:schemeClr val=\"accent2\"><a:tint val=\"65000\"/></a:schemeClr></a:fillRef>" +
                      "<a:effectRef idx=\"0\"/><a:fontRef idx=\"minor\"/></p:style>" +
                      "<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"91440\" rIns=\"91440\"><a:normAutofit fontScale=\"85000\"/></a:bodyPr>" +
                      "<a:lstStyle/>" +
                      Para(Run("主题着色卡片", " sz=\"1800\" b=\"1\"", Scheme("dk1")), algn: "ctr") +
                      Para(Run("fillRef + tint 65%", " sz=\"1400\"", Scheme("dk2")), algn: "ctr") +
                      Para(Run("normAutofit 85%", " sz=\"1400\"", Scheme("dk2")), algn: "ctr") +
                      "</p:txBody></p:sp>");

        // 底部分隔线与页脚（继承 otherStyle 14pt）
        shapes.Append("<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=\"5\" name=\"Footer Line\"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>" +
                      $"<p:spPr>{Xfrm(40, 300, 640, 0)}<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom>" +
                      "<a:ln w=\"12700\">" + Scheme("accent1") + "</a:ln></p:spPr></p:cxnSp>");
        shapes.Append("<p:sp><p:nvSpPr><p:cNvPr id=\"6\" name=\"Footer\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
                      $"<p:spPr>{Xfrm(40, 312, 640, 30)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
                      "<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
                      Para(Run("P2 · 阶段 2.2 主题 / 母版 / 版式继承 / 项目符号 / 自动调整 / 超链接", "", Scheme("dk2")), algn: "r") +
                      "</p:txBody></p:sp>");

        string extraRels =
            "<Relationship Id=\"rId10\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
            "Target=\"https://example.com\" TargetMode=\"External\"/>";
        return RawPptx.Build(shapes.ToString(), 720, 540,
            options: new RawPackageOptions(ThemeXml: theme, MasterXml: master, LayoutXml: layout, ExtraSlideRels: extraRels));
    }

    /// <summary>
    /// P3：阶段 2.3a 表格与组合样本——p:grpSp 子坐标缩放（chExt → ext）、
    /// a:tbl 表头底纹、九向边框、长文本自动增高行高与 gridSpan/hMerge 合并单元格。
    /// </summary>
    private static MemoryStream BuildP3TableAndGroupPptxSlide()
    {
        static string Emu(double pt) => ((long)Math.Round(pt * 12700)).ToString();
        static string Xfrm(double x, double y, double w, double h)
            => $"<a:xfrm><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/></a:xfrm>";
        static string Solid(string hex) => $"<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>";
        static string Run(string text, string attrs = "", string children = "")
            => $"<a:r><a:rPr{attrs}>{children}</a:rPr><a:t>{text}</a:t></a:r>";
        static string Para(string runs, string algn = "")
            => $"<a:p>{(algn.Length > 0 ? $"<a:pPr algn=\"{algn}\"/>" : "")}{runs}</a:p>";
        static string Fonts() => "<a:latin typeface=\"Arial\"/><a:ea typeface=\"SimHei\"/>";
        static string TextBox(int id, double x, double y, double w, double h, string paragraphs,
            string insets = "lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"")
            => $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Text{id}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
               $"<p:spPr>{Xfrm(x, y, w, h)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
               $"<p:txBody><a:bodyPr {insets}/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>";

        var shapes = new StringBuilder();
        shapes.Append(TextBox(2, 40, 24, 640, 44,
            Para(Run("季度数据汇总 · P3", " sz=\"2600\" b=\"1\"", Solid("1F4E79") + Fonts()))));

        // 组合形状：chExt=(320,26) → ext=(640,52)，子坐标与字号统一放大 2 倍
        string child1 =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"4\" name=\"Group Bar\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(0, 0, 210, 22)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{Solid("1F4E79")}</p:spPr>" +
            "<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"91440\" rIns=\"91440\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
            Para(Run("分组对象：标签条 + 强调色块（子坐标放大 2 倍）", " sz=\"700\"", Solid("FFFFFF") + Fonts())) +
            "</p:txBody></p:sp>";
        string child2 =
            "<p:sp><p:nvSpPr><p:cNvPr id=\"5\" name=\"Group Badge\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
            $"<p:spPr>{Xfrm(215, 0, 105, 22)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{Solid("C55A11")}</p:spPr>" +
            "<p:txBody><a:bodyPr anchor=\"ctr\" lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"/><a:lstStyle/>" +
            Para(Run("Q3 / 2026", " sz=\"700\" b=\"1\"", Solid("FFFFFF") + Fonts()), "ctr") +
            "</p:txBody></p:sp>";
        shapes.Append("<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"3\" name=\"Header Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
                      "<p:grpSpPr><a:xfrm>" +
                      $"<a:off x=\"{Emu(40)}\" y=\"{Emu(80)}\"/><a:ext cx=\"{Emu(640)}\" cy=\"{Emu(52)}\"/>" +
                      $"<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emu(320)}\" cy=\"{Emu(26)}\"/>" +
                      "</a:xfrm></p:grpSpPr>" + child1 + child2 + "</p:grpSp>");

        // a:tblPr 只承载表格级属性；单元格边框位于各 a:tcPr 的 lnL/lnR/lnT/lnB（schema 顺序：边框 → 填充）
        const string CellBorders =
            "<a:lnL w=\"12700\"><a:solidFill><a:srgbClr val=\"8EA9DB\"/></a:solidFill></a:lnL>" +
            "<a:lnR w=\"12700\"><a:solidFill><a:srgbClr val=\"8EA9DB\"/></a:solidFill></a:lnR>" +
            "<a:lnT w=\"12700\"><a:solidFill><a:srgbClr val=\"8EA9DB\"/></a:solidFill></a:lnT>" +
            "<a:lnB w=\"12700\"><a:solidFill><a:srgbClr val=\"8EA9DB\"/></a:solidFill></a:lnB>";
        static string TcPr(string fill = "") => "<a:tcPr>" + CellBorders + fill + "</a:tcPr>";
        string Cell(string text, string fill = "", string attrs = "", string algn = "", string sz = "1400", bool bold = false)
            => $"<a:tc{attrs}><a:txBody><a:bodyPr lIns=\"45720\" rIns=\"45720\" tIns=\"22860\" bIns=\"22860\"/><a:lstStyle/>" +
               Para(Run(text, $" sz=\"{sz}\"{(bold ? " b=\"1\"" : "")}", Fonts()), algn) + "</a:txBody>" + TcPr(fill) + "</a:tc>";

        string cols = $"<a:gridCol w=\"{Emu(140)}\"/><a:gridCol w=\"{Emu(160)}\"/>" +
                      $"<a:gridCol w=\"{Emu(140)}\"/><a:gridCol w=\"{Emu(200)}\"/>";
        string HeaderCell(string text)
            => "<a:tc><a:txBody>" +
               "<a:bodyPr lIns=\"45720\" rIns=\"45720\" tIns=\"22860\" bIns=\"22860\"/><a:lstStyle/>" +
               Para(Run(text, " sz=\"1400\" b=\"1\"", Solid("FFFFFF") + Fonts())) +
               "</a:txBody>" + TcPr(Solid("1F4E79")) + "</a:tc>";
        string header = $"<a:tr h=\"{Emu(36)}\">" +
                        HeaderCell("区域") + HeaderCell("产品线") + HeaderCell("营收（万元）") + HeaderCell("备注与说明") +
                        "</a:tr>";
        string r1 =
            $"<a:tr h=\"{Emu(34)}\">" +
            Cell("华东") + Cell("企业服务") + Cell("1,280", algn: "r") +
            Cell("重点客户续约与新增并行，季度环比增长 18%，账期与回款保持稳定。", "", "", "", "1300") +
            "</a:tr>";
        string r2 =
            $"<a:tr h=\"{Emu(34)}\">" +
            Cell("华南") + Cell("云平台") + Cell("960", algn: "r") + Cell("标准合同，按季度结算。", "", "", "", "1300") +
            "</a:tr>";
        string r3 =
            $"<a:tr h=\"{Emu(36)}\">" +
            Cell("合计（跨区域汇总）", Solid("E9EFF7"), " gridSpan=\"2\"", bold: true) +
            "<a:tc hMerge=\"1\" gridSpan=\"1\"/>" +
            Cell("2,240", Solid("E9EFF7"), algn: "r", bold: true) +
            Cell("合并单元格示例", Solid("E9EFF7"), sz: "1300") +
            "</a:tr>";

        shapes.Append("<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"6\" name=\"Quarter Table\"/>" +
                      "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>" +
                      $"<p:xfrm><a:off x=\"{Emu(40)}\" y=\"{Emu(148)}\"/><a:ext cx=\"{Emu(640)}\" cy=\"{Emu(240)}\"/></p:xfrm>" +
                      "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">" +
                      "<a:tbl><a:tblPr firstRow=\"1\" bandRow=\"1\"/>" +
                      $"<a:tblGrid>{cols}</a:tblGrid>{header}{r1}{r2}{r3}</a:tbl>" +
                      "</a:graphicData></a:graphic></p:graphicFrame>");

        shapes.Append(TextBox(7, 40, 452, 640, 28,
            Para(Run("P3 · 阶段 2.3a 表格（列宽 / 自动增高 / 合并单元格）与组合坐标变换", " sz=\"1200\"", Solid("595959") + Fonts()))));

        string bg = $"<p:bg><p:bgPr>{Solid("FFFFFF")}</p:bgPr></p:bg>";
        return RawPptx.Build(shapes.ToString(), 720, 540, backgroundXml: bg,
            options: new RawPackageOptions(ThemeXml: RawPptx.OfficeThemeXml));
    }

    /// <summary>X1：阶段 3.1 XLSX 网格与样式样本——列宽/行高、标题合并、表头填充与边框、
    /// 数字格式（整数/千分位/小数/百分比）、左中右与垂直对齐、自动换行、合计行及隐藏列。</summary>
    public static MemoryStream BuildXlsx(string sampleId) => sampleId switch
    {
        "X1" => BuildX1Sheet(),
        "X2" => BuildX2Sheet(),
        "X3" => BuildX3Sheet(),
        _ => throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 XLSX 样本编号。"),
    };

    private static MemoryStream BuildX1Sheet()
    {
        string styles =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<fonts count=\"5\">" +
            "<font><sz val=\"11\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"14\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"11\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "<font><i/><sz val=\"10\"/><color rgb=\"FF595959\"/><name val=\"Arial\"/></font>" +
            "</fonts>" +
            "<fills count=\"5\">" +
            "<fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E79\"/></patternFill></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF2F2F2\"/></patternFill></fill>" +
            "</fills>" +
            "<borders count=\"3\">" +
            "<border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FF8EA9DB\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FF8EA9DB\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FF8EA9DB\"/></top>" +
            "<bottom style=\"thin\"><color rgb=\"FF8EA9DB\"/></bottom><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FF8EA9DB\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FF8EA9DB\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FF8EA9DB\"/></top>" +
            "<bottom style=\"medium\"><color rgb=\"FF1F4E79\"/></bottom><diagonal/></border>" +
            "</borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"12\">" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>" +
            "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"9\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"top\" wrapText=\"1\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"4\" fillId=\"0\" borderId=\"0\"/>" +
            "<xf numFmtId=\"3\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"4\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "</cellXfs></styleSheet>";

        string T(string r, string text, int s = 3)
            => $"<c r=\"{r}\" t=\"inlineStr\" s=\"{s}\"><is><t>{text}</t></is></c>";
        string N(string r, string value, int s = 4)
            => $"<c r=\"{r}\" s=\"{s}\"><v>{value}</v></c>";
        string RowXml(int r, double ht, params string[] cells)
            => $"<row r=\"{r}\" ht=\"{ht}\">{string.Concat(cells)}</row>";

        var rows = new StringBuilder();
        rows.Append(RowXml(1, 30, T("A1", "XLSX 视觉基线样本 X1 · 网格与样式", 1)));
        rows.Append(RowXml(2, 26,
            T("A2", "区域", 2), T("B2", "产品线", 2), T("C2", "数量", 2),
            T("D2", "完成率", 2), T("E2", "金额（元）", 2), T("F2", "备注说明", 2)));
        rows.Append(RowXml(3, 48,
            T("A3", "华东"), T("B3", "企业服务"), N("C3", "1280"), N("D3", "0.86", 6),
            N("E3", "128450.5", 5), T("F3", "重点客户续约与新增并行，增长 18%，账期稳定。", 7)));
        rows.Append(RowXml(4, 34,
            T("A4", "华南"), T("B4", "云平台"), N("C4", "960"), N("D4", "0.72", 6),
            N("E4", "96320", 5), T("F4", "标准合同，按季度结算", 7)));
        rows.Append(RowXml(5, 34,
            T("A5", "华北"), T("B5", "数据服务"), N("C5", "740"), N("D5", "0.93", 6),
            N("E5", "74180.25", 5), T("F5", "回款周期缩短，重点项目交付顺利", 7)));
        rows.Append(RowXml(6, 26,
            T("A6", "合计（跨区域汇总）", 8), T("B6", "", 8), N("C6", "2980", 10),
            T("D6", "", 8), N("E6", "298950.75", 11), T("F6", "合并单元格示例", 8)));
        rows.Append(RowXml(8, 20, T("A8", "说明：3.1 支持列宽/行高、基础数字格式、填充与边框、对齐、换行与合并单元格。", 9)));

        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<cols>" +
            "<col min=\"1\" max=\"1\" width=\"14\" customWidth=\"1\"/>" +
            "<col min=\"2\" max=\"2\" width=\"18\" customWidth=\"1\"/>" +
            "<col min=\"3\" max=\"3\" width=\"12\" customWidth=\"1\"/>" +
            "<col min=\"4\" max=\"4\" width=\"12\" customWidth=\"1\"/>" +
            "<col min=\"5\" max=\"5\" width=\"14\" customWidth=\"1\"/>" +
            "<col min=\"6\" max=\"6\" width=\"18\" customWidth=\"1\"/>" +
            "</cols>" +
            $"<sheetData>{rows}</sheetData>" +
            "<mergeCells count=\"2\">" +
            "<mergeCell ref=\"A1:F1\"/><mergeCell ref=\"A6:B6\"/>" +
            "</mergeCells>" +
            "<pageMargins left=\"0.5\" right=\"0.5\" top=\"0.6\" bottom=\"0.6\" header=\"0.3\" footer=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\" orientation=\"portrait\" scale=\"100\"/>" +
            "<printOptions gridLines=\"0\"/>";

        return RawXlsx.Build(new[] { new RawXlsxSheet("季度汇总", sheetXml) },
            new RawXlsxOptions(StylesXml: styles));
    }

    /// <summary>
    /// X2：阶段 3.2 样本——打印标题行 2 页重复、页眉页脚 &amp;P/&amp;N/&amp;A 代码、
    /// 行列标题（headings）、日期/货币（负数括号）/百分比数字格式与合计行。
    /// </summary>
    private static MemoryStream BuildX2Sheet()
    {
        string styles =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<numFmts count=\"3\">" +
            "<numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/>" +
            "<numFmt numFmtId=\"165\" formatCode=\"&quot;$&quot;#,##0.00_);(&quot;$&quot;#,##0.00)\"/>" +
            "<numFmt numFmtId=\"166\" formatCode=\"0.0%\"/>" +
            "</numFmts>" +
            "<fonts count=\"4\">" +
            "<font><sz val=\"10\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"14\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"10\"/><color rgb=\"FFFFFFFF\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"10\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "</fonts>" +
            "<fills count=\"4\">" +
            "<fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E79\"/></patternFill></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill>" +
            "</fills>" +
            "<borders count=\"3\">" +
            "<border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FFB4C6E7\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FFB4C6E7\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FFB4C6E7\"/></top>" +
            "<bottom style=\"thin\"><color rgb=\"FFB4C6E7\"/></bottom><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FFB4C6E7\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FFB4C6E7\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FFB4C6E7\"/></top>" +
            "<bottom style=\"medium\"><color rgb=\"FF1F4E79\"/></bottom><diagonal/></border>" +
            "</borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"11\">" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>" +
            "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"166\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"3\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"165\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "</cellXfs></styleSheet>";

        string T(string r, string text, int s = 4)
            => $"<c r=\"{r}\" t=\"inlineStr\" s=\"{s}\"><is><t>{text}</t></is></c>";
        string N(string r, string value, int s)
            => $"<c r=\"{r}\" s=\"{s}\"><v>{value}</v></c>";
        string RowXml(int r, double ht, params string[] cells)
            => $"<row r=\"{r}\" ht=\"{ht}\">{string.Concat(cells)}</row>";

        string[] products = { "企业服务套件", "云平台订阅", "数据分析服务", "安全审计模块", "技术支持服务" };
        var rows = new StringBuilder();
        rows.Append(RowXml(1, 22, T("A1", "XLSX 视觉基线样本 X2 · 打印标题、页眉页脚与数字格式", 1)));
        rows.Append(RowXml(2, 20,
            T("A2", "日期", 2), T("B2", "产品", 2), T("C2", "数量", 2),
            T("D2", "金额（美元）", 2), T("E2", "折扣率", 2)));
        double totalQty = 0, totalAmount = 0;
        for (int i = 0; i < 36; i++)
        {
            int row = 3 + i;
            int qty = 100 + i * 7;
            double amount = 1250.5 + i * 317.25;
            if (i % 6 == 5) amount = -amount; // 负金额显示括号
            double discount = (i % 4) * 0.05;
            totalQty += qty;
            totalAmount += amount;
            rows.Append(RowXml(row, 20,
                N($"A{row}", (45292 + i).ToString(), 3),
                T($"B{row}", products[i % products.Length]),
                N($"C{row}", qty.ToString(), 5),
                N($"D{row}", amount.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture), 6),
                N($"E{row}", discount.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture), 7)));
        }
        rows.Append(RowXml(39, 22,
            T("A39", "合计", 8), T("B39", "", 8),
            N("C39", totalQty.ToString("0"), 9),
            N("D39", totalAmount.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture), 10),
            T("E39", "", 8)));
        string sheetXml =
            "<sheetPr><pageSetUpPr fitToPage=\"0\"/></sheetPr>" +
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<cols>" +
            "<col min=\"1\" max=\"1\" width=\"14\" customWidth=\"1\"/>" +
            "<col min=\"2\" max=\"2\" width=\"18\" customWidth=\"1\"/>" +
            "<col min=\"3\" max=\"3\" width=\"12\" customWidth=\"1\"/>" +
            "<col min=\"4\" max=\"4\" width=\"18\" customWidth=\"1\"/>" +
            "<col min=\"5\" max=\"5\" width=\"12\" customWidth=\"1\"/>" +
            "</cols>" +
            $"<sheetData>{rows}</sheetData>" +
            "<mergeCells count=\"2\"><mergeCell ref=\"A1:E1\"/><mergeCell ref=\"A39:B39\"/></mergeCells>" +
            "<pageMargins left=\"0.6\" right=\"0.6\" top=\"0.7\" bottom=\"0.7\" header=\"0.3\" footer=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\" orientation=\"portrait\" scale=\"100\"/>" +
            "<printOptions gridLines=\"0\" headings=\"1\"/>" +
            "<headerFooter>" +
            "<oddHeader>&amp;L销售月报&amp;R第 &amp;P 页 / 共 &amp;N 页</oddHeader>" +
            "<oddFooter>&amp;C&amp;A · 第 &amp;P 页&amp;R共 &amp;N 页</oddFooter>" +
            "</headerFooter>";

        return RawXlsx.Build(new[] { new RawXlsxSheet("销售明细", sheetXml, PrintAreaRef: "销售明细!$A$1:$E$39") },
            new RawXlsxOptions(StylesXml: styles, DefinedNamesXml:
                "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">销售明细!$1:$2</definedName>"));
    }

    /// <summary>
    /// X3：阶段 3.3 样本——单元格图片（twoCellAnchor 锚定 F2:G4）、
    /// 条件格式（cellIs 高亮高销售额 + colorScale 三色达成率）与富文本纯文本拼接。
    /// </summary>
    private static MemoryStream BuildX3Sheet()
    {
        string styles =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<fonts count=\"4\">" +
            "<font><sz val=\"10\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"14\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"10\"/><color rgb=\"FFFFFFFF\"/><name val=\"Arial\"/></font>" +
            "<font><b/><sz val=\"10\"/><color rgb=\"FF1F4E79\"/><name val=\"Arial\"/></font>" +
            "</fonts>" +
            "<fills count=\"4\">" +
            "<fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E79\"/></patternFill></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill>" +
            "</fills>" +
            "<borders count=\"3\">" +
            "<border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FFB4C6E7\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FFB4C6E7\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FFB4C6E7\"/></top>" +
            "<bottom style=\"thin\"><color rgb=\"FFB4C6E7\"/></bottom><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FFB4C6E7\"/></left>" +
            "<right style=\"thin\"><color rgb=\"FFB4C6E7\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FFB4C6E7\"/></top>" +
            "<bottom style=\"medium\"><color rgb=\"FF1F4E79\"/></bottom><diagonal/></border>" +
            "</borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"11\">" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>" +
            "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"center\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"9\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"10\" fontId=\"0\" fillId=\"0\" borderId=\"1\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"left\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"3\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"9\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "<xf numFmtId=\"10\" fontId=\"3\" fillId=\"3\" borderId=\"2\" applyAlignment=\"1\">" +
            "<alignment horizontal=\"right\" vertical=\"center\"/></xf>" +
            "</cellXfs>" +
            "<dxfs count=\"1\"><dxf><font><color rgb=\"FF9C0006\"/></font>" +
            "<fill><patternFill patternType=\"solid\"><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf></dxfs>" +
            "</styleSheet>";

        string T(string r, string text, int s = 3)
            => $"<c r=\"{r}\" t=\"inlineStr\" s=\"{s}\"><is><t>{text}</t></is></c>";
        string N(string r, string value, int s)
            => $"<c r=\"{r}\" s=\"{s}\"><v>{value}</v></c>";
        string RowXml(int r, double ht, params string[] cells)
            => $"<row r=\"{r}\" ht=\"{ht}\">{string.Concat(cells)}</row>";
        string F(double v) => v.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture);

        string[] products = { "智能网关", "数据平台", "安全审计", "云存储", "分析服务", "运维托管", "边缘计算", "技术支持" };
        double[] sales = { 1200, 880, 760, 980, 1120, 640, 520, 910 };
        double[] rates = { 0.92, 0.78, 0.65, 0.85, 0.98, 0.55, 0.48, 0.74 };
        double[] yoy = { 0.125, -0.032, 0.058, 0.214, 0.335, -0.048, 0.017, 0.092 };
        string[] regions = { "华东", "华北", "华南", "华东", "西南", "华北", "华东", "华南" };

        var rows = new StringBuilder();
        rows.Append(RowXml(1, 24, T("A1", "XLSX 视觉基线样本 X3 · 图片与条件格式", 1)));
        rows.Append(RowXml(2, 20,
            T("A2", "产品", 2), T("B2", "销售额", 2), T("C2", "达成率", 2),
            T("D2", "同比", 2), T("E2", "区域", 2)));
        double totalSales = 0, totalRate = 0, totalYoy = 0;
        for (int i = 0; i < 8; i++)
        {
            int row = 3 + i;
            totalSales += sales[i];
            totalRate += rates[i];
            totalYoy += yoy[i];
            rows.Append(RowXml(row, 20,
                T($"A{row}", products[i]),
                N($"B{row}", F(sales[i]), 4),
                N($"C{row}", F(rates[i]), 5),
                N($"D{row}", F(yoy[i]), 6),
                T($"E{row}", regions[i])));
        }
        rows.Append(RowXml(11, 22,
            T("A11", "合计/平均", 7),
            N("B11", F(totalSales), 8),
            N("C11", F(totalRate / 8), 9),
            N("D11", F(totalYoy / 8), 10),
            T("E11", "—", 7)));

        string drawing =
            "<xdr:twoCellAnchor>" +
            "<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff>" +
            "<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
            "<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff>" +
            "<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"ChartImage\"/><xdr:cNvPicPr/></xdr:nvPicPr>" +
            "<xdr:blipFill><a:blip r:embed=\"rId1\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>" +
            "<xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>";

        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<cols>" +
            "<col min=\"1\" max=\"1\" width=\"14\" customWidth=\"1\"/>" +
            "<col min=\"2\" max=\"2\" width=\"11\" customWidth=\"1\"/>" +
            "<col min=\"3\" max=\"3\" width=\"10\" customWidth=\"1\"/>" +
            "<col min=\"4\" max=\"4\" width=\"10\" customWidth=\"1\"/>" +
            "<col min=\"5\" max=\"5\" width=\"10\" customWidth=\"1\"/>" +
            "<col min=\"6\" max=\"7\" width=\"9\" customWidth=\"1\"/>" +
            "</cols>" +
            $"<sheetData>{rows}</sheetData>" +
            "<mergeCells count=\"1\"><mergeCell ref=\"A1:G1\"/></mergeCells>" +
            "<conditionalFormatting sqref=\"B3:B10\">" +
            "<cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>900</formula></cfRule>" +
            "</conditionalFormatting>" +
            "<conditionalFormatting sqref=\"C3:C10\"><cfRule type=\"colorScale\" priority=\"2\">" +
            "<colorScale><cfvo type=\"min\"/><cfvo type=\"percentile\" val=\"50\"/><cfvo type=\"max\"/>" +
            "<color rgb=\"FFF8696B\"/><color rgb=\"FFFFEB84\"/><color rgb=\"FF63BE7B\"/>" +
            "</colorScale></cfRule></conditionalFormatting>" +
            "<pageMargins left=\"0.6\" right=\"0.6\" top=\"0.7\" bottom=\"0.7\" header=\"0.3\" footer=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\" orientation=\"portrait\" scale=\"100\"/>" +
            "<printOptions gridLines=\"0\"/>" +
            "<headerFooter><oddFooter>&amp;C&amp;A · 图片与条件格式样例</oddFooter></headerFooter>" +
            "<drawing r:id=\"rId1\"/>";

        return RawXlsx.Build(new[] { new RawXlsxSheet("经营看板", sheetXml) },
            new RawXlsxOptions(StylesXml: styles, DrawingXml: drawing,
                ImageBytes: ImageConversionTests.MakeRgbPng(16, 10)));
    }

    /// <summary>
    /// T1：阶段 4 纯文本样本——UTF-8 编码、中英文混排、英文按词折行、长 URL 强拆、
    /// 制表符多级缩进、空行保留、换页符（\f）强制分页与超过单页行数后的自动分页。
    /// </summary>
    public static MemoryStream BuildTxt(string sampleId)
    {
        if (sampleId != "T1")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知纯文本样本编号。");

        var sb = new StringBuilder();
        void L(string s = "") => sb.Append(s).Append('\n');

        L("Transtopdf 纯文本转换样本 T1");
        L("知识库文档归档 · 会议纪要");
        L("==================================================");
        L();
        L("时间：2026-12-28 14:00");
        L("地点：三楼会议室");
        L("记录人：小布");
        L("参会人：产品、研发、测试、运维");
        L();
        L("一、背景与目标");
        L();
        L("企业知识库需要把历史归档的纯文本资料（产品手册、会议纪要、运维日志）批量转换为 PDF，");
        L("以便统一归档与全文检索。本次评审确认纯文本转换的版式与编码处理要求如下：");
        L();
        L("1. 中英文混排默认可读：中文缺字时回退黑体，英文按原字体排版。");
        L("2. 长行自动折行：英文按单词边界换行，中文按字断行，超长 URL 按字符强制拆分。");
        L("3. 空行保留行距；默认 A4 纵向、四边 1 英寸页边距、五号（10.5pt）字号、1.5 倍行距。");
        L();
        L("二、编码支持");
        L();
        L("   编码          基本特征                        典型来源");
        L("   ------------  ------------------------------  --------------------");
        L("   UTF-8         带或不带 BOM 均可               现代编辑器默认编码");
        L("   UTF-16 LE     带 BOM（FF FE）                记事本“Unicode”");
        L("   GB18030       无 BOM，中文双字节              记事本“ANSI”（中文 Windows）");
        L("   UTF-32        带 BOM，四字节 NUL 垫位          少数跨平台工具");
        L();
        L("说明：无 BOM 的 UTF-16 按 NUL 字节分布启发式识别；极少数 GBK 字节序列恰好构成合法 UTF-8 时可能误判。");
        L();
        L("三、长行折行验证（英文按单词边界折行）");
        L();
        L("This paragraph is intentionally long to verify that English words wrap at word boundaries instead of being split in the middle of a word. When a single token is longer than the available line width -- such as https://intranet.example.com/knowledge-base/docs/reports/2026/annual-summary-final-v2.pdf -- it is broken down character by character so that no text is lost.");
        L();
        L("四、制表符与缩进");
        L();
        L("\t一级缩进（行首一个 Tab 制表位）");
        L("\t\t二级缩进（行首两个 Tab 制表位）");
        L("非缩进的普通正文行用于对照。");
        L();
        L("\f附录 A · 换页符（Form Feed）之后的新页，正文自页边距起排");
        L();
        L("A.1 自动分页验证：以下逐行列举，累计行数超过单页容量（44 行）后自动进入下一页。");
        for (int i = 1; i <= 50; i++)
            L($"第 {i:00} 条：纯文本自动分页测试行，用于验证行距与页间连续性。");

        byte[] bytes = new UTF8Encoding(false).GetBytes(sb.ToString());
        return new MemoryStream(bytes);
    }

    // ---------------- 阶段 5：图片样本 ----------------

    /// <summary>阶段 5 图片样本 I1：多图合并为一本 PDF（第 1 页横向 A4，第 2 页纵向 A4）。</summary>
    public static byte[][] BuildImages(string sampleId)
    {
        if (sampleId != "I1")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知图片样本编号。");
        return new[] { MakeCoverPng(420, 260), MakeChartPng(300, 420) };
    }

    /// <summary>合成"封面扫描件"：深蓝横幅 + 金色竖条 + 文本行占位条 + 底部页码条。</summary>
    private static byte[] MakeCoverPng(int width, int height)
    {
        byte[] rgb = new byte[width * height * 3];
        for (int y = 0; y < height; y++)
        {
            for (int x = 0; x < width; x++)
            {
                byte r = 250, g = 250, b = 248;
                if (y < 34) { r = 31; g = 78; b = 121; }
                else if (x < 10) { r = 191; g = 143; b = 0; }
                else if (y is >= 52 and < 66 && x is > 26 and < 300) { r = 70; g = 78; b = 88; }
                else if (y is >= 80 and < 88 && x is > 26 and < 380) { r = 150; g = 158; b = 168; }
                else if (y is >= 96 and < 104 && x is > 26 and < 360) { r = 150; g = 158; b = 168; }
                else if (y is >= 112 and < 120 && x is > 26 and < 390) { r = 150; g = 158; b = 168; }
                else if (y is >= 140 and < 196 && x is > 26 and < 394) { r = 210; g = 226; b = 240; }
                else if (y is >= 152 and < 184 && x is > 38 and < 382) { r = 47; g = 102; b = 144; }
                else if (y >= 236) { r = 228; g = 232; b = 236; }
                int i = (y * width + x) * 3;
                rgb[i] = r;
                rgb[i + 1] = g;
                rgb[i + 2] = b;
            }
        }
        return TestPng.EncodeRgb(width, height, rgb);
    }

    /// <summary>合成"纵向柱状图扫描件"：米色底、网格线、三组柱形与坐标轴。</summary>
    private static byte[] MakeChartPng(int width, int height)
    {
        byte[] rgb = new byte[width * height * 3];
        for (int y = 0; y < height; y++)
        {
            for (int x = 0; x < width; x++)
            {
                byte r = 252, g = 250, b = 244;
                // 网格线
                if ((y - 60) % 40 == 0 && x is >= 40 and <= 270) { r = 215; g = 212; b = 205; }
                if ((x - 40) % 46 == 0 && y is >= 60 and <= 340) { r = 226; g = 223; b = 216; }
                // 顶部标题条
                if (y is >= 18 and < 32 && x is > 40 and < 200) { r = 70; g = 78; b = 88; }
                // 柱形：起点 y=340，向上
                int bar = (x - 52) / 56;
                int barX = (x - 52) % 56;
                int barTop = bar switch { 0 => 260, 1 => 180, 2 => 120, 3 => 220, _ => 999 };
                if (bar is >= 0 and <= 3 && barX < 32 && y <= 340 && y >= barTop)
                {
                    (r, g, b) = bar switch
                    {
                        0 => ((byte)96, (byte)165, (byte)227),
                        1 => ((byte)255, (byte)176, (byte)87),
                        2 => ((byte)110, (byte)200, (byte)140),
                        _ => ((byte)226, (byte)120, (byte)110),
                    };
                }
                // 坐标轴
                if (x == 40 && y is >= 60 and <= 340) { r = 80; g = 84; b = 90; }
                else if (y == 340 && x is >= 40 and <= 270) { r = 80; g = 84; b = 90; }
                int i = (y * width + x) * 3;
                rgb[i] = r;
                rgb[i + 1] = g;
                rgb[i + 2] = b;
            }
        }
        return TestPng.EncodeRgb(width, height, rgb);
    }

    // ---------------- 阶段 6：Markdown 样本 ----------------

    /// <summary>
    /// M1：阶段 6 Markdown 样本——标题（一级带分隔线、二级、三级）、段落行内样式、无序/嵌套/有序/任务列表、
    /// 引用块、围栏代码块、跨页重复表头的 GFM 表格、本地 PNG 图片、分隔线与软换行。
    /// 图片引用 figure.png（测试时写入临时目录作为 imageBaseDirectory）。
    /// </summary>
    public static MemoryStream BuildMarkdown(string sampleId)
    {
        if (sampleId != "M1")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 Markdown 样本编号。");

        var sb = new StringBuilder();
        sb.AppendLine("# Transtopdf Markdown 转换样例");
        sb.AppendLine();
        sb.AppendLine("本样例覆盖 **粗体**、*斜体*、~~删除线~~、`行内代码` 与 [超链接](https://example.com/docs)，用于人工核对版式与字体。");
        sb.AppendLine("第二行软换行用来验证中英文混排：Markdown is converted to PDF fully in-process.");
        sb.AppendLine();
        sb.AppendLine("## 一、列表与引用");
        sb.AppendLine();
        sb.AppendLine("- 无序列表第一项：文字按可用宽度自动折行，续行与文本起点对齐，项目符号位于左侧。");
        sb.AppendLine("- 第二项包含嵌套列表：");
        sb.AppendLine("  - 子项 A：缩进一级，使用空心圆符号");
        sb.AppendLine("  - 子项 B：同样缩进一级");
        sb.AppendLine("- 第三项");
        sb.AppendLine();
        sb.AppendLine("3. 有序列表从 3 开始编号");
        sb.AppendLine("4. 有序列表第二项");
        sb.AppendLine();
        sb.AppendLine("- [ ] 待办：补充真实业务样本");
        sb.AppendLine("- [x] 已完成：TXT / 图片 / Markdown 转换");
        sb.AppendLine();
        sb.AppendLine("> 引用块：设计目标是覆盖 90% 常见 Markdown 文档，复杂语法按纯文本降级并记录告警。");
        sb.AppendLine();
        sb.AppendLine("## 二、代码块");
        sb.AppendLine();
        sb.AppendLine("```csharp");
        sb.AppendLine("// 全进程内解析，不调用任何外部转换工具");
        sb.AppendLine("var pages = new MarkdownLayoutEngine(document, fonts, warnings, options, dir).Layout();");
        sb.AppendLine("    // 缩进与空行原样保留");
        sb.AppendLine();
        sb.AppendLine("return PdfWriter.Write(pages);");
        sb.AppendLine("```");
        sb.AppendLine();
        sb.AppendLine("## 三、表格（跨页重复表头）");
        sb.AppendLine();
        sb.AppendLine("| 序号 | 能力 | 状态 | 说明 |");
        sb.AppendLine("|:---:|:---|:---:|:---|");
        for (int i = 1; i <= 30; i++)
        {
            string ability = (i % 5) switch
            {
                1 => "标题与段落",
                2 => "列表与引用",
                3 => "代码块",
                4 => "表格与对齐",
                _ => "链接与图片",
            };
            sb.AppendLine($"| {i} | {ability} | 完成 | 第 {i} 行用于验证表格跨页时重复表头与单元格边框 |");
        }
        sb.AppendLine();
        sb.AppendLine("![示意插图](figure.png)");
        sb.AppendLine();
        sb.AppendLine("---");
        sb.AppendLine();
        sb.AppendLine("### 结束语");
        sb.AppendLine();
        sb.AppendLine("以上为 Markdown 转换的常规能力覆盖；数学公式、HTML 块与脚注等低频语法列为未来扩展。");

        return new MemoryStream(new UTF8Encoding(false).GetBytes(sb.ToString()));
    }

    /// <summary>CSV 阶段视觉样本 C1：中英混排、引号内逗号与换行、"" 转义、长 URL 强拆、空字段与跨页重复表头。</summary>
    public static MemoryStream BuildCsv(string sampleId)
    {
        if (sampleId != "C1")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 CSV 样本编号。");

        var sb = new StringBuilder();
        sb.AppendLine("编号,姓名,部门,说明,参考链接");
        sb.AppendLine("1,张三,研发部,\"含逗号,与\"\"引号\"\"的备注\",https://example.com/docs");
        sb.AppendLine("2,李四,知识库,\"第一行说明\n第二行说明\",https://example.com/very/long/path/" + new string('a', 180));
        sb.AppendLine("3,Wang Wu,QA,,https://example.com/qa");
        for (int i = 4; i <= 48; i++)
        {
            string dept = i % 3 == 0 ? "产品部" : "研发部";
            string note = i % 4 == 0 ? $"第 {i} 条中文说明与 English 混排" : $"记录 {i} 常规说明";
            sb.AppendLine($"{i},测试用户{i},{dept},{note},https://example.com/record/{i}");
        }
        return new MemoryStream(new UTF8Encoding(false).GetBytes(sb.ToString()));
    }

    /// <summary>TSV 阶段视觉样本 C2：制表符分列，带引号文本按普通字符处理。</summary>
    public static MemoryStream BuildTsv(string sampleId)
    {
        if (sampleId != "C2")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 TSV 样本编号。");

        var sb = new StringBuilder();
        sb.AppendLine("编号\t姓名\t部门\t说明");
        sb.AppendLine("1\t\"带引号\"\t研发部\t引号在 TSV 中是普通字符");
        sb.AppendLine("2\t李四\t知识库\t中英混排 Tab Separated Values");
        for (int i = 3; i <= 20; i++)
            sb.AppendLine($"{i}\t用户{i}\t产品部\t第 {i} 行说明用于核对列宽与边框");
        return new MemoryStream(new UTF8Encoding(false).GetBytes(sb.ToString()));
    }

    /// <summary>ODT 阶段视觉样本 O1：标题大纲、样式与链接、列表、表格、内联图片、页眉页脚与跨页。</summary>
    public static MemoryStream BuildOdt(string sampleId)
    {
        if (sampleId != "O1")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 ODT 样本编号。");

        const string contentStyles =
            "<style:style style:name=\"H1\" style:family=\"paragraph\">" +
            "<style:text-properties fo:font-size=\"18pt\" fo:font-weight=\"bold\" fo:color=\"#1F3864\"/>" +
            "<style:paragraph-properties fo:margin-bottom=\"0.4cm\"/></style:style>" +
            "<style:style style:name=\"Em\" style:family=\"text\">" +
            "<style:text-properties fo:font-size=\"12pt\" fo:font-weight=\"bold\" fo:color=\"#C00000\"/></style:style>" +
            "<style:style style:name=\"Ctr\" style:family=\"paragraph\">" +
            "<style:paragraph-properties fo:text-align=\"center\" fo:margin-top=\"0.2cm\"/></style:style>" +
            "<style:style style:name=\"CellH\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:background-color=\"#E8EEF7\" fo:border=\"0.5pt solid #99AABB\"/>" +
            "<style:text-properties fo:font-weight=\"bold\"/></style:style>" +
            "<style:style style:name=\"Cell\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:border=\"0.5pt solid #99AABB\"/></style:style>" +
            "<style:style style:name=\"Col1\" style:family=\"table-column\">" +
            "<style:table-column-properties style:column-width=\"3cm\"/></style:style>";

        var body = new StringBuilder();
        body.Append("<text:h text:style-name=\"H1\" text:outline-level=\"1\">OpenDocument 转换样例</text:h>");
        body.Append("<text:p>本样例验证 <text:span text:style-name=\"Em\">加粗红字</text:span> 与中英混排 English 正文，" +
                    "以及 <text:a xlink:href=\"https://example.com\">超链接</text:a>。</text:p>");
        body.Append("<text:list>" +
                    "<text:list-item><text:p>列表第一项：标题大纲</text:p></text:list-item>" +
                    "<text:list-item><text:p>列表第二项：表格与图片</text:p></text:list-item>" +
                    "<text:list-item><text:p>列表第三项：页眉页脚与页码</text:p></text:list-item></text:list>");
        body.Append("<table:table table:name=\"能力表\">" +
                    "<table:table-column table:style-name=\"Col1\" table:number-columns-repeated=\"3\"/>" +
                    "<table:table-header-rows><table:table-row>" +
                    "<table:table-cell table:style-name=\"CellH\"><text:p>格式</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"CellH\"><text:p>状态</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"CellH\"><text:p>备注</text:p></table:table-cell>" +
                    "</table:table-row></table:table-header-rows>" +
                    "<table:table-row>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>ODT</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>已完成</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>文字处理</text:p></table:table-cell></table:table-row>" +
                    "<table:table-row>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>ODS</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>已完成</text:p></table:table-cell>" +
                    "<table:table-cell table:style-name=\"Cell\"><text:p>电子表格</text:p></table:table-cell></table:table-row>" +
                    "</table:table>");
        body.Append("<text:p text:style-name=\"Ctr\">内联插图<draw:frame svg:width=\"4cm\" svg:height=\"2cm\">" +
                    "<draw:image xlink:href=\"Pictures/sample.png\"/></draw:frame></text:p>");
        for (int i = 1; i <= 45; i++)
            body.Append($"<text:p>正文段落 {i}：用于验证 ODT 自动分页、页眉页脚与页码字段连续性。</text:p>");

        const string stylesXml =
            "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">" +
            "<style:header><text:p>Transtopdf · ODT 视觉基线</text:p></style:header>" +
            "<style:footer><text:p text:style-name=\"FC\">第 <text:page-number/> 页 / 共 <text:page-count/> 页</text:p></style:footer>" +
            "</style:master-page>";
        const string stylesAuto =
            "<style:style style:name=\"FC\" style:family=\"paragraph\">" +
            "<style:paragraph-properties fo:text-align=\"center\"/></style:style>";

        return RawOdf.Build("application/vnd.oasis.opendocument.text",
            RawOdf.WrapContent("<office:text>" + body + "</office:text>", contentStyles),
            RawOdf.WrapStyles(automaticStyles: RawOdf.A4PageLayout + stylesAuto, masterStyles: stylesXml),
            new Dictionary<string, byte[]> { ["Pictures/sample.png"] = ImageConversionTests.MakeRgbPng(48, 24) });
    }

    /// <summary>ODS 阶段视觉样本 O2：列宽自动分配、单元格样式与数字类型、合并单元格与跨页重复表头。</summary>
    public static MemoryStream BuildOds(string sampleId)
    {
        if (sampleId != "O2")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 ODS 样本编号。");

        const string auto =
            "<style:style style:name=\"ceH\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:background-color=\"#DCE6F5\" fo:border=\"0.5pt solid #7F9DB9\"/>" +
            "<style:text-properties fo:font-weight=\"bold\" fo:text-align=\"center\"/></style:style>" +
            "<style:style style:name=\"ce\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:border=\"0.5pt solid #B0BEC8\"/></style:style>" +
            "<style:style style:name=\"ceNum\" style:family=\"table-cell\">" +
            "<style:table-cell-properties fo:border=\"0.5pt solid #B0BEC8\"/>" +
            "<style:paragraph-properties fo:text-align=\"end\"/></style:style>";

        var sheet = new StringBuilder("<office:spreadsheet><table:table table:name=\"销售明细\" table:header-rows=\"repeat\">" +
                                      "<table:table-column table:number-columns-repeated=\"4\"/>" +
                                      "<table:table-header-rows><table:table-row>" +
                                      "<table:table-cell table:style-name=\"ceH\"><text:p>编号</text:p></table:table-cell>" +
                                      "<table:table-cell table:style-name=\"ceH\"><text:p>品名</text:p></table:table-cell>" +
                                      "<table:table-cell table:style-name=\"ceH\"><text:p>金额</text:p></table:table-cell>" +
                                      "<table:table-cell table:style-name=\"ceH\"><text:p>占比</text:p></table:table-cell>" +
                                      "</table:table-row></table:table-header-rows>");
        for (int i = 1; i <= 45; i++)
        {
            sheet.Append("<table:table-row>" +
                         $"<table:table-cell table:style-name=\"ce\"><text:p>{i}</text:p></table:table-cell>" +
                         $"<table:table-cell table:style-name=\"ce\"><text:p>商品 {i} 中文 English</text:p></table:table-cell>" +
                         $"<table:table-cell table:style-name=\"ceNum\" office:value-type=\"float\" office:value=\"{i * 12.5}\"/>" +
                         $"<table:table-cell table:style-name=\"ceNum\" office:value-type=\"percentage\" office:value=\"{(i % 10) / 10.0}\"/>" +
                         "</table:table-row>");
        }
        sheet.Append("</table:table></office:spreadsheet>");

        return RawOdf.Build("application/vnd.oasis.opendocument.spreadsheet",
            RawOdf.WrapContent(sheet.ToString()),
            RawOdf.WrapStyles(automaticStyles: RawOdf.A4PageLayout + auto));
    }

    /// <summary>ODP 阶段视觉样本 O3：两张 28×21cm 幻灯片、母版背景、标题/文本框/矩形/图片/链接。</summary>
    public static MemoryStream BuildOdp(string sampleId)
    {
        if (sampleId != "O3")
            throw new ArgumentOutOfRangeException(nameof(sampleId), sampleId, "未知 ODP 样本编号。");

        const string styles =
            "<style:page-layout style:name=\"pm1\">" +
            "<style:page-layout-properties fo:page-width=\"28cm\" fo:page-height=\"21cm\"/>" +
            "</style:page-layout>" +
            "<style:style style:name=\"dp1\" style:family=\"drawing-page\">" +
            "<style:drawing-page-properties draw:fill=\"solid\" draw:fill-color=\"#F4F7FC\"/></style:style>" +
            "<style:style style:name=\"grTitle\" style:family=\"graphic\">" +
            "<style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#1F3864\"/>" +
            "<style:text-properties fo:font-size=\"22pt\" fo:font-weight=\"bold\" fo:color=\"#FFFFFF\"/>" +
            "<style:paragraph-properties fo:text-align=\"center\"/></style:style>" +
            "<style:style style:name=\"grBox\" style:family=\"graphic\">" +
            "<style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#FFFFFF\" " +
            "svg:stroke-color=\"#7F9DB9\" svg:stroke-width=\"0.75pt\"/>" +
            "<style:text-properties fo:font-size=\"14pt\"/></style:style>";

        const string body =
            "<office:presentation>" +
            "<draw:page draw:name=\"第1页\">" +
            "<draw:rect svg:x=\"1.5cm\" svg:y=\"1.2cm\" svg:width=\"25cm\" svg:height=\"2.4cm\" draw:style-name=\"grTitle\">" +
            "<text:p>Transtopdf · ODP 视觉样例</text:p></draw:rect>" +
            "<draw:frame svg:x=\"1.5cm\" svg:y=\"4.5cm\" svg:width=\"14cm\" svg:height=\"9cm\" draw:style-name=\"grBox\">" +
            "<draw:text-box><text:p>第一页正文：标题、文本框与中文 English 混排。</text:p>" +
            "<text:p><text:a xlink:href=\"https://example.com\">项目主页链接</text:a></text:p>" +
            "<text:p>验证母版背景、形状填充与超链接注释。</text:p></draw:text-box></draw:frame>" +
            "<draw:frame svg:x=\"17cm\" svg:y=\"5cm\" svg:width=\"9cm\" svg:height=\"7cm\">" +
            "<draw:image xlink:href=\"Pictures/odp.png\"/></draw:frame>" +
            "</draw:page>" +
            "<draw:page draw:name=\"第2页\">" +
            "<draw:frame svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"24cm\" svg:height=\"2cm\" draw:style-name=\"grBox\">" +
            "<draw:text-box><text:p>第二页：形状与跨页一致性</text:p></draw:text-box></draw:frame>" +
            "<draw:rect svg:x=\"2cm\" svg:y=\"6cm\" svg:width=\"10cm\" svg:height=\"6cm\" draw:style-name=\"grBox\">" +
            "<text:p>左矩形</text:p></draw:rect>" +
            "<draw:rect svg:x=\"15cm\" svg:y=\"6cm\" svg:width=\"10cm\" svg:height=\"6cm\" draw:style-name=\"grBox\">" +
            "<text:p>右矩形</text:p></draw:rect>" +
            "</draw:page></office:presentation>";

        return RawOdf.Build("application/vnd.oasis.opendocument.presentation",
            RawOdf.WrapContent(body),
            RawOdf.WrapStyles(automaticStyles: styles,
                masterStyles: "<style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\" draw:style-name=\"dp1\"/>"),
            new Dictionary<string, byte[]> { ["Pictures/odp.png"] = ImageConversionTests.MakeRgbPng(120, 80) });
    }
}

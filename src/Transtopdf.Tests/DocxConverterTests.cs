using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Transtopdf.Core;
using Xunit;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class DocxConverterTests
{
    private readonly PdfiumFixture _pdfium;
    public DocxConverterTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void Convert_BasicTextAndStyles_ExtractsChineseAndSubsetsFont()
    {
        string body = BuildChineseSample(320);
        using var docx = new DocxBuilder()
            .AddParagraph("中文转换标题", p => p.Justification = new Justification { Val = JustificationValues.Center },
                r => { r.Bold = new Bold(); r.FontSize = new FontSize { Val = "32" }; })
            .AddParagraph(body)
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("中文转换标题", text);
        Assert.Equal(PdfiumHelper.RemoveWhitespace(body),
            PdfiumHelper.RemoveWhitespace(text.Replace("中文转换标题", "")));
        long fontBytes = PdfiumHelper.ExtractFontStreamLengths(pdf.ToArray()).Sum();
        Assert.True(fontBytes < 300 * 1024, $"中文子集字体流应小于 300 KB，实际 {fontBytes} B。");
    }

    [Fact]
    public void Convert_MultiPageWithHeaderFooter_EvaluatesPageFields()
    {
        var builder = new DocxBuilder();
        builder.AddHeader("文档页眉");
        builder.AddFooterWithPageField();
        for (int i = 0; i < 90; i++)
            builder.AddParagraph($"第{i + 1}段：这是一段用于验证自动分页与页码域的中文正文内容。");

        using var docx = builder.Build();
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.True(pageCount >= 2, $"预期至少 2 页，实际 {pageCount} 页。");
        Assert.Contains("文档页眉", text);
        Assert.Contains("第1段", text);
        Assert.Contains("第90段", text);
        Assert.Contains("共", text);
    }

    [Fact]
    public void Convert_LineSpacingAtLeast_TreatsValueAsTwipsMinimum()
    {
        // w:line="285" lineRule="atLeast" 表示最小行高 14.25pt，不是 14.25 倍行距；
        // 40 行短文本应能排进 1 页（曾误按倍数计算导致 22 页）。
        var builder = new DocxBuilder();
        for (int i = 0; i < 40; i++)
            builder.AddParagraph($"行{i}", p => p.SpacingBetweenLines =
                new SpacingBetweenLines { Line = "285", LineRule = LineSpacingRuleValues.AtLeast });

        using var docx = builder.Build();
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("行39", text);
    }

    [Fact]
    public void Convert_LineSpacingExact_UsesFixedPointHeight()
    {
        // 固定行高 30pt（line="600" exact），40 行需 1200pt，必然超过一页。
        var builder = new DocxBuilder();
        for (int i = 0; i < 40; i++)
            builder.AddParagraph($"行{i}", p => p.SpacingBetweenLines =
                new SpacingBetweenLines { Line = "600", LineRule = LineSpacingRuleValues.Exact });

        using var docx = builder.Build();
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.True(pageCount >= 2, $"固定行高 30pt × 40 行应至少 2 页，实际 {pageCount} 页。");
        Assert.Contains("行39", text);
    }

    [Fact]
    public void Parse_Numbering_ReadsAbstractNumAndNum()
    {
        using var docx = new DocxBuilder()
            .AddNumbering()
            .AddParagraph("列表项一", p => p.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 }))
            .Build();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, new ConversionOptions());
        Assert.True(model.Numbering.NumToAbstract.TryGetValue(1, out int abstractId),
            "未能解析 numId=1 到 abstractNumId 的映射。");
        Assert.True(model.Numbering.AbstractNums.TryGetValue(abstractId, out var levels));
        Assert.True(levels.TryGetValue(0, out var level));
        Assert.Equal("%1.", level.LevelText);
        Assert.Equal("decimal", level.NumberFormat);
    }

    [Fact]
    public void Convert_TableAndNumbering_ExtractsCellsAndMarkers()
    {
        using var docx = new DocxBuilder()
            .AddNumbering()
            .AddParagraph("列表项一", p => p.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 }))
            .AddParagraph("列表项二", p => p.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 }))
            .AddSimpleTable()
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("列表项一", text);
        Assert.Contains("列表项二", text);
        Assert.Contains("1.", text);
        Assert.Contains("2.", text);
        Assert.Contains("表头甲", text);
        Assert.Contains("单元格乙", text);
    }

    [Fact]
    public void Layout_TocCache_ProducesNonZeroGlyphs()
    {
        using var docx = new DocxBuilder().AddTocFieldWithCache("目录条目一").Build();
        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        var pages = new Transtopdf.Docx.LayoutEngine(model, options, fonts).Layout();
        var texts = pages.SelectMany(p => p.Commands).OfType<DrawTextCommand>().ToList();
        Assert.NotEmpty(texts);
        Assert.All(texts, t => Assert.True(t.Glyphs.Any(g => g.GlyphId != 0),
            $"字体={t.Font.FamilyName}, GIDs={string.Join(",", t.Glyphs.Select(g => g.GlyphId))}, " +
            $"Unicode={string.Join(",", t.Glyphs.Select(g => g.Unicode))}"));
        Assert.Equal("目录条目一", string.Concat(texts.Select(t => t.Text)));
    }

    [Fact]
    public void Convert_TocFieldCache_RendersCachedResultOnce()
    {
        using var docx = new DocxBuilder()
            .AddTocFieldWithCache("目录条目一")
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("目录条目一", text);
        Assert.Equal(1, CountOccurrences(text, "目录条目一"));
    }

    [Fact]
    public void Convert_UnsupportedDrawing_HonorsFallbackPolicy()
    {
        using var docx = new DocxBuilder()
            .AddParagraph("正文前")
            .AddDrawingPlaceholder()
            .AddParagraph("正文后")
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("正文前", text);
        Assert.Contains("正文后", text);
        Assert.Contains("[drawing]", text);

        using var pdf2 = new MemoryStream();
        Assert.Throws<ConversionException>(() => DocxConverter.Convert(docx, pdf2,
            new ConversionOptions { ImageFallback = ImageFallbackPolicy.Throw }));
    }

    private static string BuildChineseSample(int uniqueCount)
    {
        var candidate = new StringBuilder();
        for (int cp = 0x4E00; cp <= 0x9FA5; cp++) candidate.Append((char)cp);
        string fontPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "simhei.ttf");
        byte[] data = File.ReadAllBytes(fontPath);
        var glyphs = Transtopdf.Core.HarfBuzzNative.ShapeOnce(data, 0, candidate.ToString());
        var seen = new HashSet<uint>();
        var sb = new StringBuilder();
        foreach (var g in glyphs)
        {
            if (g.GlyphId == 0 || g.Unicode == 0) continue;
            if (seen.Add(g.Unicode)) sb.Append((char)g.Unicode);
            if (seen.Count >= uniqueCount) break;
        }
        return sb.ToString();
    }

    private static int CountOccurrences(string haystack, string needle)
    {
        int count = 0, index = 0;
        while ((index = haystack.IndexOf(needle, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += needle.Length;
        }
        return count;
    }

    /// <summary>用 OpenXml SDK 构造最小但结构完整的 DOCX 样本。</summary>
    private sealed class DocxBuilder
    {
        private readonly MemoryStream _stream = new();
        private readonly WordprocessingDocument _package;
        private readonly MainDocumentPart _main;
        private readonly Body _body;
        private HeaderPart? _headerPart;
        private FooterPart? _footerPart;
        private NumberingDefinitionsPart? _numberingPart;
        private readonly List<(string Type, string Id)> _references = new();

        public DocxBuilder()
        {
            _package = WordprocessingDocument.Create(_stream, WordprocessingDocumentType.Document);
            _main = _package.AddMainDocumentPart();
            _main.Document = new Document();
            _body = _main.Document.AppendChild(new Body())!;
        }

        public DocxBuilder AddParagraph(string text, Action<ParagraphProperties>? configureParagraph = null,
            Action<RunProperties>? configureRun = null)
        {
            var p = _body.AppendChild(new Paragraph())!;
            if (configureParagraph is not null)
            {
                var pPr = p.AppendChild(new ParagraphProperties())!;
                configureParagraph(pPr);
            }
            var r = p.AppendChild(new Run())!;
            if (configureRun is not null)
            {
                var rPr = r.AppendChild(new RunProperties())!;
                configureRun(rPr);
            }
            r.AppendChild(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            return this;
        }

        public DocxBuilder AddHeader(string text)
        {
            _headerPart = _main.AddNewPart<HeaderPart>();
            _headerPart.Header = new Header(new Paragraph(new Run(new Text(text))));
            _references.Add(("default", _main.GetIdOfPart(_headerPart)));
            return this;
        }

        public DocxBuilder AddFooterWithPageField()
        {
            _footerPart = _main.AddNewPart<FooterPart>();
            var p = new Paragraph();
            p.AppendChild(new Run(new Text("第 ")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
            p.AppendChild(new Run(new FieldCode(" PAGE ")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            p.AppendChild(new Run(new Text("1")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            p.AppendChild(new Run(new Text(" 页 / 共 ")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
            p.AppendChild(new Run(new FieldCode(" NUMPAGES ")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            p.AppendChild(new Run(new Text("1")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            p.AppendChild(new Run(new Text(" 页")));
            _footerPart.Footer = new Footer(p);
            _references.Add(("footer", _main.GetIdOfPart(_footerPart)));
            return this;
        }

        public DocxBuilder AddNumbering()
        {
            _numberingPart = _main.AddNewPart<NumberingDefinitionsPart>();
            _numberingPart.Numbering = new Numbering(
                new AbstractNum(new MultiLevelType { Val = MultiLevelValues.SingleLevel },
                    new Level(
                        new StartNumberingValue { Val = 1 },
                        new NumberingFormat { Val = NumberFormatValues.Decimal },
                        new LevelText { Val = "%1." },
                        new LevelJustification { Val = LevelJustificationValues.Left },
                        new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                    { LevelIndex = 0 })
                { AbstractNumberId = 0 },
                new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 });
            return this;
        }

        public DocxBuilder AddSimpleTable()
        {
            var table = new Table();
            var tblPr = table.AppendChild(new TableProperties())!;
            tblPr.AppendChild(new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 8 },
                new BottomBorder { Val = BorderValues.Single, Size = 8 },
                new LeftBorder { Val = BorderValues.Single, Size = 8 },
                new RightBorder { Val = BorderValues.Single, Size = 8 },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 8 },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 8 }));
            table.AppendChild(new TableGrid(
                new GridColumn { Width = "4680" }, new GridColumn { Width = "4680" }));

            var header = table.AppendChild(new TableRow())!;
            header.AppendChild(new TableRowProperties(new TableHeader()));
            header.AppendChild(MakeCell("表头甲", shading: "E0E0E0"));
            header.AppendChild(MakeCell("表头乙", shading: "E0E0E0"));

            var row = table.AppendChild(new TableRow())!;
            row.AppendChild(MakeCell("单元格甲"));
            row.AppendChild(MakeCell("单元格乙"));
            _body.AppendChild(table);
            return this;
        }

        public DocxBuilder AddTocFieldWithCache(string entry)
        {
            var p = _body.AppendChild(new Paragraph())!;
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
            p.AppendChild(new Run(new FieldCode(" TOC \\o \"1-3\" \\h \\z \\u ")));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            p.AppendChild(new Run(new Text(entry)));
            p.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            return this;
        }

        public DocxBuilder AddDrawingPlaceholder()
        {
            var p = _body.AppendChild(new Paragraph())!;
            var r = p.AppendChild(new Run())!;
            r.AppendChild(new Drawing());
            return this;
        }

        private static TableCell MakeCell(string text, string? shading = null)
        {
            var cell = new TableCell();
            var tcPr = cell.AppendChild(new TableCellProperties())!;
            if (shading is not null)
                tcPr.AppendChild(new Shading { Fill = shading, Val = ShadingPatternValues.Clear });
            cell.AppendChild(new Paragraph(new Run(new Text(text))));
            return cell;
        }

        public MemoryStream Build()
        {
            var sectPr = new SectionProperties(
                new PageSize { Width = 11906, Height = 16838 },
                new PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 });
            foreach (var (type, id) in _references)
            {
                if (type == "footer")
                    sectPr.AppendChild(new FooterReference { Type = HeaderFooterValues.Default, Id = id });
                else
                    sectPr.AppendChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = id });
            }
            _body.AppendChild(sectPr);
            _main.Document!.Save();
            _package.Dispose();
            _stream.Position = 0;
            return _stream;
        }
    }
}

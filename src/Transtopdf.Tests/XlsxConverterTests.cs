using System.Text;
using Transtopdf.Core;
using Transtopdf.Xlsx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 3.1–3.3 XLSX 解析与布局测试：工作表顺序/隐藏、单元格类型与共享字符串富文本、
/// 样式表（fillId 0/1 保留、边框/字体/对齐/换行）、列宽行高公式与 PDF 坐标、
/// 合并单元格、分页与缩放、打印区域/打印标题/页眉页脚、数字格式、图片锚点与条件格式及安全上限。
/// </summary>
[Collection("Pdfium")]
public sealed class XlsxConverterTests
{
    private const string X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static string Styles(string fonts, string fills, string borders, string cellXfs,
        string numFmts = "", string dxfs = "")
        => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
           $"<styleSheet xmlns=\"{X}\">{numFmts}{fonts}{fills}{borders}{cellXfs}{dxfs}</styleSheet>";

    private static string DefaultFonts(string name = "Arial", double size = 11)
        => $"<fonts count=\"1\"><font><sz val=\"{size}\"/><name val=\"{name}\"/></font></fonts>";

    private static string DefaultFills()
        => "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>" +
           "<fill><patternFill patternType=\"gray125\"/></fill></fills>";

    private static string DefaultBorders()
        => "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>";

    private static string CellXfs(params string[] xfs)
        => $"<cellXfs count=\"{xfs.Length}\">{string.Concat(xfs)}</cellXfs>";

    private static string SheetData(params string[] rows)
        => $"<sheetData>{string.Concat(rows)}</sheetData>";

    private static string Row(int index, params string[] cells)
        => $"<row r=\"{index}\">{string.Concat(cells)}</row>";

    private static string TextCell(string reference, string text, int style = 0)
        => $"<c r=\"{reference}\" t=\"inlineStr\" s=\"{style}\"><is><t>{text}</t></is></c>";

    private static string NumberCell(string reference, string value, int style = 0)
        => $"<c r=\"{reference}\" s=\"{style}\"><v>{value}</v></c>";

    private static (WorkbookModel Model, List<PdfPage> Pages, WarningSink Warnings) ParseAndLayout(
        MemoryStream xlsx, ConversionOptions? options = null)
    {
        xlsx.Position = 0;
        options ??= new ConversionOptions();
        var warnings = new WarningSink();
        var model = XlsxParser.Parse(xlsx, options, warnings);
        using var fonts = new FontResolver(options);
        var layout = new XlsxLayoutEngine(model, fonts, warnings);
        return (model, layout.Layout().ToList(), warnings);
    }

    [Fact]
    public void Convert_TwoSheets_HiddenSkippedAndPdfiumExtractsText()
    {
        string sheetXml = "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, TextCell("A1", "XLSX 第一页"), NumberCell("B1", "2026")));
        string hiddenXml = SheetData(Row(1, TextCell("A1", "隐藏工作表内容")));

        using var xlsx = RawXlsx.Build(new[]
        {
            new RawXlsxSheet("数据", sheetXml),
            new RawXlsxSheet("隐藏", hiddenXml, Hidden: true),
        });
        using var pdf = new MemoryStream();
        XlsxConverter.Convert(xlsx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        string compact = PdfiumHelper.RemoveWhitespace(text);
        Assert.Contains("XLSX第一页", compact);
        Assert.Contains("2026", compact);
        Assert.DoesNotContain("隐藏工作表内容", compact);
        Assert.True(PdfiumHelper.ExtractFontStreamLengths(bytes).Sum() > 0);
    }

    [Fact]
    public void Parse_SharedStringsRichTextInlineBooleanErrorAndFormulaCache()
    {
        string sst =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            $"<sst xmlns=\"{X}\" count=\"1\" uniqueCount=\"1\">" +
            "<si><r><t>富文本</t></r><r><t xml:space=\"preserve\"> 拼接</t></r></si>" +
            "</sst>";
        string sheetXml = SheetData(
            Row(1,
                "<c r=\"A1\" t=\"s\"><v>0</v></c>",
                "<c r=\"B1\" t=\"inlineStr\"><is><r><t>行内</t></r><r><t>文字</t></r></is></c>",
                "<c r=\"C1\" t=\"b\"><v>1</v></c>",
                "<c r=\"D1\" t=\"e\"><v>#DIV/0!</v></c>"),
            Row(2, "<c r=\"A2\"><f>1+1</f></c>", NumberCell("B2", "3.5")));

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(SharedStringsXml: sst));
        var (model, _, warnings) = ParseAndLayout(xlsx);
        var sheet = Assert.Single(model.Sheets);
        Assert.Equal("富文本 拼接", sheet.Cells[(1, 1)].Text);
        Assert.Equal("行内文字", sheet.Cells[(1, 2)].Text);
        Assert.Equal("TRUE", sheet.Cells[(1, 3)].Text);
        Assert.Equal("#DIV/0!", sheet.Cells[(1, 4)].Text);
        Assert.Equal(string.Empty, sheet.Cells[(2, 1)].Text);
        Assert.True(sheet.Cells[(2, 2)].IsNumber);
        Assert.Equal(3.5, sheet.Cells[(2, 2)].NumberValue);
        Assert.Contains(warnings.Items, w => w.Contains("公式缺少缓存值"));
    }

    [Fact]
    public void Parse_FillId0And1AreReserved_SolidFillStartsAtTwo()
    {
        string styles = Styles(
            DefaultFonts(),
            "<fills count=\"3\">" +
            "<fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E79\"/></patternFill></fill>" +
            "</fills>",
            DefaultBorders(),
            CellXfs(
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"1\" borderId=\"0\"/>",
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"2\" borderId=\"0\"/>"));
        string sheetXml = SheetData(Row(1,
            TextCell("A1", "无", 0), TextCell("B1", "保留", 1), TextCell("C1", "蓝色", 2)));

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (model, pages, _) = ParseAndLayout(xlsx);
        Assert.Null(model.Styles.CellXfs[0].Fill);
        Assert.Null(model.Styles.CellXfs[1].Fill);
        Assert.Equal(new PdfColor(0x1F, 0x4E, 0x79), model.Styles.CellXfs[2].Fill);

        var fills = pages[0].Commands.OfType<DrawRectangleCommand>()
            .Where(c => c.Fill.HasValue).ToList();
        Assert.Single(fills);
        Assert.Equal(new PdfColor(0x1F, 0x4E, 0x79), fills[0].Fill!.Value);
    }

    [Fact]
    public void Layout_ColumnWidthAndRowHeight_MatchExcelFormulaAndPdfCoordinates()
    {
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<cols><col min=\"1\" max=\"1\" width=\"8.43\" customWidth=\"1\"/></cols>" +
            SheetData(
                Row(1, TextCell("A1", "第一格"), TextCell("B1", "第二格")),
                Row(2, TextCell("A2", "下一行")));
        using var xlsx = RawXlsx.Build(sheetXml);
        var (_, pages, _) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();

        var a1 = Assert.Single(texts, t => t.Text == "第一格");
        var b1 = Assert.Single(texts, t => t.Text == "第二格");
        var a2 = Assert.Single(texts, t => t.Text == "下一行");

        double leftMargin = 0.7 * 72;      // 50.4
        double defaultColWidthPt = 48;     // 8.43 字符 ≈ 64 px = 48 pt
        Assert.Equal(leftMargin + 2, a1.X, 2); // 单元格左右内边距 2pt
        Assert.Equal(leftMargin + defaultColWidthPt + 2, b1.X, 2);
        Assert.Equal(a1.X, a2.X, 2);
        Assert.True(a2.BaselineY < a1.BaselineY - 14, "PDF 坐标 Y 向上，第二行基线应低于第一行。");
        Assert.Equal(15, a1.BaselineY - a2.BaselineY, 1);
    }

    [Fact]
    public void Layout_Styles_BordersFontAlignmentAndWrapText()
    {
        double leftMargin = 0.7 * 72;
        string styles = Styles(
            "<fonts count=\"2\">" +
            "<font><sz val=\"11\"/><name val=\"Arial\"/></font>" +
            "<font><b/><u/><sz val=\"14\"/><color rgb=\"FFC00000\"/><name val=\"Arial\"/></font>" +
            "</fonts>",
            "<fills count=\"3\">" +
            "<fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill>" +
            "</fills>",
            "<borders count=\"2\">" +
            "<border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left style=\"thin\"><color rgb=\"FF000000\"/></left>" +
            "<right style=\"medium\"><color rgb=\"FF000000\"/></right>" +
            "<top style=\"thin\"><color rgb=\"FF000000\"/></top>" +
            "<bottom style=\"thin\"><color rgb=\"FF000000\"/></bottom><diagonal/></border>" +
            "</borders>",
            CellXfs(
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" applyAlignment=\"1\">" +
                "<alignment horizontal=\"center\" vertical=\"center\" wrapText=\"1\"/></xf>"));
        string sheetXml =
            "<cols><col min=\"1\" max=\"1\" width=\"10\" customWidth=\"1\"/></cols>" +
            "<sheetData><row r=\"1\" ht=\"80\">" + TextCell("A1", "长文本自动换行居中对齐内容", 1) + "</row></sheetData>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var page = pages[0];
        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        Assert.True(texts.Count >= 2, "wrapText 应产生多行文本");
        Assert.All(texts, t =>
        {
            Assert.Equal(new PdfColor(0xC0, 0x00, 0x00), t.Color);
            Assert.Equal(14, t.FontSize, 2);
        });
        Assert.Contains(page.Commands, c => c is DrawRectangleCommand r && r.Fill == new PdfColor(0xD9, 0xE1, 0xF2));
        var lines = page.Commands.OfType<DrawLineCommand>().ToList();
        Assert.Contains(lines, c => c.StrokeWidth >= 1.4); // medium 右边框
        Assert.True(lines.Count >= 4, "四边边框与下划线/删除线应绘制。");
        double lineWidth = 10 * 7 + 5; // 75 px = 56.25 pt
        Assert.True(texts[0].X > leftMargin, "居中对齐起点应大于单元格左边距。");
        Assert.True(texts[0].X + 28 < leftMargin + lineWidth * 0.75);
    }

    [Fact]
    public void Layout_MergedCell_DrawsContentOnceAndSpansFill()
    {
        string styles = Styles(
            DefaultFonts(),
            "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill>" +
            "<fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill></fills>",
            DefaultBorders(),
            CellXfs("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"2\" borderId=\"0\"/>"));
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, TextCell("A1", "合并标题", 0))) +
            "<mergeCells count=\"1\"><mergeCell ref=\"A1:C1\"/></mergeCells>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Single(texts);
        Assert.Equal("合并标题", texts[0].Text);

        var fill = Assert.Single(pages[0].Commands.OfType<DrawRectangleCommand>(), r => r.Fill.HasValue);
        Assert.Equal(3 * 48, fill.Width, 2); // 合并 3 列，每列 48 pt
        Assert.Equal(15, fill.Height, 2);
    }

    [Fact]
    public void Layout_HiddenRowsAndColumns_ProduceNoCellContent()
    {
        string sheetXml =
            "<cols><col min=\"2\" max=\"2\" width=\"8.43\" hidden=\"1\"/></cols>" +
            SheetData(
                Row(1, TextCell("A1", "可见"), TextCell("B1", "隐藏列单元格")),
                "<row r=\"2\" hidden=\"1\">" + TextCell("A2", "隐藏行单元格") + "</row>");

        using var xlsx = RawXlsx.Build(sheetXml);
        var (_, pages, _) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().Select(t => t.Text).ToList();
        Assert.Contains("可见", texts);
        Assert.DoesNotContain("隐藏列单元格", texts);
        Assert.DoesNotContain("隐藏行单元格", texts);
    }

    [Fact]
    public void Layout_AutoPagination_SplitsByPaperAreaAndHonorsPageOrder()
    {
        string MakeSheet(string pageOrder)
        {
            var rows = new StringBuilder();
            for (int r = 1; r <= 40; r++)
            {
                var cells = new StringBuilder();
                for (int c = 1; c <= 10; c++)
                    cells.Append(TextCell($"{(char)('A' + c - 1)}{r}", $"R{r}C{c}"));
                rows.Append(Row(r, cells.ToString()));
            }
            return "<sheetPr><pageSetUpPr fitToPage=\"0\"/></sheetPr>" +
                   "<sheetFormatPr defaultColWidth=\"12\" defaultRowHeight=\"30\"/>" +
                   "<pageMargins left=\"0.3\" right=\"0.3\" top=\"0.3\" bottom=\"0.3\" header=\"0.1\" footer=\"0.1\"/>" +
                   $"<pageSetup paperSize=\"11\" orientation=\"portrait\" pageOrder=\"{pageOrder}\"/>" +
                   SheetData(rows.ToString());
        }

        using var downThenOver = RawXlsx.Build(MakeSheet("downThenOver"));
        var (_, downPages, _) = ParseAndLayout(downThenOver);
        Assert.True(downPages.Count >= 4);
        string secondDown = string.Concat(downPages[1].Commands.OfType<DrawTextCommand>().Select(t => t.Text));
        Assert.Contains("R19C1", secondDown); // downThenOver：先向下翻到下一行组
        Assert.DoesNotContain("R1C6", secondDown);

        using var overThenDown = RawXlsx.Build(MakeSheet("overThenDown"));
        var (_, overPages, _) = ParseAndLayout(overThenDown);
        Assert.Equal(downPages.Count, overPages.Count);
        string secondOver = string.Concat(overPages[1].Commands.OfType<DrawTextCommand>().Select(t => t.Text));
        Assert.Contains("R1C6", secondOver); // overThenDown：先向右翻到下一列组
    }

    [Fact]
    public void Layout_PrintAreaAndScale_RestrictRangeAndShrinkCoordinates()
    {
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\"/>" +
            "<pageSetup paperSize=\"9\" scale=\"50\"/>" +
            SheetData(Row(1, TextCell("A1", "区域外"), TextCell("B1", "区域内")));

        using var xlsx = RawXlsx.Build(
            new[] { new RawXlsxSheet("Sheet1", sheetXml, PrintAreaRef: "Sheet1!$B$1:$B$1") });
        var (_, pages, _) = ParseAndLayout(xlsx);
        var text = Assert.Single(pages[0].Commands.OfType<DrawTextCommand>());
        Assert.Equal("区域内", text.Text);
        Assert.Equal(0.7 * 72 + 2, text.X, 2);
        Assert.Equal(5.5, text.FontSize, 2); // 11pt × 50%
    }

    [Fact]
    public void Layout_FitToPage_ScalesWideSheetToSinglePage()
    {
        var cells = new StringBuilder();
        for (int col = 1; col <= 20; col++)
            cells.Append(TextCell($"{(char)('A' + col - 1)}1", $"C{col}"));

        string sheetXml =
            "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>" +
            "<sheetFormatPr defaultColWidth=\"14\" defaultRowHeight=\"15\"/>" +
            "<pageMargins left=\"0.3\" right=\"0.3\" top=\"0.3\" bottom=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\" fitToWidth=\"1\" fitToHeight=\"1\"/>" +
            SheetData(Row(1, cells.ToString()));

        using var xlsx = RawXlsx.Build(
            new[] { new RawXlsxSheet("Sheet1", sheetXml, PrintAreaRef: "Sheet1!$A$1:$T$1") });
        var (_, pages, _) = ParseAndLayout(xlsx);
        Assert.Single(pages);
        Assert.Equal(20, pages[0].Commands.OfType<DrawTextCommand>().Count());
    }

    [Fact]
    public void Layout_NumberFormats_GeneralIntegerDecimalThousandsAndPercent()
    {
        string styles = Styles(
            DefaultFonts(),
            DefaultFills(),
            DefaultBorders(),
            CellXfs(
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"1\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>",
                "<xf numFmtId=\"9\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"));
        string sheetXml =
            "<cols><col min=\"1\" max=\"4\" width=\"16\" customWidth=\"1\"/></cols>" +
            SheetData(Row(1,
                NumberCell("A1", "12345.6", 0),
                NumberCell("B1", "12345.6", 1),
                NumberCell("C1", "12345.6", 3),
                NumberCell("D1", "0.25", 4)));

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().Select(t => t.Text).ToList();
        Assert.Contains("12345.6", texts);
        Assert.Contains("12346", texts);
        Assert.Contains("12,345.60", texts);
        Assert.Contains("25%", texts);
    }

    [Fact]
    public void NumberFormatter_DateTimeCurrencyScientificSectionsAnd1904()
    {
        var warnings = new WarningSink();
        string Format(double v, int id = 0, string? code = null, bool date1904 = false)
            => NumberFormatter.Format(v, new CellStyleModel { NumFmtId = id, NumFmtCode = code }, date1904, warnings);

        Assert.Equal("2024-01-01", Format(45292, code: "yyyy-mm-dd"));
        Assert.Equal("12:00 PM", Format(0.5, code: "h:mm AM/PM"));
        Assert.Equal("12:00:00", Format(0.5, code: "h:mm:ss"));
        Assert.Equal("2024-01-01 12:00", Format(45292.5, code: "yyyy-mm-dd hh:mm"));
        Assert.Equal("1904-01-01", Format(0, code: "yyyy-mm-dd", date1904: true));
        Assert.Equal("$1,235", Format(1234.5, id: 5));
        Assert.Equal("($1,235)", Format(-1234.5, id: 5));
        Assert.Equal("1.23E+04", Format(12345, id: 11));
        Assert.Equal("(5.00)", Format(-5, code: "0.00;(0.00);\"-\";@"));
        Assert.Equal("-", Format(0, code: "0.00;(0.00);\"-\";@"));
        Assert.Equal("12.3%", Format(0.123, code: "0.0%"));
        Assert.Equal("123", Format(123.4, code: "0"));
        Assert.Empty(warnings.Items);
    }

    [Fact]
    public void Layout_PrintTitles_RepeatHeaderRowAndColumnOnEveryPage()
    {
        var rows = new StringBuilder();
        rows.Append(Row(1, TextCell("A1", "表头行"), TextCell("B1", "第二列")));
        for (int r = 2; r <= 40; r++)
            rows.Append(Row(r, TextCell($"A{r}", $"R{r}C1"), TextCell($"B{r}", $"R{r}C2")));
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"12\" defaultRowHeight=\"30\"/>" +
            "<pageMargins left=\"0.3\" right=\"0.3\" top=\"0.3\" bottom=\"0.3\"/>" +
            "<pageSetup paperSize=\"11\"/>" +
            SheetData(rows.ToString());

        using var xlsx = RawXlsx.Build(new[]
        {
            new RawXlsxSheet("Sheet1", sheetXml, PrintAreaRef: "Sheet1!$A$1:$B$40"),
        }, new RawXlsxOptions(DefinedNamesXml:
            "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">Sheet1!$1:$1</definedName>"));

        var (model, pages, _) = ParseAndLayout(xlsx);
        Assert.Equal((1, 1), model.Sheets[0].PrintTitleRows);
        Assert.True(pages.Count >= 2, $"应跨多页，实际 {pages.Count}");
        foreach (var page in pages)
            Assert.Contains(page.Commands.OfType<DrawTextCommand>(), t => t.Text == "表头行");
        // 标题行在每页顶部重复，且正文不重复绘制 R1
        var firstPageTexts = pages[0].Commands.OfType<DrawTextCommand>().Select(t => t.Text).ToList();
        Assert.Single(firstPageTexts, t => t == "表头行");
    }

    [Fact]
    public void Layout_PageBreaks_ForceBoundariesForRowsAndColumns()
    {
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"12\" defaultRowHeight=\"30\"/>" +
            "<pageMargins left=\"0.3\" right=\"0.3\" top=\"0.3\" bottom=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\"/>" +
            SheetData(
                Row(1, TextCell("A1", "R1"), TextCell("B1", "R1B")) +
                Row(2, TextCell("A2", "R2"), TextCell("B2", "R2B")) +
                Row(3, TextCell("A3", "R3"), TextCell("B3", "R3B")) +
                Row(4, TextCell("A4", "R4"), TextCell("B4", "R4B"))) +
            "<rowBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"2\" max=\"16383\" man=\"1\"/></rowBreaks>" +
            "<colBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"1\" max=\"1048575\" man=\"1\"/></colBreaks>";

        using var xlsx = RawXlsx.Build(sheetXml);
        var (_, pages, _) = ParseAndLayout(xlsx);
        Assert.Equal(4, pages.Count); // 2 行组 × 2 列组
        List<string> Texts(int index) => pages[index].Commands.OfType<DrawTextCommand>().Select(t => t.Text).ToList();
        var p0 = Texts(0);
        var p1 = Texts(1);
        var p2 = Texts(2);
        Assert.Contains("R1", p0);
        Assert.Contains("R2", p0);
        Assert.DoesNotContain("R1B", p0);
        Assert.DoesNotContain("R3", p0);
        Assert.Contains("R3", p1);
        Assert.DoesNotContain("R1B", p1);
        Assert.Contains("R1B", p2);
        Assert.DoesNotContain("R1", p2);
    }

    [Fact]
    public void Layout_HeaderFooter_ResolvesPageNumberAndSheetName()
    {
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"12\" defaultRowHeight=\"30\"/>" +
            "<pageMargins left=\"0.5\" right=\"0.5\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>" +
            "<pageSetup paperSize=\"9\"/>" +
            SheetData(
                Row(1, TextCell("A1", "一")) + Row(2, TextCell("A2", "二")) + Row(3, TextCell("A3", "三"))) +
            "<headerFooter><oddHeader>&amp;L标题&amp;C第&amp;P页/共&amp;N页&amp;R&amp;A</oddHeader>" +
            "<oddFooter>&amp;C页脚 &amp;&amp; 结束</oddFooter></headerFooter>" +
            "<rowBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"2\" max=\"16383\" man=\"1\"/></rowBreaks>";

        using var xlsx = RawXlsx.Build(new[] { new RawXlsxSheet("数据表", sheetXml) });
        var (_, pages, _) = ParseAndLayout(xlsx);
        Assert.Equal(2, pages.Count);

        string header1 = string.Concat(pages[0].Commands.OfType<DrawTextCommand>()
            .Where(t => t.BaselineY > 800).Select(t => t.Text));
        Assert.Contains("标题", header1);
        Assert.Contains("第1页/共2页", header1);
        Assert.Contains("数据表", header1);
        // 页脚中英混排按字体分段输出，拼接后校验文本与 && 转义
        string footer1 = string.Concat(pages[0].Commands.OfType<DrawTextCommand>()
            .Where(t => t.BaselineY < 100).Select(t => t.Text));
        Assert.Equal("页脚 & 结束", footer1);

        string header2 = string.Concat(pages[1].Commands.OfType<DrawTextCommand>()
            .Where(t => t.BaselineY > 800).Select(t => t.Text));
        Assert.Contains("第2页/共2页", header2);
    }

    [Fact]
    public void Layout_PrintOptions_CentersContentAndDrawsHeadings()
    {
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\"/>" +
            "<pageSetup paperSize=\"9\"/>" +
            "<printOptions horizontalCentered=\"1\" headings=\"1\"/>" +
            SheetData(Row(1, TextCell("A1", "内容")), Row(2, TextCell("B2", "右上")));

        using var xlsx = RawXlsx.Build(sheetXml);
        var (_, pages, _) = ParseAndLayout(xlsx);
        var page = pages[0];
        double usableW = 595.28 - 0.7 * 72 * 2;
        double totalW = 2 * 48;
        double offset = (usableW - totalW) / 2;
        var cell = Assert.Single(page.Commands.OfType<DrawTextCommand>(), t => t.Text == "内容");
        Assert.Equal(0.7 * 72 + offset + 2, cell.X, 2);

        var labels = page.Commands.OfType<DrawTextCommand>().Select(t => t.Text).ToList();
        Assert.Contains("A", labels);
        Assert.Contains("B", labels);
        Assert.Contains("1", labels);
        Assert.Contains("2", labels);
    }

    [Fact]
    public void Layout_NarrowCell_ShowsHashesAndShrinkToFitReducesFont()
    {
        string styles = Styles(
            DefaultFonts(),
            DefaultFills(),
            DefaultBorders(),
            CellXfs(
                "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"right\"/></xf>",
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"left\" shrinkToFit=\"1\"/></xf>"));
        string sheetXml =
            "<cols><col min=\"1\" max=\"1\" width=\"6\" customWidth=\"1\"/></cols>" +
            SheetData(
                Row(1, NumberCell("A1", "123456789.12", 0)),
                Row(2, TextCell("A2", "很长很长的收缩文本", 1)));

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        Assert.Contains(texts, t => t.Text == "###");
        var shrink = Assert.Single(texts, t => t.Text.Contains("很长"));
        Assert.True(shrink.FontSize < 11, $"shrinkToFit 应缩小字号，实际 {shrink.FontSize}");
    }

    [Fact]
    public void Layout_IndentAndVerticalRotation_AffectPositionAndLineStacking()
    {
        string styles = Styles(
            DefaultFonts(),
            DefaultFills(),
            DefaultBorders(),
            CellXfs(
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"left\" indent=\"2\"/></xf>",
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"left\" textRotation=\"255\"/></xf>"));
        string sheetXml =
            "<cols><col min=\"1\" max=\"2\" width=\"12\" customWidth=\"1\"/></cols>" +
            "<sheetData><row r=\"1\" ht=\"60\">" +
            TextCell("A1", "缩进", 0) + TextCell("B1", "竖排", 1) + "</row></sheetData>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, warnings) = ParseAndLayout(xlsx);
        var texts = pages[0].Commands.OfType<DrawTextCommand>().ToList();
        var indent = Assert.Single(texts, t => t.Text == "缩进");
        Assert.Equal(0.7 * 72 + 2 + 2 * 3, indent.X, 2);
        var vertical = texts.Where(t => t.Text is "竖" or "排").OrderByDescending(t => t.BaselineY).ToList();
        Assert.Equal(2, vertical.Count);
        Assert.Equal(vertical[0].X, vertical[1].X, 2);
        Assert.True(vertical[0].BaselineY > vertical[1].BaselineY + 8, "90° 竖排应自上而下堆叠。");
        Assert.Contains(warnings.Items, w => w.Contains("竖排近似"));
    }

    // ---------------- 3.3 图片、条件格式与绘图对象 ----------------

    private static string PicXml(string embed = "rId1", string srcRect = "", string name = "Logo")
        => "<xdr:pic><xdr:nvPicPr>" +
           $"<xdr:cNvPr id=\"2\" name=\"{name}\"/><xdr:cNvPicPr/></xdr:nvPicPr>" +
           $"<xdr:blipFill><a:blip r:embed=\"{embed}\"/>{srcRect}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>" +
           "<xdr:spPr/></xdr:pic><xdr:clientData/>";

    private static string Marker(int col, int row, int colOffEmu = 0, int rowOffEmu = 0)
        => $"<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>{colOffEmu}</xdr:colOff>" +
           $"<xdr:row>{row}</xdr:row><xdr:rowOff>{rowOffEmu}</xdr:rowOff></xdr:from>";

    [Fact]
    public void Parse_DrawingAnchors_AllThreeKindsAndCrop()
    {
        string drawing =
            "<xdr:twoCellAnchor>" + Marker(1, 1, 0, 63500) +
            "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            PicXml(srcRect: "<a:srcRect l=\"10000\" t=\"0\" r=\"20000\" b=\"5000\"/>") +
            "</xdr:twoCellAnchor>" +
            "<xdr:oneCellAnchor>" + Marker(0, 4) +
            "<xdr:ext cx=\"1270000\" cy=\"635000\"/>" +
            PicXml(name: "OneCell") +
            "</xdr:oneCellAnchor>" +
            "<xdr:absoluteAnchor>" +
            "<xdr:pos x=\"2540000\" y=\"1270000\"/><xdr:ext cx=\"635000\" cy=\"635000\"/>" +
            PicXml(name: "Abs") +
            "</xdr:absoluteAnchor>";
        string sheetXml = "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, TextCell("A1", "图"))) + "<drawing r:id=\"rId1\"/>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(
            DrawingXml: drawing, ImageBytes: ImageConversionTests.MakeRgbPng(8, 8)));
        var (model, _, _) = ParseAndLayout(xlsx);
        var drawings = model.Sheets[0].Drawings;
        Assert.Equal(3, drawings.Count);

        var two = drawings[0];
        Assert.Equal(DrawingAnchorKind.TwoCell, two.Kind);
        Assert.Equal((1, 1, 3, 3), (two.FromCol, two.FromRow, two.ToCol, two.ToRow));
        Assert.Equal(5, two.FromRowOffsetPt, 2);
        var crop = Assert.NotNull(two.Crop);
        Assert.Equal(0.1, crop.Left, 4);
        Assert.Equal(0.2, crop.Right, 4);
        Assert.Equal(0.05, crop.Bottom, 4);
        Assert.Equal("Logo", two.Name);

        var one = drawings[1];
        Assert.Equal(DrawingAnchorKind.OneCell, one.Kind);
        Assert.Equal(100, one.WidthPt, 2);
        Assert.Equal(50, one.HeightPt, 2);
        Assert.Null(one.Crop);

        var abs = drawings[2];
        Assert.Equal(DrawingAnchorKind.Absolute, abs.Kind);
        Assert.Equal(200, abs.PosXPt, 2);
        Assert.Equal(100, abs.PosYPt, 2);
        Assert.Equal(50, abs.WidthPt, 2);
    }

    [Fact]
    public void Layout_Images_PlaceAtCellOffsetsWithScaleAndCrop()
    {
        string drawing =
            "<xdr:twoCellAnchor>" + Marker(1, 1) +
            "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            PicXml(srcRect: "<a:srcRect l=\"5000\" r=\"5000\"/>") +
            "</xdr:twoCellAnchor>";
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\"/>" +
            "<pageSetup paperSize=\"9\" scale=\"125\"/>" +
            SheetData(Row(1, TextCell("A1", "网格"))) + "<drawing r:id=\"rId1\"/>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(
            DrawingXml: drawing, ImageBytes: ImageConversionTests.MakeRgbPng(8, 8)));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var image = Assert.Single(pages[0].Commands.OfType<DrawImageCommand>());
        // B2(48,15) 到 D4(144,45) 相对打印区域，缩放 125%
        double expectedLeft = 0.7 * 72 + 48 * 1.25;
        double expectedTop = 841.89 - 0.75 * 72 - 15 * 1.25;
        Assert.Equal(expectedLeft, image.X, 2);
        Assert.Equal(expectedTop - 30 * 1.25, image.Y, 2);
        Assert.Equal(96 * 1.25, image.Width, 2);
        Assert.Equal(30 * 1.25, image.Height, 2);
        var crop = Assert.NotNull(image.Crop);
        Assert.Equal(0.05, crop.Left, 4);
        Assert.Equal(0.05, crop.Right, 4);
    }

    [Fact]
    public void Layout_ImageUnsupportedFormat_RespectsFallbackPolicy()
    {
        string drawing =
            "<xdr:oneCellAnchor>" + Marker(0, 0) + "<xdr:ext cx=\"635000\" cy=\"635000\"/>" +
            PicXml() + "</xdr:oneCellAnchor>";
        string sheetXml = "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, TextCell("A1", "图"))) + "<drawing r:id=\"rId1\"/>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(
            DrawingXml: drawing, ImageBytes: Encoding.ASCII.GetBytes("not a valid image")));
        var (_, pages, warnings) = ParseAndLayout(xlsx);
        Assert.Empty(pages[0].Commands.OfType<DrawImageCommand>());
        Assert.Contains(warnings.Items, w => w.Contains("图片格式不支持"));

        xlsx.Position = 0;
        var throwing = new ConversionOptions { ImageFallback = ImageFallbackPolicy.Throw };
        Assert.Throws<ConversionException>(() => ParseAndLayout(xlsx, throwing));
    }

    [Fact]
    public void Parse_DrawingUnsupportedObjects_WarnAndSkip()
    {
        string drawing =
            "<xdr:twoCellAnchor>" + Marker(0, 0) +
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"TextBox\"/><xdr:cNvSpPr/></xdr:nvSpPr>" +
            "<xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>文本框</a:t></a:r></a:p></xdr:txBody></xdr:sp>" +
            "</xdr:twoCellAnchor>" +
            "<xdr:twoCellAnchor>" + Marker(0, 3) +
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"3\" name=\"Chart\"/>" +
            "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" +
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>" +
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/></a:graphic>" +
            "</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>";
        string sheetXml = "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, TextCell("A1", "占位"))) + "<drawing r:id=\"rId1\"/>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(DrawingXml: drawing));
        var (model, pages, warnings) = ParseAndLayout(xlsx);
        Assert.Empty(model.Sheets[0].Drawings);
        Assert.Empty(pages[0].Commands.OfType<DrawImageCommand>());
        Assert.Contains(warnings.Items, w => w.Contains("形状/文本框暂不支持"));
        Assert.Contains(warnings.Items, w => w.Contains("图表暂不支持"));
    }

    [Fact]
    public void ConditionalFormatting_CellIs_AppliesFillAndFontColor()
    {
        string dxfs = "<dxfs count=\"1\"><dxf><font><color rgb=\"FF9C0006\"/></font>" +
            "<fill><patternFill patternType=\"solid\"><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf></dxfs>";
        string styles = Styles(DefaultFonts(), DefaultFills(), DefaultBorders(),
            CellXfs("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"), dxfs: dxfs);
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(
                Row(1, NumberCell("A1", "50"), NumberCell("B1", "150"), NumberCell("C1", "250")),
                Row(2, NumberCell("A2", "-10"), NumberCell("B2", "100"), NumberCell("C2", "0"))) +
            "<conditionalFormatting sqref=\"A1:C2\">" +
            "<cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>100</formula></cfRule>" +
            "</conditionalFormatting>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (model, pages, _) = ParseAndLayout(xlsx);
        Assert.Single(model.Sheets[0].ConditionalFormats);
        var fills = pages[0].Commands.OfType<DrawRectangleCommand>()
            .Where(c => c.Fill == new PdfColor(0xFF, 0xC7, 0xCE)).ToList();
        Assert.Equal(2, fills.Count);
        var redTexts = pages[0].Commands.OfType<DrawTextCommand>()
            .Where(t => t.Color == new PdfColor(0x9C, 0x00, 0x06)).ToList();
        Assert.Equal(2, redTexts.Count);
        Assert.Equal(new PdfColor(0xFF, 0xC7, 0xCE), fills[0].Fill!.Value);
    }

    [Fact]
    public void ConditionalFormatting_CellIs_BetweenAndCellReferenceFormula()
    {
        string dxfs = "<dxfs count=\"1\"><dxf><fill><patternFill patternType=\"solid\">" +
            "<bgColor rgb=\"FFD9E1F2\"/></patternFill></fill></dxf></dxfs>";
        string styles = Styles(DefaultFonts(), DefaultFills(), DefaultBorders(),
            CellXfs("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"), dxfs: dxfs);
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(
                Row(1, NumberCell("A1", "15"), NumberCell("B1", "200"), NumberCell("D1", "120")),
                Row(2, NumberCell("A2", "25"), NumberCell("B2", "50"))) +
            "<conditionalFormatting sqref=\"A1:A2\">" +
            "<cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"between\"><formula>10</formula><formula>20</formula></cfRule>" +
            "</conditionalFormatting>" +
            "<conditionalFormatting sqref=\"B1:B2\">" +
            "<cfRule type=\"cellIs\" dxfId=\"0\" priority=\"2\" operator=\"greaterThan\"><formula>$D$1</formula></cfRule>" +
            "</conditionalFormatting>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var fills = pages[0].Commands.OfType<DrawRectangleCommand>()
            .Where(c => c.Fill == new PdfColor(0xD9, 0xE1, 0xF2)).ToList();
        Assert.Equal(2, fills.Count); // A1(between) 与 B1(>D1=120)
    }

    [Fact]
    public void ConditionalFormatting_ColorScale_InterpolatesFill()
    {
        string styles = Styles(DefaultFonts(), DefaultFills(), DefaultBorders(),
            CellXfs("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"));
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            "<cols><col min=\"1\" max=\"1\" width=\"12\" customWidth=\"1\"/></cols>" +
            SheetData(
                Row(1, NumberCell("A1", "0")),
                Row(2, NumberCell("A2", "25")),
                Row(3, NumberCell("A3", "50")),
                Row(4, NumberCell("A4", "100"))) +
            "<conditionalFormatting sqref=\"A1:A4\"><cfRule type=\"colorScale\" priority=\"1\">" +
            "<colorScale><cfvo type=\"min\"/><cfvo type=\"num\" val=\"50\"/><cfvo type=\"max\"/>" +
            "<color rgb=\"FFF8696B\"/><color rgb=\"FFFFEB84\"/><color rgb=\"FF63BE7B\"/></colorScale>" +
            "</cfRule></conditionalFormatting>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (_, pages, _) = ParseAndLayout(xlsx);
        var fills = pages[0].Commands.OfType<DrawRectangleCommand>()
            .Where(c => c.Fill.HasValue).Select(c => c.Fill!.Value).ToList();
        Assert.Equal(4, fills.Count);
        Assert.Contains(new PdfColor(0xF8, 0x69, 0x6B), fills);
        Assert.Contains(new PdfColor(0xFF, 0xEB, 0x84), fills);
        Assert.Contains(new PdfColor(0x63, 0xBE, 0x7B), fills);
        // 25 在 0(F8696B) 与 50(FFEB84) 中间：R=(248+255)/2=251.5→252, G=170, B=(107+132)/2=119.5→120
        Assert.Contains(new PdfColor(252, 170, 120), fills);
    }

    [Fact]
    public void ConditionalFormatting_UnsupportedTypeAndBadDxf_WarnAndIgnore()
    {
        string styles = Styles(DefaultFonts(), DefaultFills(), DefaultBorders(),
            CellXfs("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"));
        string sheetXml =
            "<sheetFormatPr defaultColWidth=\"8.43\" defaultRowHeight=\"15\"/>" +
            SheetData(Row(1, NumberCell("A1", "100"))) +
            "<conditionalFormatting sqref=\"A1\">" +
            "<cfRule type=\"dataBar\" priority=\"1\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/></dataBar></cfRule>" +
            "<cfRule type=\"cellIs\" dxfId=\"5\" priority=\"2\" operator=\"greaterThan\"><formula>10</formula></cfRule>" +
            "</conditionalFormatting>";

        using var xlsx = RawXlsx.Build(sheetXml, new RawXlsxOptions(StylesXml: styles));
        var (model, pages, warnings) = ParseAndLayout(xlsx);
        Assert.Empty(model.Sheets[0].ConditionalFormats);
        Assert.DoesNotContain(pages[0].Commands.OfType<DrawRectangleCommand>(), c => c.Fill.HasValue);
        Assert.Contains(warnings.Items, w => w.Contains("dataBar 暂不支持"));
        Assert.Contains(warnings.Items, w => w.Contains("差异样式（dxf）无效"));
    }

    [Fact]
    public void Parse_SecurityLimitsInvalidCellRefAndDtdAreRejected()
    {
        string sheetXml = SheetData(Row(1, TextCell("A1", "正常"), "<c r=\"XFE1\" t=\"inlineStr\"><is><t>越界</t></is></c>"));
        using var xlsx = RawXlsx.Build(sheetXml);
        var (model, _, warnings) = ParseAndLayout(xlsx);
        Assert.Contains(warnings.Items, w => w.Contains("无效或越界"));
        Assert.Single(model.Sheets[0].Cells);

        xlsx.Position = 0;
        var limited = new ConversionOptions { MaxZipEntries = 1 };
        Assert.Throws<ConversionException>(() => XlsxParser.Parse(xlsx, limited, new WarningSink()));

        using var dtd = RawXlsx.Build(
            "<!DOCTYPE worksheet [<!ENTITY xxe SYSTEM \"file:///C:/secret.txt\">]>" +
            SheetData(Row(1, TextCell("A1", "非法 DTD"))));
        Assert.ThrowsAny<System.Xml.XmlException>(() =>
            XlsxParser.Parse(dtd, new ConversionOptions(), new WarningSink()));
    }
}

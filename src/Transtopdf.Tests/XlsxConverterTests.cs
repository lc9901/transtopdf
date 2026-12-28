using System.Text;
using Transtopdf.Core;
using Transtopdf.Xlsx;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>
/// 阶段 3.1 XLSX 解析与网格布局测试：工作表顺序/隐藏、单元格类型与共享字符串富文本、
/// 样式表（fillId 0/1 保留、边框/字体/对齐/换行）、列宽行高公式与 PDF 坐标、
/// 合并单元格、隐藏行列、分页与缩放、打印区域、基础数字格式及安全上限。
/// </summary>
[Collection("Pdfium")]
public sealed class XlsxConverterTests
{
    private const string X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static string Styles(string fonts, string fills, string borders, string cellXfs, string numFmts = "")
        => "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
           $"<styleSheet xmlns=\"{X}\">{numFmts}{fonts}{fills}{borders}{cellXfs}</styleSheet>";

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
        string sheetXml = SheetData(Row(1,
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

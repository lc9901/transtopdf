using System.Text.RegularExpressions;
using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

/// <summary>文本框（DrawingML wps:txbx / VML v:textbox）解析与递归布局测试。</summary>
[Collection("Pdfium")]
public sealed class TextBoxTests
{
    private readonly PdfiumFixture _pdfium;
    public TextBoxTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void Convert_DrawingMlInlineTextBox_RendersFillStrokeAndRecursiveParagraphs()
    {
        const string body = """
            <w:p>
              <w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>前文</w:t></w:r>
              <w:r><w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="2540000" cy="1270000"/>
                  <wp:docPr id="1" name="TextBox 1"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr>
                          <a:solidFill><a:srgbClr val="EAF2FF"/></a:solidFill>
                          <a:ln w="12700"><a:solidFill><a:srgbClr val="3366CC"/></a:solidFill></a:ln>
                        </wps:spPr>
                        <wps:txbx><w:txbxContent>
                          <w:p><w:r><w:t>文本框第一行</w:t></w:r></w:p>
                          <w:p><w:r><w:t>文本框第二行</w:t></w:r></w:p>
                        </w:txbxContent></wps:txbx>
                        <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing></w:r>
              <w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>后文</w:t></w:r>
            </w:p>
            """;

        using var docx = RawDocx.Build(body);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("前文", text);
        Assert.Contains("文本框第一行", text);
        Assert.Contains("文本框第二行", text);
        Assert.Contains("后文", text);

        // 命令级几何断言：文本框 200×100pt，填充/描边颜色与内边距
        using var docx2 = RawDocx.Build(body);
        var page = LayoutSinglePage(docx2);
        var rect = Assert.Single(page.Commands.OfType<DrawRectangleCommand>());
        Assert.Equal(200, rect.Width, 1);
        Assert.Equal(100, rect.Height, 1);
        Assert.Equal(new PdfColor(0xEA, 0xF2, 0xFF), rect.Fill);
        Assert.Equal(new PdfColor(0x33, 0x66, 0xCC), rect.Stroke);
        Assert.Equal(1.0, rect.StrokeWidth, 2);

        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var line1 = texts.Single(t => t.Text.Contains("文本框第一行"));
        var line2 = texts.Single(t => t.Text.Contains("文本框第二行"));
        Assert.InRange(line1.X, rect.X + 6.7, rect.X + 7.7); // 默认左右内边距 7.2pt
        Assert.InRange(line2.X, rect.X + 6.7, rect.X + 7.7);
        double rectTop = rect.Y + rect.Height;
        Assert.InRange(line1.BaselineY, rect.Y + 1, rectTop - 1);
        Assert.InRange(line2.BaselineY, rect.Y + 1, rectTop - 1);
        Assert.True(line2.BaselineY < line1.BaselineY, "第二行应低于第一行。");
    }

    [Fact]
    public void Convert_VmlAnchoredTextBox_UsesAbsolutePositionFillAndStroke()
    {
        const string body = """
            <w:p>
              <w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>正文</w:t></w:r>
              <w:r><w:pict>
                <v:shape style="position:absolute;margin-left:120pt;margin-top:60pt;width:150pt;height:80pt;z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page"
                         fillcolor="#FFF2CC" strokecolor="#BF9000" strokeweight="1pt">
                  <v:textbox inset="0,0,0,0"><w:txbxContent>
                    <w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/></w:rPr><w:t>VML文本框内容</w:t></w:r></w:p>
                  </w:txbxContent></v:textbox>
                </v:shape>
              </w:pict></w:r>
            </w:p>
            """;

        using var docx = RawDocx.Build(body);
        var page = LayoutSinglePage(docx);

        // 页面 595.3pt 宽、841.9pt 高：绝对定位 x=120, top=60, 宽 150, 高 80
        var rect = Assert.Single(page.Commands.OfType<DrawRectangleCommand>());
        Assert.Equal(120, rect.X, 2);
        Assert.Equal(841.9 - (60 + 80), rect.Y, 2);
        Assert.Equal(150, rect.Width, 2);
        Assert.Equal(80, rect.Height, 2);
        Assert.Equal(new PdfColor(0xFF, 0xF2, 0xCC), rect.Fill);
        Assert.Equal(new PdfColor(0xBF, 0x90, 0x00), rect.Stroke);
        Assert.Equal(1.0, rect.StrokeWidth, 2);

        var inner = page.Commands.OfType<DrawTextCommand>().Single(t => t.Text.Contains("VML文本框内容"));
        Assert.Equal(120, inner.X, 2); // inset=0
        Assert.InRange(inner.BaselineY, 841.9 - (60 + 12), 841.9 - 60);

        // 同段正文仍在页边距处正常排版，不被浮动文本框挤开
        var normal = page.Commands.OfType<DrawTextCommand>().Single(t => t.Text.Contains("正文"));
        Assert.Equal(72, normal.X, 2);
    }

    [Fact]
    public void Convert_TextBoxWithNestedTable_LaysOutTableInsideBounds()
    {
        const string body = """
            <w:p>
              <w:r><w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="3810000" cy="1905000"/>
                  <wp:docPr id="3" name="TableTextBox"/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                        <wps:txbx><w:txbxContent>
                          <w:tbl>
                            <w:tblPr>
                              <w:tblW w:w="4800" w:type="dxa"/>
                              <w:tblBorders>
                                <w:top w:val="single" w:sz="4" w:color="000000"/>
                                <w:left w:val="single" w:sz="4" w:color="000000"/>
                                <w:bottom w:val="single" w:sz="4" w:color="000000"/>
                                <w:right w:val="single" w:sz="4" w:color="000000"/>
                                <w:insideH w:val="single" w:sz="4" w:color="000000"/>
                                <w:insideV w:val="single" w:sz="4" w:color="000000"/>
                              </w:tblBorders>
                            </w:tblPr>
                            <w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>
                            <w:tr>
                              <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>
                                <w:p><w:r><w:t>单元格甲</w:t></w:r></w:p></w:tc>
                              <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>
                                <w:p><w:r><w:t>单元格乙</w:t></w:r></w:p></w:tc>
                            </w:tr>
                          </w:tbl>
                          <w:p><w:r><w:t>表后文字</w:t></w:r></w:p>
                        </w:txbxContent></wps:txbx>
                        <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:inline>
              </w:drawing></w:r>
            </w:p>
            """;

        using var docx = RawDocx.Build(body);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("单元格甲", text);
        Assert.Contains("单元格乙", text);
        Assert.Contains("表后文字", text);

        using var docx2 = RawDocx.Build(body);
        var page = LayoutSinglePage(docx2);
        var texts = page.Commands.OfType<DrawTextCommand>().ToList();
        var cellA = texts.Single(t => t.Text.Contains("单元格甲"));
        var cellB = texts.Single(t => t.Text.Contains("单元格乙"));
        var after = texts.Single(t => t.Text.Contains("表后文字"));
        Assert.True(cellB.X > cellA.X + 50, "表格第二列应在第一列右侧。");
        Assert.True(after.BaselineY < cellA.BaselineY, "表后段落应位于表格下方。");
        // 文本框内表格边框可见（至少 3 条横竖线）
        Assert.True(page.Commands.OfType<DrawLineCommand>().Count() >= 3, "文本框内表格应绘制边框。");
    }

    [Fact]
    public void Convert_AlternateContentTextBox_RendersChoiceOnly()
    {
        const string body = """
            <w:p>
              <w:r>
                <mc:AlternateContent>
                  <mc:Choice Requires="wps">
                    <w:drawing>
                      <wp:inline distT="0" distB="0" distL="0" distR="0">
                        <wp:extent cx="1270000" cy="635000"/>
                        <wp:docPr id="4" name="ChoiceBox"/>
                        <a:graphic>
                          <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                            <wps:wsp>
                              <wps:cNvSpPr txBox="1"/>
                              <wps:spPr><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                              <wps:txbx><w:txbxContent>
                                <w:p><w:r><w:t>选择文本框</w:t></w:r></w:p>
                              </w:txbxContent></wps:txbx>
                              <wps:bodyPr/>
                            </wps:wsp>
                          </a:graphicData>
                        </a:graphic>
                      </wp:inline>
                    </w:drawing>
                  </mc:Choice>
                  <mc:Fallback>
                    <w:pict>
                      <v:shape style="width:100pt;height:50pt">
                        <v:textbox inset="0,0,0,0"><w:txbxContent>
                          <w:p><w:r><w:t>回退文本框</w:t></w:r></w:p>
                        </w:txbxContent></v:textbox>
                      </v:shape>
                    </w:pict>
                  </mc:Fallback>
                </mc:AlternateContent>
              </w:r>
            </w:p>
            """;

        using var docx = RawDocx.Build(body);
        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);

        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("选择文本框", text);
        Assert.DoesNotContain("回退文本框", text);
        Assert.Equal(1, Regex.Matches(text, "选择文本框").Count);
    }

    private static PdfPage LayoutSinglePage(MemoryStream docx)
    {
        var options = new ConversionOptions();
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        using var fonts = new FontResolver(options);
        var pages = new Transtopdf.Docx.LayoutEngine(model, options, fonts).Layout();
        return Assert.Single(pages);
    }
}

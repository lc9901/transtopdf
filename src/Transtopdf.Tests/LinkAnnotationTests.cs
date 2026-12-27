using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class LinkAnnotationTests
{
    private readonly PdfiumFixture _pdfium;
    public LinkAnnotationTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Theory]
    [InlineData("http://example.com/a?b=1", true)]
    [InlineData("https://example.com/中文", true)]
    [InlineData("mailto:user@example.com", true)]
    [InlineData("file:///C:/secret.txt", false)]
    [InlineData("javascript:alert(1)", false)]
    [InlineData("data:text/html,<b>x</b>", false)]
    [InlineData("/relative/path", false)]
    [InlineData("", false)]
    public void LinkUriPolicy_EnforcesProtocolWhitelist(string raw, bool expected)
    {
        Assert.Equal(expected, LinkUriPolicy.TryNormalize(raw, out _));
    }

    [Fact]
    public void Convert_ExternalAndInternalLinks_EmitsLinkAnnotationsWithDestinations()
    {
        using var docx = new LinkDocxBuilder()
            .AddParagraph(b =>
            {
                b.Text("访问 ");
                b.ExternalLink("外部链接", "https://example.com/docs?q=1");
                b.Text(" 与 ");
                b.InternalLink("内部链接", "_Toc第二章");
                b.Text(" 以及 ");
                b.ExternalLink("坏链接", "file:///C:/secret.txt");
                b.Text("。");
            })
            .AddBookmarkedParagraph("_Toc第二章", "第二章内容", pageBreakBefore: true)
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(2, pageCount);
        Assert.Contains("外部链接", text);
        Assert.Contains("内部链接", text);
        Assert.Contains("坏链接", text); // 非法协议只丢弃链接，不影响文字
        Assert.Contains("第二章内容", text);

        var links = PdfiumHelper.ExtractLinkAnnotations(bytes);
        Assert.Equal(2, links.Count);
        Assert.Equal(2, links[0].Count);
        Assert.Empty(links[1]);

        // 第 1 页：一个外部 URI + 一个指向第 2 页的内部目标
        var external = links[0].Single(l => l.Uri is not null);
        Assert.Equal("https://example.com/docs?q=1", external.Uri);
        Assert.Equal(2, external.Subtype);

        var internalLink = links[0].Single(l => l.Uri is null);
        Assert.Equal(1, internalLink.DestinationPageIndex);
        Assert.Equal(2, internalLink.Subtype);

        // 非法协议不得写入 PDF
        string raw = Encoding.Latin1.GetString(bytes);
        Assert.DoesNotContain("/URI (file", raw);
        Assert.Contains("/Subtype /Link", raw);
        Assert.Contains("/Dest [", raw);
    }

    [Fact]
    public void Convert_HyperlinkWrappedAcrossLines_EmitsOneAnnotationPerLine()
    {
        string longText = string.Concat(Enumerable.Repeat("跨行超链接文本", 20));
        using var docx = new LinkDocxBuilder()
            .AddParagraph(b =>
            {
                b.ExternalLink(longText, "https://example.com/long");
            })
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        var links = PdfiumHelper.ExtractLinkAnnotations(bytes);
        Assert.Single(links);
        Assert.True(links[0].Count >= 2, $"跨行超链接应拆出至少 2 个矩形，实际 {links[0].Count} 个。");
        Assert.All(links[0], l => Assert.Equal("https://example.com/long", l.Uri));
    }

    [Fact]
    public void Convert_InternalLinkToMissingBookmark_SkipsAnnotationAndWarns()
    {
        using var docx = new LinkDocxBuilder()
            .AddParagraph(b => b.InternalLink("悬空链接", "_Toc不存在"))
            .Build();

        var options = new ConversionOptions();
        using var fonts = new FontResolver(options);
        var model = Transtopdf.Docx.DocxParser.Parse(docx, options);
        var layout = new Transtopdf.Docx.LayoutEngine(model, options, fonts);
        var pages = layout.Layout();
        Assert.All(pages, p => Assert.True(p.Annotations is null || p.Annotations.Count == 0));
        Assert.Contains(layout.Warnings, w => w.Contains("_Toc不存在", StringComparison.Ordinal));
    }

    [Fact]
    public void PdfWriter_RejectsDisallowedUriScheme()
    {
        var page = new PdfPage(595.3, 841.9, Array.Empty<DrawCommand>(),
            new[] { new PdfLinkAnnotation(10, 700, 100, 720, "file:///etc/passwd", null) });
        Assert.Throws<ConversionException>(() => PdfWriter.Write(new[] { page }));
    }

    [Fact]
    public void PdfWriter_RejectsOutOfRangeDestination()
    {
        var page = new PdfPage(595.3, 841.9, Array.Empty<DrawCommand>(),
            new[] { new PdfLinkAnnotation(10, 700, 100, 720, null, new PdfDestination(3, 0, 700)) });
        Assert.Throws<ConversionException>(() => PdfWriter.Write(new[] { page }));
    }

    /// <summary>构造含 w:hyperlink（外部 r:id / 内部 w:anchor）与 w:bookmarkStart 的 DOCX 样本。</summary>
    private sealed class LinkDocxBuilder
    {
        private readonly MemoryStream _stream = new();
        private readonly WordprocessingDocument _package;
        private readonly MainDocumentPart _main;
        private readonly Body _body;
        private int _bookmarkId = 1;

        public LinkDocxBuilder()
        {
            _package = WordprocessingDocument.Create(_stream, WordprocessingDocumentType.Document);
            _main = _package.AddMainDocumentPart();
            _main.Document = new Document();
            _body = _main.Document.AppendChild(new Body())!;
        }

        public LinkDocxBuilder AddParagraph(Action<ParagraphWriter> configure)
        {
            var p = _body.AppendChild(new Paragraph())!;
            configure(new ParagraphWriter(p, _main));
            return this;
        }

        public LinkDocxBuilder AddBookmarkedParagraph(string bookmark, string text, bool pageBreakBefore)
        {
            var p = _body.AppendChild(new Paragraph())!;
            if (pageBreakBefore)
                p.AppendChild(new ParagraphProperties(new PageBreakBefore()));
            p.AppendChild(new BookmarkStart { Id = (_bookmarkId++).ToString(), Name = bookmark });
            p.AppendChild(new Run(new Text(text)));
            p.AppendChild(new BookmarkEnd { Id = (_bookmarkId - 1).ToString() });
            return this;
        }

        public MemoryStream Build()
        {
            _body.AppendChild(new SectionProperties(
                new PageSize { Width = 11906, Height = 16838 },
                new PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 }));
            _main.Document!.Save();
            _package.Dispose();
            _stream.Position = 0;
            return _stream;
        }
    }

    private sealed class ParagraphWriter
    {
        private readonly Paragraph _paragraph;
        private readonly MainDocumentPart _main;

        public ParagraphWriter(Paragraph paragraph, MainDocumentPart main)
        {
            _paragraph = paragraph;
            _main = main;
        }

        public void Text(string text) => _paragraph.AppendChild(new Run(new Text(text)));

        public void ExternalLink(string text, string url)
        {
            var relationship = _main.AddHyperlinkRelationship(new Uri(url), true);
            var hyperlink = new Hyperlink(new Run(new Text(text)))
            {
                Id = relationship.Id,
                History = true,
            };
            _paragraph.AppendChild(hyperlink);
        }

        public void InternalLink(string text, string anchor)
        {
            var hyperlink = new Hyperlink(new Run(new Text(text)))
            {
                Anchor = anchor,
                History = true,
            };
            _paragraph.AppendChild(hyperlink);
        }
    }
}

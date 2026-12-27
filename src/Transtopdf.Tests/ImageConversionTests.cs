using System.Globalization;
using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Transtopdf.Core;
using Transtopdf.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Transtopdf.Tests;

[Collection("Pdfium")]
public sealed class ImageConversionTests
{
    private readonly PdfiumFixture _pdfium;
    public ImageConversionTests(PdfiumFixture pdfium) => _pdfium = pdfium;

    [Fact]
    public void PdfWriter_EmbedsJpegAndPngWithSmask_AndDeduplicates()
    {
        byte[] png = MakeRgbaPng(4, 4);
        byte[] jpeg = MakeMinimalJpeg();
        var pngSource = PdfImageSource.TryCreate(png)!;
        var jpegSource = PdfImageSource.TryCreate(jpeg)!;
        Assert.NotNull(pngSource);
        Assert.NotNull(jpegSource);
        Assert.Equal(PdfImageFormat.Png, pngSource.Format);
        Assert.Equal(PdfImageFormat.Jpeg, jpegSource.Format);

        var commands = new List<DrawCommand>
        {
            new DrawImageCommand(40, 700, 100, 100, pngSource),
            new DrawImageCommand(160, 700, 100, 100, pngSource), // 同一源应复用 XObject
            new DrawImageCommand(280, 700, 60, 60, jpegSource),
            new DrawImageCommand(40, 550, 80, 80, PdfImageSource.TryCreate(MakeRgbPng(4, 4))!),
        };
        var pages = new[] { new PdfPage(595.3, 841.9, commands) };
        byte[] pdf = PdfWriter.Write(pages);

        int imageObjects = PdfiumHelper.CountImageObjectsAndRender(pdf);
        Assert.Equal(4, imageObjects);

        string raw = Encoding.Latin1.GetString(pdf);
        Assert.Contains("/DCTDecode", raw);
        Assert.Contains("/SMask", raw);
        Assert.Contains("/Predictor 15", raw);
        Assert.Contains("/Im1 Do", Encoding.Latin1.GetString(InflatePageContent(pdf)));
    }

    [Fact]
    public void PngImageReader_HandlesAllFiltersAndColorTypes()
    {
        // 5 行 RGBA，逐行使用 PNG 5 种过滤器
        byte[] rgba = MakeRgbaPngWithFilters(5, 4);
        var data = PngImageReader.Convert(rgba);
        Assert.NotNull(data.SMaskRaw);
        Assert.Equal(0, data.SMaskRaw![0]);
        Assert.Equal(255, data.SMaskRaw[1]);
        Assert.Equal(128, data.SMaskRaw[5 + 1]);
        Assert.Equal(3, data.Channels);
        Assert.Equal(5 * (1 + 4 * 3), data.MainRaw.Length);
        for (int y = 0; y < 5; y++)
        {
            Assert.Equal(0, data.MainRaw[y * 13]);
            for (int x = 0; x < 4; x++)
            {
                int m = y * 13 + 1 + x * 3;
                Assert.Equal((byte)(x * 10 + y), data.MainRaw[m]);
                Assert.Equal((byte)(x * 20 + y), data.MainRaw[m + 1]);
                Assert.Equal((byte)(x * 30 + y), data.MainRaw[m + 2]);
            }
        }

        // 不带 alpha 的 RGB PNG 不生成 SMask
        Assert.Null(PngImageReader.Convert(MakeRgbPng(2, 2)).SMaskRaw);

        // 索引色 + tRNS：第 1 个调色板项 alpha=0，其余 255
        byte[] indexed = MakeIndexedPngWithTrns(2, 3);
        var indexedData = PngImageReader.Convert(indexed);
        Assert.Equal("FF000000FF00", indexedData.PaletteHex);
        Assert.NotNull(indexedData.SMaskRaw);
        Assert.Equal(3 * (1 + 2), indexedData.SMaskRaw!.Length);
        Assert.Equal(0, indexedData.SMaskRaw[0 + 1]);
        Assert.Equal(255, indexedData.SMaskRaw[0 + 2]);

        // 灰度 + tRNS：灰度值 0 为透明
        byte[] gray = MakeGrayPngWithTrns(2, 2);
        var grayData = PngImageReader.Convert(gray);
        Assert.Equal(1, grayData.Channels);
        Assert.NotNull(grayData.SMaskRaw);
        Assert.Equal(0, grayData.SMaskRaw![0 + 1]);
        Assert.Equal(255, grayData.SMaskRaw[0 + 2]);
    }

    [Fact]
    public void Convert_DrawingMlInlineImages_RendersJpegAndPng()
    {
        byte[] png = MakeRgbaPng(4, 4);
        byte[] jpeg = MakeMinimalJpeg();
        using var docx = new ImageDocxBuilder()
            .AddParagraph("图片说明文字")
            .AddInlineImage(png, ImagePartType.Png, 144, 96)
            .AddInlineImage(jpeg, ImagePartType.Jpeg, 72, 72)
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();

        string text = PdfiumHelper.ExtractTextWithPdfium(bytes, out int pageCount);
        Assert.Equal(1, pageCount);
        Assert.Contains("图片说明文字", text);
        Assert.Equal(2, PdfiumHelper.CountImageObjectsAndRender(bytes));
        Assert.Contains("/DCTDecode", Encoding.Latin1.GetString(bytes));
        Assert.Contains("/SMask", Encoding.Latin1.GetString(bytes));
    }

    [Fact]
    public void Convert_VmlPictImage_RendersImage()
    {
        using var docx = new ImageDocxBuilder()
            .AddVmlImage(MakeRgbPng(4, 4), ImagePartType.Png)
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        byte[] bytes = pdf.ToArray();
        Assert.Equal(1, PdfiumHelper.CountImageObjectsAndRender(bytes));
    }

    [Fact]
    public void Convert_UnsupportedImageFormat_HonorsFallbackPolicy()
    {
        byte[] gif = Encoding.ASCII.GetBytes("GIF89a\x01\x00\x01\x00\x80\x00\x00" + new string('\0', 20));
        using var docx = new ImageDocxBuilder()
            .AddParagraph("插图之前")
            .AddInlineImage(gif, ImagePartType.Gif, 72, 72)
            .AddParagraph("插图之后")
            .Build();

        using var pdf = new MemoryStream();
        DocxConverter.Convert(docx, pdf);
        string text = PdfiumHelper.ExtractTextWithPdfium(pdf.ToArray(), out _);
        Assert.Contains("插图之前", text);
        Assert.Contains("插图之后", text);
        Assert.Contains("[drawing]", text);

        using var pdf2 = new MemoryStream();
        Assert.Throws<ConversionException>(() => DocxConverter.Convert(docx, pdf2,
            new ConversionOptions { ImageFallback = ImageFallbackPolicy.Throw }));
    }

    [Fact]
    public void PdfImageSource_TryCreate_RejectsInvalidHeaders()
    {
        Assert.Null(PdfImageSource.TryCreate(Array.Empty<byte>()));
        Assert.Null(PdfImageSource.TryCreate(Encoding.ASCII.GetBytes("GIF89a" + new string('\0', 30))));
        Assert.Null(PdfImageSource.TryCreate(MakeMinimalJpeg().Take(12).ToArray()));
    }

    private static byte[] InflatePageContent(byte[] pdf)
    {
        string text = Encoding.Latin1.GetString(pdf);
        var contentRef = System.Text.RegularExpressions.Regex.Match(text, @"/Contents (\d+) 0 R");
        Assert.True(contentRef.Success, "页面缺少 /Contents 引用。");
        string objectHeader = "\n" + contentRef.Groups[1].Value + " 0 obj\n";
        int idx = text.IndexOf(objectHeader, StringComparison.Ordinal);
        Assert.True(idx > 0);
        int start = text.IndexOf("stream\n", idx, StringComparison.Ordinal) + "stream\n".Length;
        int end = text.IndexOf("\nendstream", start, StringComparison.Ordinal);
        byte[] compressed = Encoding.Latin1.GetBytes(text[start..end]);
        using var ms = new MemoryStream(compressed);
        using var zlib = new ZLibStream(ms, CompressionMode.Decompress);
        using var outMs = new MemoryStream();
        zlib.CopyTo(outMs);
        return outMs.ToArray();
    }

    // ---------------- 最小合法 PNG / JPEG 字节生成（无外部依赖） ----------------

    internal static byte[] MakeRgbaPng(int width, int height)
        => MakeRgbaPngWithFilters(height, width);

    private static byte[] MakeRgbaPngWithFilters(int rows, int width)
    {
        var rowData = new byte[rows][];
        var filters = new byte[rows];
        for (int y = 0; y < rows; y++)
        {
            rowData[y] = new byte[width * 4];
            for (int x = 0; x < width; x++)
            {
                int i = x * 4;
                rowData[y][i] = (byte)(x * 10 + y);
                rowData[y][i + 1] = (byte)(x * 20 + y);
                rowData[y][i + 2] = (byte)(x * 30 + y);
                rowData[y][i + 3] = (byte)(y % 2 == 0 ? 255 : 128);
            }
            filters[y] = (byte)(y % 5);
        }
        return MakePng(width, rows, 6, 4, null, null, rowData, filters);
    }

    internal static byte[] MakeRgbPng(int width, int height)
    {
        var rows = new byte[height][];
        for (int y = 0; y < height; y++)
        {
            rows[y] = new byte[width * 3];
            for (int x = 0; x < width; x++)
            {
                rows[y][x * 3] = (byte)(x * 40);
                rows[y][x * 3 + 1] = (byte)(y * 40);
                rows[y][x * 3 + 2] = 128;
            }
        }
        return MakePng(width, height, 2, 3, null, null, rows, new byte[height]);
    }

    private static byte[] MakeIndexedPngWithTrns(int width, int height)
    {
        byte[] palette = { 0xFF, 0x00, 0x00, 0x00, 0xFF, 0x00 };
        byte[] trns = { 0x00, 0xFF };
        var rows = new byte[height][];
        for (int y = 0; y < height; y++)
        {
            rows[y] = new byte[width];
            for (int x = 0; x < width; x++) rows[y][x] = (byte)((x + y) % 2);
        }
        return MakePng(width, height, 3, 1, palette, trns, rows, new byte[height]);
    }

    private static byte[] MakeGrayPngWithTrns(int width, int height)
    {
        var rows = new byte[height][];
        for (int y = 0; y < height; y++)
        {
            rows[y] = new byte[width];
            for (int x = 0; x < width; x++) rows[y][x] = (byte)(x + y * 3);
        }
        return MakePng(width, height, 0, 1, null, new byte[] { 0x00, 0x00 }, rows, new byte[height]);
    }

    private static byte[] MakePng(int width, int height, byte colorType, int bpp,
        byte[]? palette, byte[]? trns, byte[][] rawRows, byte[] filters)
    {
        using var ms = new MemoryStream();
        ms.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A });

        var ihdr = new byte[13];
        WriteInt32BE(ihdr, 0, width);
        WriteInt32BE(ihdr, 4, height);
        ihdr[8] = 8; // bit depth
        ihdr[9] = colorType;
        ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
        WriteChunk(ms, "IHDR", ihdr);
        if (palette is not null) WriteChunk(ms, "PLTE", palette);
        if (trns is not null) WriteChunk(ms, "tRNS", trns);

        byte[] prev = new byte[rawRows[0].Length];
        using var idat = new MemoryStream();
        for (int y = 0; y < rawRows.Length; y++)
        {
            byte filter = filters[y];
            idat.WriteByte(filter);
            byte[] cur = rawRows[y];
            for (int i = 0; i < cur.Length; i++)
            {
                int left = i >= bpp ? cur[i - bpp] : 0;
                int up = prev[i];
                int upLeft = i >= bpp ? prev[i - bpp] : 0;
                int predictor = filter switch
                {
                    1 => left,
                    2 => up,
                    3 => (left + up) >> 1,
                    4 => Paeth(left, up, upLeft),
                    _ => 0,
                };
                idat.WriteByte((byte)(cur[i] - predictor));
            }
            prev = cur;
        }
        byte[] raw = idat.ToArray();
        using var compressed = new MemoryStream();
        using (var zlib = new ZLibStream(compressed, CompressionLevel.Optimal, leaveOpen: true))
            zlib.Write(raw, 0, raw.Length);
        WriteChunk(ms, "IDAT", compressed.ToArray());
        WriteChunk(ms, "IEND", Array.Empty<byte>());
        return ms.ToArray();
    }

    private static int Paeth(int a, int b, int c)
    {
        int p = a + b - c;
        int pa = Math.Abs(p - a), pb = Math.Abs(p - b), pc = Math.Abs(p - c);
        if (pa <= pb && pa <= pc) return a;
        return pb <= pc ? b : c;
    }

    private static void WriteInt32BE(byte[] buffer, int offset, int value)
    {
        buffer[offset] = (byte)(value >> 24);
        buffer[offset + 1] = (byte)(value >> 16);
        buffer[offset + 2] = (byte)(value >> 8);
        buffer[offset + 3] = (byte)value;
    }

    private static void WriteChunk(Stream stream, string type, byte[] content)
    {
        byte[] typeBytes = Encoding.ASCII.GetBytes(type);
        byte[] header = new byte[4];
        WriteInt32BE(header, 0, content.Length);
        stream.Write(header);
        stream.Write(typeBytes);
        stream.Write(content);
        byte[] crcInput = new byte[typeBytes.Length + content.Length];
        Buffer.BlockCopy(typeBytes, 0, crcInput, 0, typeBytes.Length);
        Buffer.BlockCopy(content, 0, crcInput, typeBytes.Length, content.Length);
        uint crc = Crc32(crcInput);
        byte[] crcBytes = new byte[4];
        WriteInt32BE(crcBytes, 0, unchecked((int)crc));
        stream.Write(crcBytes);
    }

    private static uint Crc32(byte[] data)
    {
        uint crc = 0xFFFFFFFF;
        foreach (byte b in data)
        {
            crc ^= b;
            for (int i = 0; i < 8; i++)
                crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1;
        }
        return ~crc;
    }

    /// <summary>标准最小 1x1 灰度 baseline JPEG（SOI/APP0/DQT/SOF0/DHT/SOS/EOI）。</summary>
    internal static byte[] MakeMinimalJpeg()
    {
        using var ms = new MemoryStream();
        void W(params byte[] bytes) => ms.Write(bytes, 0, bytes.Length);
        W(0xFF, 0xD8);
        W(0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x00,
          0x00, 0x01, 0x00, 0x01, 0x00, 0x00);
        W(0xFF, 0xDB, 0x00, 0x43, 0x00);
        for (int i = 0; i < 64; i++) W(0x01);
        W(0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x00, 0x01, 0x00, 0x01, 0x01, 0x01, 0x11, 0x00);
        W(0xFF, 0xC4, 0x00, 0x14, 0x00, 0x01);
        for (int i = 0; i < 15; i++) W(0x00);
        W(0x00);
        W(0xFF, 0xC4, 0x00, 0x14, 0x10, 0x01);
        for (int i = 0; i < 15; i++) W(0x00);
        W(0x00);
        W(0xFF, 0xDA, 0x00, 0x08, 0x01, 0x01, 0x00, 0x00, 0x3F, 0x00);
        W(0x3F, 0xFF, 0xD9);
        return ms.ToArray();
    }

    /// <summary>构造含真实 ImagePart 的 DOCX 样本。</summary>
    private sealed class ImageDocxBuilder
    {
        private readonly MemoryStream _stream = new();
        private readonly WordprocessingDocument _package;
        private readonly MainDocumentPart _main;
        private readonly Body _body;
        private int _nextId = 1;

        public ImageDocxBuilder()
        {
            _package = WordprocessingDocument.Create(_stream, WordprocessingDocumentType.Document);
            _main = _package.AddMainDocumentPart();
            _main.Document = new Document();
            _body = _main.Document.AppendChild(new Body())!;
        }

        public ImageDocxBuilder AddParagraph(string text)
        {
            _body.AppendChild(new Paragraph(new Run(new Text(text))));
            return this;
        }

        public ImageDocxBuilder AddInlineImage(byte[] bytes, PartTypeInfo contentType, long widthPt, long heightPt)
        {
            var imagePart = _main.AddImagePart(contentType);
            imagePart.FeedData(new MemoryStream(bytes));
            string rId = _main.GetIdOfPart(imagePart);

            long cx = widthPt * 12700;
            long cy = heightPt * 12700;
            var picture = new Pic.Picture(
                new Pic.NonVisualPictureProperties(
                    new Pic.NonVisualDrawingProperties { Id = (uint)_nextId, Name = "Picture" + _nextId },
                    new Pic.NonVisualPictureDrawingProperties()),
                new Pic.BlipFill(
                    new A.Blip { Embed = rId },
                    new A.Stretch(new A.FillRectangle())),
                new Pic.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = 0, Y = 0 },
                        new A.Extents { Cx = cx, Cy = cy }),
                    new A.PresetGeometry(new A.AdjustValueList())
                    { Preset = A.ShapeTypeValues.Rectangle }));
            var graphic = new A.Graphic(
                new A.GraphicData(picture)
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" });
            var inline = new Wp.Inline(
                new Wp.Extent { Cx = cx, Cy = cy },
                new Wp.EffectExtent(),
                new Wp.DocProperties { Id = (uint)_nextId, Name = "Picture" + _nextId },
                new Wp.NonVisualGraphicFrameDrawingProperties(),
                graphic)
            {
                DistanceFromTop = 0, DistanceFromBottom = 0,
                DistanceFromLeft = 0, DistanceFromRight = 0,
            };
            _nextId++;
            _body.AppendChild(new Paragraph(new Run(new Drawing(inline))));
            return this;
        }

        public ImageDocxBuilder AddVmlImage(byte[] bytes, PartTypeInfo contentType)
        {
            var imagePart = _main.AddImagePart(contentType);
            imagePart.FeedData(new MemoryStream(bytes));
            string rId = _main.GetIdOfPart(imagePart);
            var imagedata = new DocumentFormat.OpenXml.Vml.ImageData();
            imagedata.SetAttribute(new OpenXmlAttribute(
                "r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", rId));
            var shape = new DocumentFormat.OpenXml.Vml.Shape(imagedata)
            {
                Style = "width:72pt;height:48pt",
            };
            _body.AppendChild(new Paragraph(new Run(new W.Picture(shape))));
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
}

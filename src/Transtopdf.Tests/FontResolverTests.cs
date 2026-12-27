using Transtopdf.Core;
using Xunit;

namespace Transtopdf.Tests;

public sealed class FontResolverTests
{
    [Fact]
    public void Resolve_DefaultFont_ShapesChineseAndKeepsCmapAfterSubset()
    {
        using var resolver = new FontResolver(new ConversionOptions());
        var font = resolver.Resolve("SimHei");
        string fontPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), "simhei.ttf");
        Assert.Equal(File.ReadAllBytes(fontPath), font.Data);

        var glyphs = resolver.Shape("目录条目一", font);
        Assert.Equal(5, glyphs.Count);
        Assert.All(glyphs, g => Assert.NotEqual(0, g.GlyphId));
        foreach (char ch in "目录条目一")
            Assert.NotEqual(0, resolver.Shape(ch.ToString(), font)[0].GlyphId);

        ushort[] used = glyphs.Select(g => g.GlyphId).Distinct().ToArray();
        byte[] subset = HarfBuzzNative.SubsetOnce(font.Data, font.FaceIndex, used);
        var parsed = TrueTypeFont.Parse(subset, 0);
        Assert.NotEmpty(parsed.UnicodeToGlyph);
        Assert.Equal(used[0], parsed.UnicodeToGlyph['目']);
    }
}

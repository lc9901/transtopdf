using System.Globalization;
using System.Text;
namespace Transtopdf.Core;

/// <summary>
/// 轻量 SFNT/TTC 字体表解析：head / hhea / maxp / hmtx / cmap / name。
/// 仅读取 PDF 写入器所需的度量、字形宽度与 Unicode 映射，不修改字体字节。
/// </summary>
internal sealed class TrueTypeFont
{
    private const uint SfntTrueType = 0x00010000u;
    private const uint SfntCff = 0x4F54544Fu; // 'OTTO'
    private const uint TtcTag = 0x74746366u;  // 'ttcf'

    private readonly byte[] _data;
    private readonly Dictionary<string, (int Offset, int Length)> _tables;
    private readonly int[] _advances;

    public int UnitsPerEm { get; }
    public int NumGlyphs { get; }
    public bool IsCff { get; }
    /// <summary>字体自带粗体字形（head.macStyle bit0 或 OS/2.fsSelection bit5）。</summary>
    public bool IsBold { get; }
    /// <summary>字体自带斜体/倾斜字形（head.macStyle bit1 或 OS/2.fsSelection bit0）。</summary>
    public bool IsItalic { get; }
    public string PostScriptName { get; }
    public int XMin { get; }
    public int YMin { get; }
    public int XMax { get; }
    public int YMax { get; }
    public short Ascent { get; }
    public short Descent { get; }
    /// <summary>hhea 行间距（自然行高 = Ascent - Descent + LineGap，WPS/Word 的字体自然行高依据）。</summary>
    public short LineGap { get; }

    public IReadOnlyDictionary<uint, ushort> UnicodeToGlyph { get; }
    public IReadOnlyDictionary<ushort, uint> GlyphToUnicode { get; }

    private TrueTypeFont(byte[] data, int faceOffset, string postScriptName, bool requireCmap)
    {
        _data = data;
        EnsureRange(data, faceOffset, 12);
        uint sfntVersion = U32(data, faceOffset);
        IsCff = sfntVersion == SfntCff;
        // 0x00020000 为旧式 Apple TrueType sfnt 版本，轮廓仍在 glyf 表，按 TrueType 处理
        if (sfntVersion != SfntTrueType && !IsCff && sfntVersion != 0x00020000u)
            throw new ConversionException("不支持的字体 sfnt 版本。");

        int numTables = U16(data, faceOffset + 4);
        EnsureRange(data, faceOffset + 12, numTables * 16);
        _tables = new Dictionary<string, (int, int)>(numTables, StringComparer.Ordinal);
        for (int i = 0; i < numTables; i++)
        {
            int rec = faceOffset + 12 + i * 16;
            string tag = Encoding.ASCII.GetString(data, rec, 4);
            int offset = (int)U32(data, rec + 8);
            int length = (int)U32(data, rec + 12);
            EnsureRange(data, offset, length);
            _tables[tag] = (offset, length);
        }

        var head = RequireTable("head");
        UnitsPerEm = U16(data, head.Offset + 18);
        if (UnitsPerEm == 0)
            throw new ConversionException("字体 head 表的 unitsPerEm 无效。");
        XMin = I16(data, head.Offset + 36);
        YMin = I16(data, head.Offset + 38);
        XMax = I16(data, head.Offset + 40);
        YMax = I16(data, head.Offset + 42);

        // 样式位：head.macStyle（偏移 44）bit0 粗体 / bit1 斜体；OS/2.fsSelection（偏移 62）bit5 粗体 / bit0 斜体。
        // 两处都是 OS/2 规范要求同步写入的标记，取或集以兼容只写其中一个的字体。
        int macStyle = head.Length >= 46 ? U16(data, head.Offset + 44) : 0;
        int fsSelection = 0;
        if (_tables.TryGetValue("OS/2", out var os2) && os2.Length >= 64)
            fsSelection = U16(data, os2.Offset + 62);
        IsBold = (macStyle & 0x0001) != 0 || (fsSelection & 0x0020) != 0;
        IsItalic = (macStyle & 0x0002) != 0 || (fsSelection & 0x0001) != 0;

        var hhea = RequireTable("hhea");
        Ascent = I16(data, hhea.Offset + 4);
        Descent = I16(data, hhea.Offset + 6);
        LineGap = I16(data, hhea.Offset + 8);
        int numOfLongHorMetrics = U16(data, hhea.Offset + 34);

        var maxp = RequireTable("maxp");
        NumGlyphs = U16(data, maxp.Offset + 4);
        if (NumGlyphs == 0)
            throw new ConversionException("字体 maxp 表的 numGlyphs 无效。");

        var hmtx = RequireTable("hmtx");
        _advances = new int[NumGlyphs];
        int longMetricCount = Math.Min(numOfLongHorMetrics, NumGlyphs);
        EnsureRange(data, hmtx.Offset, longMetricCount * 4);
        for (int gid = 0; gid < longMetricCount; gid++)
            _advances[gid] = U16(data, hmtx.Offset + gid * 4);

        if (longMetricCount > 0)
        {
            int lastAdvance = _advances[longMetricCount - 1];
            for (int gid = longMetricCount; gid < NumGlyphs; gid++)
                _advances[gid] = lastAdvance;
        }

        PostScriptName = postScriptName;
        if (requireCmap)
        {
            UnicodeToGlyph = ParseCmap();
            GlyphToUnicode = InvertCmap(UnicodeToGlyph);
        }
        else
        {
            // 调用方只需度量/表信息（unitsPerEm、子集 numGlyphs 校验）时跳过 cmap：
            // 大字体可省去数万条映射构建；子集字体也可能已无可解析的 Unicode 子表（如仅含 .notdef）
            UnicodeToGlyph = EmptyUnicodeMap;
            GlyphToUnicode = EmptyGlyphMap;
        }
    }

    private static readonly Dictionary<uint, ushort> EmptyUnicodeMap = new();
    private static readonly Dictionary<ushort, uint> EmptyGlyphMap = new();

    /// <param name="requireCmap">
    /// 是否必须解析出可用的 Unicode cmap（format 4/12）。为 false 时不解析 cmap，
    /// <see cref="UnicodeToGlyph"/> / <see cref="GlyphToUnicode"/> 为空字典。
    /// </param>
    public static TrueTypeFont Parse(byte[] data, int faceIndex, bool requireCmap = true)
    {
        if (data is null || data.Length < 12)
            throw new ConversionException("字体字节过短，不是有效的 SFNT/TTC 文件。");
        if (faceIndex < 0)
            throw new ConversionException("字体 face 索引无效。");

        int faceOffset = 0;
        uint tag = U32(data, 0);
        if (tag == TtcTag)
        {
            EnsureRange(data, 8, 4);
            uint numFonts = U32(data, 8);
            if ((uint)faceIndex >= numFonts)
                throw new ConversionException("TTC 字体不包含请求的 face 索引。");
            int offsetPos = 12 + faceIndex * 4;
            EnsureRange(data, offsetPos, 4);
            faceOffset = (int)U32(data, offsetPos);
            EnsureRange(data, faceOffset, 12);
        }

        string name = ReadPostScriptName(data, faceOffset);
        return new TrueTypeFont(data, faceOffset, name, requireCmap);
    }

    public int GetAdvanceWidth(ushort glyphId)
    {
        if (glyphId >= _advances.Length)
            throw new ConversionException("字形索引超出字体 numGlyphs 范围。");
        return _advances[glyphId];
    }

    /// <summary>查找字体表在文件字节中的范围；表不存在返回 false。</summary>
    public bool TryGetTableRange(string tag, out int offset, out int length)
    {
        if (_tables.TryGetValue(tag, out var table))
        {
            offset = table.Offset;
            length = table.Length;
            return true;
        }
        offset = 0;
        length = 0;
        return false;
    }

    /// <summary>复制指定字体表的原始字节；表不存在时抛出 <see cref="ConversionException"/>。</summary>
    public byte[] GetTableData(string tag)
    {
        if (!_tables.TryGetValue(tag, out var table))
            throw new ConversionException("字体缺少必需表：" + tag);
        return _data.AsSpan(table.Offset, table.Length).ToArray();
    }

    /// <summary>按 PDF 1000 单位字体空间计算 /W 宽度值。</summary>
    public int GetWidthInThousandths(ushort glyphId)
        => (int)Math.Round(GetAdvanceWidth(glyphId) * 1000.0 / UnitsPerEm, MidpointRounding.AwayFromZero);

    private (int Offset, int Length) RequireTable(string tag)
    {
        if (!_tables.TryGetValue(tag, out var table))
            throw new ConversionException("字体缺少必需表：" + tag);
        return table;
    }

    private static string ReadPostScriptName(byte[] data, int faceOffset)
    {
        int numTables = U16(data, faceOffset + 4);
        for (int i = 0; i < numTables; i++)
        {
            int rec = faceOffset + 12 + i * 16;
            if (Encoding.ASCII.GetString(data, rec, 4) != "name") continue;

            int offset = (int)U32(data, rec + 8);
            int length = (int)U32(data, rec + 12);
            EnsureRange(data, offset, length);
            if (length < 6) break;

            int count = U16(data, offset + 2);
            int stringOffset = offset + U16(data, offset + 4);
            EnsureRange(data, stringOffset, 0);

            string? fallback = null;
            for (int r = 0; r < count; r++)
            {
                int recPos = offset + 6 + r * 12;
                EnsureRange(data, recPos, 12);
                int platformId = U16(data, recPos);
                int encodingId = U16(data, recPos + 2);
                int nameId = U16(data, recPos + 6);
                int strLen = U16(data, recPos + 8);
                int strOff = U16(data, recPos + 10);
                if (nameId != 6 && nameId != 4) continue;
                if (platformId != 3 && platformId != 0) continue;
                if (platformId == 3 && encodingId != 1 && encodingId != 10) continue;

                EnsureRange(data, stringOffset + strOff, strLen);
                string raw = Encoding.BigEndianUnicode.GetString(data, stringOffset + strOff, strLen);
                string clean = SanitizePdfName(raw);
                if (clean.Length == 0) continue;
                if (nameId == 6) return clean;
                fallback ??= clean;
            }
            return fallback ?? "Font";
        }
        return "Font";
    }

    private static string SanitizePdfName(string value)
    {
        var sb = new StringBuilder(value.Length);
        foreach (char c in value)
        {
            if (c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' || c >= '0' && c <= '9')
                sb.Append(c);
            else if (c == '-' || c == '_' || c == '+')
                sb.Append(c);
        }
        return sb.ToString();
    }

    private Dictionary<uint, ushort> ParseCmap()
    {
        var cmap = RequireTable("cmap");
        int numTables = U16(_data, cmap.Offset + 2);
        EnsureRange(_data, cmap.Offset + 4, numTables * 8);

        int bestOffset = -1;
        int bestFormat = -1;
        int bestScore = -1;
        for (int i = 0; i < numTables; i++)
        {
            int rec = cmap.Offset + 4 + i * 8;
            int platformId = U16(_data, rec);
            int encodingId = U16(_data, rec + 2);
            int subOffset = cmap.Offset + (int)U32(_data, rec + 4);
            EnsureRange(_data, subOffset, 2);
            int format = U16(_data, subOffset);
            if (format != 4 && format != 12) continue;

            int score = (platformId, encodingId, format) switch
            {
                (3, 10, 12) => 100,
                (0, _, 12) => 95,
                (0, _, 4) => 90,
                (3, 1, 4) => 85,
                _ => 10
            };
            if (score > bestScore)
            {
                bestScore = score;
                bestFormat = format;
                bestOffset = subOffset;
            }
        }

        if (bestOffset < 0)
        {
            var found = new List<string>();
            for (int i = 0; i < numTables; i++)
            {
                int rec = cmap.Offset + 4 + i * 8;
                int subOffset = cmap.Offset + (int)U32(_data, rec + 4);
                found.Add($"{U16(_data, rec)}/{U16(_data, rec + 2)}:fmt{U16(_data, subOffset)}");
            }
            throw new ConversionException(
                "字体 cmap 表缺少可用的 Unicode 子表（format 4/12）：" + string.Join(", ", found));
        }

        return bestFormat == 12 ? ParseCmapFormat12(bestOffset) : ParseCmapFormat4(bestOffset);
    }

    private Dictionary<uint, ushort> ParseCmapFormat12(int subOffset)
    {
        EnsureRange(_data, subOffset, 16);
        uint nGroups = U32(_data, subOffset + 12);
        if (nGroups > 1_000_000u)
            throw new ConversionException("字体 cmap format 12 组数异常。");
        EnsureRange(_data, subOffset + 16, (int)nGroups * 12);

        var map = new Dictionary<uint, ushort>();
        for (int i = 0; i < (int)nGroups; i++)
        {
            int pos = subOffset + 16 + i * 12;
            uint start = U32(_data, pos);
            uint end = U32(_data, pos + 4);
            uint startGid = U32(_data, pos + 8);
            if (end < start || (ulong)(end - start) + startGid > (ulong)NumGlyphs) continue;
            for (uint c = start; c <= end; c++)
                map.TryAdd(c, (ushort)(startGid + (c - start)));
        }
        return map;
    }

    private Dictionary<uint, ushort> ParseCmapFormat4(int subOffset)
    {
        EnsureRange(_data, subOffset, 16);
        int segCount = U16(_data, subOffset + 6) / 2;
        if (segCount == 0)
            throw new ConversionException("字体 cmap format 4 段数为 0。");

        int endCodeOffset = subOffset + 14;
        int startCodeOffset = endCodeOffset + segCount * 2 + 2;
        int idDeltaOffset = startCodeOffset + segCount * 2;
        int idRangeOffsetOffset = idDeltaOffset + segCount * 2;
        EnsureRange(_data, idRangeOffsetOffset, segCount * 2);

        var map = new Dictionary<uint, ushort>();
        for (int i = 0; i < segCount; i++)
        {
            int endCode = U16(_data, endCodeOffset + i * 2);
            int startCode = U16(_data, startCodeOffset + i * 2);
            if (startCode == 0xFFFF) break;
            int idDelta = I16(_data, idDeltaOffset + i * 2);
            int idRangeOffset = U16(_data, idRangeOffsetOffset + i * 2);

            for (int c = startCode; c <= endCode; c++)
            {
                int gid;
                if (idRangeOffset == 0)
                {
                    gid = (c + idDelta) & 0xFFFF;
                }
                else
                {
                    int glyphIndexAddress = idRangeOffsetOffset + i * 2 + idRangeOffset + (c - startCode) * 2;
                    EnsureRange(_data, glyphIndexAddress, 2);
                    gid = U16(_data, glyphIndexAddress);
                    if (gid != 0)
                        gid = (gid + idDelta) & 0xFFFF;
                }
                if (gid > 0 && gid < NumGlyphs)
                    map.TryAdd((uint)c, (ushort)gid);
            }
        }
        return map;
    }

    private static Dictionary<ushort, uint> InvertCmap(IReadOnlyDictionary<uint, ushort> unicodeToGlyph)
    {
        var result = new Dictionary<ushort, uint>();
        foreach (var pair in unicodeToGlyph)
        {
            if (!result.TryGetValue(pair.Value, out uint existing) || pair.Key < existing)
                result[pair.Value] = pair.Key;
        }
        return result;
    }

    private static void EnsureRange(byte[] data, int offset, int length)
    {
        if (offset < 0 || length < 0 || (long)offset + length > data.Length)
            throw new ConversionException("字体表偏移越界，文件可能损坏。");
    }

    private static ushort U16(byte[] d, int o) => (ushort)((d[o] << 8) | d[o + 1]);
    private static short I16(byte[] d, int o) => unchecked((short)U16(d, o));
    private static uint U32(byte[] d, int o)
        => ((uint)d[o] << 24) | ((uint)d[o + 1] << 16) | ((uint)d[o + 2] << 8) | d[o + 3];
}

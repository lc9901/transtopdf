using System.Text;

namespace Transtopdf.Core;

/// <summary>
/// OpenType 'CFF ' 表（CFF 1.x）只读解析：判断是否 CID-keyed、读取 ROS 与 charset（GID→CID）。
/// 写入器嵌入 CIDFontType0C 时依赖 ISO 32000-1 §9.7.4.2 的字形选择规则：
/// name-keyed CFF 直接把 CID 当作 GID；CID-keyed CFF 通过 charset 把 CID 映射到 GID，
/// 因此需要读取子集 CFF 的 charset 才能得到每个字形对应的 PDF CID。
/// 只解析所需结构，所有偏移读取均做边界校验。
/// </summary>
internal sealed class CffFont
{
    /// <summary>CFF 规范的预定义字符串 SID 0..390（均为字形名）；ROS 的 registry/ordering 实际使用自定义 SID。</summary>
    private const int StandardStringsCount = 391;
    /// <summary>CFF 表体积上限，防止损坏字体导致超大内存分配。</summary>
    private const int MaxTableBytes = 64 * 1024 * 1024;

    private readonly byte[] _data;
    private readonly int[]? _cidByGid;

    /// <summary>是否 CID-keyed（Top DICT 含 ROS 运算符 12 30）。</summary>
    public bool IsCidKeyed { get; }
    /// <summary>CharStrings INDEX 项数（字形数，含 0 号 .notdef）。</summary>
    public int NumGlyphs { get; }
    /// <summary>CIDSystemInfo 的 Registry；name-keyed 时为默认 "Adobe"。</summary>
    public string Registry { get; }
    /// <summary>CIDSystemInfo 的 Ordering；name-keyed 时为默认 "Identity"。</summary>
    public string Ordering { get; }
    /// <summary>CIDSystemInfo 的 Supplement。</summary>
    public int Supplement { get; }

    private CffFont(bool isCidKeyed, int numGlyphs, string registry, string ordering, int supplement, int[]? cidByGid)
    {
        IsCidKeyed = isCidKeyed;
        NumGlyphs = numGlyphs;
        Registry = registry;
        Ordering = ordering;
        Supplement = supplement;
        _cidByGid = cidByGid;
    }

    /// <summary>
    /// 解析 CFF 表。只支持 CFF 1.x；CFF2（可变字体）明确抛出 <see cref="ConversionException"/>。
    /// </summary>
    public static CffFont Parse(byte[] data, int tableOffset, int tableLength)
    {
        if (data is null) throw new ArgumentNullException(nameof(data));
        if (tableOffset < 0 || tableLength < 4 || (long)tableOffset + tableLength > data.Length)
            throw new ConversionException("CFF 表偏移或长度无效，字体可能损坏。");
        if (tableLength > MaxTableBytes)
            throw new ConversionException("CFF 表体积超过安全上限。");

        int major = data[tableOffset];
        if (major != 1)
        {
            throw new ConversionException(major == 2
                ? "暂不支持 CFF2 可变字体子集化（仅支持 CFF 1.x）。"
                : "不支持的 CFF 版本（仅支持 CFF 1.x）。");
        }

        int hdrSize = data[tableOffset + 2];
        if (hdrSize < 4 || hdrSize > tableLength)
            throw new ConversionException("CFF 表头长度无效。");

        int end = tableOffset + tableLength;
        int pos = tableOffset + hdrSize;

        // 依次跳过 Name INDEX、Top DICT INDEX，读取 String INDEX；Global Subr INDEX 不参与解析
        var nameIdx = ReadIndexHeader(data, pos, end);
        if (nameIdx.Count == 0)
            throw new ConversionException("CFF Name INDEX 为空。");
        pos = nameIdx.End;

        var topIdx = ReadIndexHeader(data, pos, end);
        if (topIdx.Count != 1)
            throw new ConversionException("CFF Top DICT INDEX 应仅包含一个字体字典。");
        pos = topIdx.End;

        var stringIdx = ReadIndexHeader(data, pos, end);

        var (topStart, topEnd) = IndexItem(topIdx, data, 0);
        var top = ParseDict(data, topStart, topEnd);

        if (!top.TryGetValue(17, out var charStringsOp) || charStringsOp.Count < 1)
            throw new ConversionException("CFF Top DICT 缺少 CharStrings 偏移。");
        int charStringsOffset = charStringsOp[0];
        if (charStringsOffset <= 0 || tableOffset + charStringsOffset >= end)
            throw new ConversionException("CFF CharStrings 偏移无效。");
        var charStringsIdx = ReadIndexHeader(data, tableOffset + charStringsOffset, end);
        int numGlyphs = charStringsIdx.Count;
        if (numGlyphs <= 0 || numGlyphs > 0xFFFF)
            throw new ConversionException("CFF CharStrings 字形数无效。");

        bool isCidKeyed = top.TryGetValue(1230, out var ros) && ros.Count >= 3;
        string registry = "Adobe";
        string ordering = "Identity";
        int supplement = 0;
        int[]? cidByGid = null;

        if (isCidKeyed)
        {
            registry = ResolveString(data, stringIdx, ros![0]);
            ordering = ResolveString(data, stringIdx, ros[1]);
            if (registry.Length == 0) registry = "Adobe";
            if (ordering.Length == 0) ordering = "Identity";
            supplement = ros[2];
            if (supplement < 0) supplement = 0;

            if (!top.TryGetValue(15, out var charsetOp) || charsetOp.Count < 1)
                throw new ConversionException("CID-keyed CFF 缺少 charset。");
            cidByGid = ParseCharset(data, tableOffset + charsetOp[0], end, numGlyphs, charsetOp[0]);
        }

        return new CffFont(isCidKeyed, numGlyphs, registry, ordering, supplement, cidByGid);
    }

    /// <summary>
    /// 字形索引对应的 PDF CID：name-keyed CFF 按 ISO 32000-1 §9.7.4.2 直接以 GID 作 CID；
    /// CID-keyed CFF 返回 charset 记录的 CID（0 号字形固定为 0）。越界返回 -1。
    /// </summary>
    public int GetCid(int glyphId)
    {
        if (glyphId < 0 || glyphId >= NumGlyphs) return -1;
        if (!IsCidKeyed) return glyphId;
        return _cidByGid![glyphId];
    }

    private readonly struct IndexHeader
    {
        public readonly int Count;
        public readonly int End;
        public readonly int OffSize;
        public readonly int OffsetArrayPos;
        public readonly int DataStart;

        public IndexHeader(int count, int end, int offSize, int offsetArrayPos, int dataStart)
        {
            Count = count;
            End = end;
            OffSize = offSize;
            OffsetArrayPos = offsetArrayPos;
            DataStart = dataStart;
        }
    }

    private static IndexHeader ReadIndexHeader(byte[] data, int pos, int end)
    {
        if (pos < 0 || pos + 2 > end)
            throw new ConversionException("CFF INDEX 位置越界。");
        int count = U16(data, pos);
        if (count == 0)
            return new IndexHeader(0, pos + 2, 0, 0, 0);
        if (pos + 3 > end)
            throw new ConversionException("CFF INDEX 头不完整。");
        int offSize = data[pos + 2];
        if (offSize < 1 || offSize > 4)
            throw new ConversionException("CFF INDEX offSize 无效。");

        long offsetArrayPos = pos + 3L;
        long dataStart = offsetArrayPos + (long)(count + 1) * offSize;
        if (dataStart > end)
            throw new ConversionException("CFF INDEX 偏移数组越界。");

        uint first = ReadOffset(data, (int)offsetArrayPos, offSize);
        uint last = ReadOffset(data, (int)(offsetArrayPos + (long)count * offSize), offSize);
        if (first != 1 || last < 1 || dataStart + last - 1 > end)
            throw new ConversionException("CFF INDEX 数据区偏移无效。");

        return new IndexHeader(count, (int)(dataStart + last - 1), offSize, (int)offsetArrayPos, (int)dataStart);
    }

    private static (int Start, int End) IndexItem(IndexHeader idx, byte[] data, int item)
    {
        if (item < 0 || item >= idx.Count)
            throw new ConversionException("CFF INDEX 项索引越界。");
        uint a = ReadOffset(data, idx.OffsetArrayPos + item * idx.OffSize, idx.OffSize);
        uint b = ReadOffset(data, idx.OffsetArrayPos + (item + 1) * idx.OffSize, idx.OffSize);
        if (a < 1 || b < a)
            throw new ConversionException("CFF INDEX 项偏移无效。");
        int start = idx.DataStart + (int)a - 1;
        int stop = idx.DataStart + (int)b - 1;
        if (start > stop)
            throw new ConversionException("CFF INDEX 项范围无效。");
        return (start, stop);
    }

    private static string ResolveString(byte[] data, IndexHeader stringIdx, int sid)
    {
        if (sid < StandardStringsCount) return "";
        int item = sid - StandardStringsCount;
        if (item < 0 || item >= stringIdx.Count) return "";
        var (start, stop) = IndexItem(stringIdx, data, item);
        if (stop - start > 256) return "";
        return Encoding.Latin1.GetString(data, start, stop - start);
    }

    private static Dictionary<int, List<int>> ParseDict(byte[] data, int start, int end)
    {
        var result = new Dictionary<int, List<int>>();
        var operands = new List<int>();
        int p = start;
        while (p < end)
        {
            int b0 = data[p++];
            if (b0 <= 21)
            {
                int op = b0;
                if (b0 == 12)
                {
                    if (p >= end) throw new ConversionException("CFF DICT 双字节运算符不完整。");
                    op = 1200 + data[p++];
                }
                result[op] = new List<int>(operands);
                operands.Clear();
            }
            else if (b0 == 28)
            {
                if (p + 2 > end) throw new ConversionException("CFF DICT 操作数越界。");
                operands.Add((short)((data[p] << 8) | data[p + 1]));
                p += 2;
            }
            else if (b0 == 29)
            {
                if (p + 4 > end) throw new ConversionException("CFF DICT 操作数越界。");
                operands.Add((int)ReadU32(data, p));
                p += 4;
            }
            else if (b0 == 30)
            {
                // 实数操作数：消耗 nibble 直至 0xF 结束标记；本解析不依赖具体数值
                bool done = false;
                while (p < end && !done)
                {
                    int b = data[p++];
                    done = (b >> 4) == 0x0F || (b & 0x0F) == 0x0F;
                }
                if (!done) throw new ConversionException("CFF DICT 实数操作数未终止。");
                operands.Add(0);
            }
            else if (b0 == 255)
            {
                if (p + 4 > end) throw new ConversionException("CFF DICT 操作数越界。");
                operands.Add((int)ReadU32(data, p));
                p += 4;
            }
            else if (b0 >= 32 && b0 <= 246)
            {
                operands.Add(b0 - 139);
            }
            else if (b0 >= 247 && b0 <= 250)
            {
                if (p >= end) throw new ConversionException("CFF DICT 操作数越界。");
                operands.Add((b0 - 247) * 256 + data[p++] + 108);
            }
            else if (b0 >= 251 && b0 <= 254)
            {
                if (p >= end) throw new ConversionException("CFF DICT 操作数越界。");
                operands.Add(-(b0 - 251) * 256 - data[p++] - 108);
            }
            else
            {
                throw new ConversionException("CFF DICT 操作数编码无效。");
            }
        }
        return result;
    }

    private static int[] ParseCharset(byte[] data, int pos, int end, int numGlyphs, int charsetOffset)
    {
        // CID-keyed 字体必须携带显式 charset；偏移 0/1/2 为预定义字符集，只能用于 name-keyed
        if (charsetOffset <= 2 || pos < 0 || pos >= end)
            throw new ConversionException("CID-keyed CFF 的 charset 偏移无效。");

        var cidByGid = new int[numGlyphs];
        cidByGid[0] = 0;
        int format = data[pos++];
        int gid = 1;
        switch (format)
        {
            case 0:
                if ((long)pos + 2L * (numGlyphs - 1) > end)
                    throw new ConversionException("CFF charset（格式 0）数据越界。");
                for (; gid < numGlyphs; gid++)
                {
                    cidByGid[gid] = U16(data, pos);
                    pos += 2;
                }
                break;
            case 1:
            case 2:
                while (gid < numGlyphs)
                {
                    int need = format == 1 ? 3 : 4;
                    if (pos + need > end)
                        throw new ConversionException("CFF charset（范围格式）数据越界。");
                    int first = U16(data, pos);
                    pos += 2;
                    int nLeft;
                    if (format == 1)
                    {
                        nLeft = data[pos++];
                    }
                    else
                    {
                        nLeft = U16(data, pos);
                        pos += 2;
                    }
                    if (gid + nLeft >= numGlyphs + 1)
                        throw new ConversionException("CFF charset 项数超过字形数。");
                    for (int k = 0; k <= nLeft; k++)
                    {
                        int cid = first + k;
                        if (cid > 0xFFFF)
                            throw new ConversionException("CFF charset 的 CID 超出 16 位范围。");
                        cidByGid[gid++] = cid;
                    }
                }
                break;
            default:
                throw new ConversionException("CFF charset 格式无效：" + format.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        return cidByGid;
    }

    private static uint ReadOffset(byte[] data, int pos, int size)
    {
        uint value = 0;
        for (int i = 0; i < size; i++)
            value = (value << 8) | data[pos + i];
        return value;
    }

    private static ushort U16(byte[] data, int pos) => (ushort)((data[pos] << 8) | data[pos + 1]);
    private static uint ReadU32(byte[] data, int pos)
        => ((uint)data[pos] << 24) | ((uint)data[pos + 1] << 16) | ((uint)data[pos + 2] << 8) | data[pos + 3];
}

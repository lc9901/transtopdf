using System.Buffers;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
namespace Transtopdf.Core;

/// <summary>
/// HarfBuzzSharp 自带 native libHarfBuzzSharp 的 P/Invoke 封装。
/// 托管 API 未暴露 hb-subset，子集化与整形统一走此入口，确保 GID 来源一致。
/// </summary>
internal static class HarfBuzzNative
{
    private const string Library = "libHarfBuzzSharp";

    // hb-blob.h: HB_MEMORY_MODE_DUPLICATE = 0（由 HarfBuzz 立即复制，避免固定托管数组）
    private const uint HbMemoryModeDuplicate = 0;

    // hb-subset.h: HB_SUBSET_FLAGS_RETAIN_GIDS = 0x00000002u
    private const uint HbSubsetFlagsRetainGids = 0x00000002u;

    // hb-map.h: HB_MAP_VALUE_INVALID = 0xFFFFFFFFu
    private const uint HbMapValueInvalid = 0xFFFFFFFFu;

    // hb-buffer.h: HB_BUFFER_CLUSTER_LEVEL_MONOTONE_CHARACTERS = 1
    private const uint HbBufferClusterLevelMonotoneCharacters = 1;

    // hb_glyph_info_t / hb_glyph_position_t 均为 5 × 4 字节顺序字段
    private const int GlyphRecordSize = 20;

    [DllImport(Library, EntryPoint = "hb_blob_create", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_blob_create(byte[] data, uint length, uint mode, IntPtr userData, IntPtr destroy);

    [DllImport(Library, EntryPoint = "hb_blob_get_length", CallingConvention = CallingConvention.Cdecl)]
    private static extern uint hb_blob_get_length(IntPtr blob);

    [DllImport(Library, EntryPoint = "hb_blob_get_data", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_blob_get_data(IntPtr blob, out uint length);

    [DllImport(Library, EntryPoint = "hb_blob_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_blob_destroy(IntPtr blob);

    [DllImport(Library, EntryPoint = "hb_face_count", CallingConvention = CallingConvention.Cdecl)]
    private static extern uint hb_face_count(IntPtr blob);

    [DllImport(Library, EntryPoint = "hb_face_create", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_face_create(IntPtr blob, uint index);

    [DllImport(Library, EntryPoint = "hb_face_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_face_destroy(IntPtr face);

    [DllImport(Library, EntryPoint = "hb_face_reference_blob", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_face_reference_blob(IntPtr face);

    [DllImport(Library, EntryPoint = "hb_font_create", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_font_create(IntPtr face);

    [DllImport(Library, EntryPoint = "hb_font_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_font_destroy(IntPtr font);

    [DllImport(Library, EntryPoint = "hb_buffer_create", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_buffer_create();

    [DllImport(Library, EntryPoint = "hb_buffer_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_buffer_destroy(IntPtr buffer);

    [DllImport(Library, EntryPoint = "hb_buffer_set_cluster_level", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_buffer_set_cluster_level(IntPtr buffer, uint level);

    [DllImport(Library, EntryPoint = "hb_buffer_add_utf8", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_buffer_add_utf8(IntPtr buffer, byte[] text, int textLength, uint itemOffset, int itemLength);

    [DllImport(Library, EntryPoint = "hb_buffer_guess_segment_properties", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_buffer_guess_segment_properties(IntPtr buffer);

    [DllImport(Library, EntryPoint = "hb_shape", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_shape(IntPtr font, IntPtr buffer, IntPtr features, uint numFeatures);

    [DllImport(Library, EntryPoint = "hb_buffer_get_glyph_infos", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_buffer_get_glyph_infos(IntPtr buffer, out uint length);

    [DllImport(Library, EntryPoint = "hb_buffer_get_glyph_positions", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_buffer_get_glyph_positions(IntPtr buffer, out uint length);

    [DllImport(Library, EntryPoint = "hb_subset_input_create_or_fail", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_input_create_or_fail();

    [DllImport(Library, EntryPoint = "hb_subset_input_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_subset_input_destroy(IntPtr input);

    [DllImport(Library, EntryPoint = "hb_subset_input_set_flags", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_subset_input_set_flags(IntPtr input, uint flags);

    [DllImport(Library, EntryPoint = "hb_subset_input_glyph_set", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_input_glyph_set(IntPtr input);

    [DllImport(Library, EntryPoint = "hb_set_add", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_set_add(IntPtr set, uint codepoint);

    [DllImport(Library, EntryPoint = "hb_subset_or_fail", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_or_fail(IntPtr face, IntPtr input);

    [DllImport(Library, EntryPoint = "hb_subset_plan_create_or_fail", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_plan_create_or_fail(IntPtr face, IntPtr input);

    [DllImport(Library, EntryPoint = "hb_subset_plan_old_to_new_glyph_mapping", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_plan_old_to_new_glyph_mapping(IntPtr plan);

    [DllImport(Library, EntryPoint = "hb_subset_plan_execute_or_fail", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr hb_subset_plan_execute_or_fail(IntPtr plan);

    [DllImport(Library, EntryPoint = "hb_subset_plan_destroy", CallingConvention = CallingConvention.Cdecl)]
    private static extern void hb_subset_plan_destroy(IntPtr plan);

    [DllImport(Library, EntryPoint = "hb_map_get", CallingConvention = CallingConvention.Cdecl)]
    private static extern uint hb_map_get(IntPtr map, uint key);

    /// <summary>一次性整形；重复调用请改用 <see cref="HarfBuzzFace"/> 复用 face/font。</summary>
    internal static IReadOnlyList<ShapedGlyph> ShapeOnce(byte[] fontData, int faceIndex, string text)
    {
        using var face = new HarfBuzzFace(fontData, faceIndex);
        return face.Shape(text);
    }

    /// <summary>一次性子集化（RETAIN_GIDS）；重复调用请改用 <see cref="HarfBuzzFace"/>。</summary>
    internal static byte[] SubsetOnce(byte[] fontData, int faceIndex, IReadOnlyCollection<ushort> glyphIds)
    {
        using var face = new HarfBuzzFace(fontData, faceIndex);
        return face.Subset(glyphIds);
    }

    /// <summary>一次性紧凑子集化（重编号 GID 并返回 old→new 映射）；用于 CFF 字体。</summary>
    internal static CompactSubsetResult SubsetCompactOnce(
        byte[] fontData, int faceIndex, IReadOnlyCollection<ushort> glyphIds)
    {
        using var face = new HarfBuzzFace(fontData, faceIndex);
        return face.SubsetCompact(glyphIds);
    }

    /// <summary>持有单个字体 face 的原生资源，支持整形与 RETAIN_GIDS 子集化。</summary>
    internal sealed class HarfBuzzFace : IDisposable
    {
        private IntPtr _blob;
        private IntPtr _face;
        private IntPtr _font;
        private bool _disposed;

        public HarfBuzzFace(byte[] fontData, int faceIndex)
        {
            if (fontData is null || fontData.Length == 0)
                throw new ConversionException("字体字节为空，无法创建 HarfBuzz face。");
            if (faceIndex < 0)
                throw new ConversionException("字体 face 索引无效。");

            _blob = hb_blob_create(fontData, (uint)fontData.Length, HbMemoryModeDuplicate, IntPtr.Zero, IntPtr.Zero);
            if (_blob == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建字体 blob。");

            uint faceCount = hb_face_count(_blob);
            if (faceCount == 0 || (uint)faceIndex >= faceCount)
            {
                throw new ConversionException(
                    string.Format(CultureInfo.InvariantCulture,
                        "TTC 字体不包含索引 {0} 的 face（共 {1} 个）。", faceIndex, faceCount));
            }

            _face = hb_face_create(_blob, (uint)faceIndex);
            if (_face == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建字体 face。");

            _font = hb_font_create(_face);
            if (_font == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建字体对象。");
        }

        /// <summary>整形文本，返回每个字形的 GID、原始 Unicode 及设计单位 advance/offset。</summary>
        public IReadOnlyList<ShapedGlyph> Shape(string text)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (text is null)
                throw new ArgumentNullException(nameof(text));
            if (text.Length == 0)
                return Array.Empty<ShapedGlyph>();

            byte[] utf8 = Encoding.UTF8.GetBytes(text);
            int[] clusterToCodepoint = BuildClusterToCodepoint(utf8);

            IntPtr buffer = hb_buffer_create();
            if (buffer == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建整形缓冲区。");

            try
            {
                hb_buffer_set_cluster_level(buffer, HbBufferClusterLevelMonotoneCharacters);
                hb_buffer_add_utf8(buffer, utf8, utf8.Length, 0, utf8.Length);
                hb_buffer_guess_segment_properties(buffer);
                hb_shape(_font, buffer, IntPtr.Zero, 0);

                IntPtr infoPtr = hb_buffer_get_glyph_infos(buffer, out uint infoLength);
                IntPtr posPtr = hb_buffer_get_glyph_positions(buffer, out uint posLength);
                if (infoLength == 0 || posLength < infoLength)
                    throw new ConversionException("HarfBuzz 整形结果不完整。");

                var glyphs = new ShapedGlyph[infoLength];
                for (int i = 0; i < infoLength; i++)
                {
                    int gid = Marshal.ReadInt32(infoPtr, i * GlyphRecordSize);
                    int cluster = Marshal.ReadInt32(infoPtr, i * GlyphRecordSize + 8);
                    int xAdvance = Marshal.ReadInt32(posPtr, i * GlyphRecordSize);
                    int xOffset = Marshal.ReadInt32(posPtr, i * GlyphRecordSize + 8);
                    int yOffset = Marshal.ReadInt32(posPtr, i * GlyphRecordSize + 12);

                    uint unicode = cluster >= 0 && cluster < clusterToCodepoint.Length
                        ? (uint)clusterToCodepoint[cluster]
                        : 0u;

                    glyphs[i] = new ShapedGlyph((ushort)gid, unicode, xAdvance, xOffset, yOffset);
                }

                return glyphs;
            }
            finally
            {
                hb_buffer_destroy(buffer);
            }
        }

        /// <summary>
        /// 以 RETAIN_GIDS 模式生成子集字体，保留原始 GID，内容流无需重写。
        /// 子集失败直接抛异常，禁止静默回退整份字体嵌入。
        /// </summary>
        public byte[] Subset(IReadOnlyCollection<ushort> glyphIds)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);

            IntPtr input = hb_subset_input_create_or_fail();
            if (input == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建子集输入。");

            IntPtr subsetFace = IntPtr.Zero;
            IntPtr subsetBlob = IntPtr.Zero;
            try
            {
                hb_subset_input_set_flags(input, HbSubsetFlagsRetainGids);
                IntPtr glyphSet = hb_subset_input_glyph_set(input);
                if (glyphSet == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 无法获取子集字形集合。");

                // .notdef 必须保留，否则阅读器渲染缺失字形时无回退轮廓
                hb_set_add(glyphSet, 0);
                if (glyphIds is not null)
                {
                    foreach (ushort gid in glyphIds)
                    {
                        if (gid != 0)
                            hb_set_add(glyphSet, gid);
                    }
                }

                subsetFace = hb_subset_or_fail(_face, input);
                if (subsetFace == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 字体子集化失败。");

                subsetBlob = hb_face_reference_blob(subsetFace);
                if (subsetBlob == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 无法读取子集字体字节。");

                uint length = hb_blob_get_length(subsetBlob);
                IntPtr data = hb_blob_get_data(subsetBlob, out uint actualLength);
                if (data == IntPtr.Zero || actualLength != length || length == 0)
                    throw new ConversionException("HarfBuzz 子集字体数据无效。");

                byte[] result = new byte[length];
                Marshal.Copy(data, result, 0, (int)length);
                return result;
            }
            finally
            {
                if (subsetBlob != IntPtr.Zero) hb_blob_destroy(subsetBlob);
                if (subsetFace != IntPtr.Zero) hb_face_destroy(subsetFace);
                hb_subset_input_destroy(input);
            }
        }

        /// <summary>
        /// 紧凑子集化：不设 RETAIN_GIDS，HarfBuzz 保留请求字形（含 GSUB 闭包）并重编号为连续 GID，
        /// 通过 subset_plan 的 old→new 映射回报旧 GID 的去向。
        /// CFF 字体必须用紧凑子集：CID-keyed 大字体（6 万字形）若保留 GID 空间，
        /// CharStrings INDEX / charset 的空槽位会带来约 190 KB 固定开销；紧凑子集仅数 KB。
        /// </summary>
        public CompactSubsetResult SubsetCompact(IReadOnlyCollection<ushort> glyphIds)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);

            IntPtr input = hb_subset_input_create_or_fail();
            if (input == IntPtr.Zero)
                throw new ConversionException("HarfBuzz 无法创建子集输入。");

            IntPtr plan = IntPtr.Zero;
            IntPtr subsetFace = IntPtr.Zero;
            IntPtr subsetBlob = IntPtr.Zero;
            try
            {
                IntPtr glyphSet = hb_subset_input_glyph_set(input);
                if (glyphSet == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 无法获取子集字形集合。");
                hb_set_add(glyphSet, 0);
                if (glyphIds is not null)
                {
                    foreach (ushort gid in glyphIds)
                    {
                        if (gid != 0)
                            hb_set_add(glyphSet, gid);
                    }
                }

                plan = hb_subset_plan_create_or_fail(_face, input);
                if (plan == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 字体子集计划创建失败。");

                IntPtr map = hb_subset_plan_old_to_new_glyph_mapping(plan);
                if (map == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 无法读取子集字形映射。");

                var glyphMap = new Dictionary<ushort, ushort>(glyphIds?.Count ?? 0);
                void Record(ushort oldGid)
                {
                    uint newGid = hb_map_get(map, oldGid);
                    if (newGid == HbMapValueInvalid || newGid > ushort.MaxValue)
                        throw new ConversionException("HarfBuzz 子集未保留请求的字形映射。");
                    glyphMap[oldGid] = (ushort)newGid;
                }
                Record(0);
                if (glyphIds is not null)
                {
                    foreach (ushort gid in glyphIds)
                    {
                        if (gid != 0)
                            Record(gid);
                    }
                }

                // 该 native 构建的 hb_subset_plan_execute_or_fail 与 hb_subset_or_fail 一样返回 face，
                // 需要再取 blob（与既有 Subset 的实现保持一致）
                subsetFace = hb_subset_plan_execute_or_fail(plan);
                if (subsetFace == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 字体子集化失败。");
                subsetBlob = hb_face_reference_blob(subsetFace);
                if (subsetBlob == IntPtr.Zero)
                    throw new ConversionException("HarfBuzz 无法读取子集字体字节。");
                uint length = hb_blob_get_length(subsetBlob);
                IntPtr data = hb_blob_get_data(subsetBlob, out uint actualLength);
                if (data == IntPtr.Zero || actualLength != length || length == 0)
                    throw new ConversionException("HarfBuzz 子集字体数据无效。");

                byte[] result = new byte[length];
                Marshal.Copy(data, result, 0, (int)length);
                return new CompactSubsetResult(result, glyphMap);
            }
            finally
            {
                if (subsetBlob != IntPtr.Zero) hb_blob_destroy(subsetBlob);
                if (subsetFace != IntPtr.Zero) hb_face_destroy(subsetFace);
                if (plan != IntPtr.Zero) hb_subset_plan_destroy(plan);
                hb_subset_input_destroy(input);
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_font != IntPtr.Zero) hb_font_destroy(_font);
            if (_face != IntPtr.Zero) hb_face_destroy(_face);
            if (_blob != IntPtr.Zero) hb_blob_destroy(_blob);
            _font = IntPtr.Zero;
            _face = IntPtr.Zero;
            _blob = IntPtr.Zero;
        }

        private static int[] BuildClusterToCodepoint(byte[] utf8)
        {
            var map = new int[utf8.Length + 1];
            int byteIndex = 0;
            while (byteIndex < utf8.Length)
            {
                OperationStatus status = Rune.DecodeFromUtf8(
                    utf8.AsSpan(byteIndex), out Rune rune, out int consumed);
                if (status != OperationStatus.Done)
                    throw new ConversionException("整形输入包含无效 UTF-8 序列。");

                int codepoint = rune.Value;
                for (int k = 0; k < consumed; k++)
                    map[byteIndex + k] = codepoint;
                byteIndex += consumed;
            }
            map[utf8.Length] = 0;
            return map;
        }
    }
}

/// <summary>紧凑子集结果：子集字体字节与旧 GID→新 GID 映射（覆盖请求的全部字形与 0 号字形）。</summary>
internal sealed record CompactSubsetResult(byte[] Data, IReadOnlyDictionary<ushort, ushort> GlyphMap);

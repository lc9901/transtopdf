# 子规则：PDF 输出、字体裁剪与图像嵌入约定

**读取时机**：任务涉及 `Transtopdf.Pdf`、`IPdfWriter`、字体子集化、图像嵌入、PDF 校验或依赖许可时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实。选型推导与实测数据在 `doc/01-总体方案与选型.md`。

---

## 1. 坐标系与单位（全链路统一）

- OOXML 用 twip（1 twip = 1/1440 in = 1/20 pt），EMU（1 EMU = 1/914400 in = 1/12700 pt）；PDF 用 **point（1 pt = 1/72 in）**，原点在**页面左下角**、Y 轴向上。
- 布局引擎统一以 PDF point 输出绘制指令；解析层只做单位换算，不自行决定页内位置。
- 文本基线、行高、单元格内边距、图片目标矩形必须显式换算，禁止混用单位。

## 2. 字体裁剪（硬指标，不得绕过）

流程：布局阶段按字体 face 收集实际绘制的 glyph ID 并集 → `hb-subset` 生成子集 → 写入 PDF 字体对象。

| 字体类型 | PDF 对象 | 子集字体流 |
|---|---|---|
| TrueType（TTF / TTC 单 face） | `Type0` / `CIDFontType2` + `/Encoding /Identity-H` + `/CIDToGIDMap /Identity` + `/W` + `/ToUnicode` | `/FontFile2` |
| CFF / OTF | `Type0` / `CIDFontType0` + `/Encoding /Identity-H` + `/W` + `/ToUnicode`（**不写** `/CIDToGIDMap`） | `/FontFile3`（`/Subtype /CIDFontType0C`，整表 `'CFF '` 裸字节 + `/Length1`） |

- **TrueType / TTC**：`hb-subset` 必须开 **`HB_SUBSET_FLAGS_RETAIN_GIDS`**：保留原 glyph ID，未用字形置空，内容流无需重写。
- **CFF / OTF**：必须用**紧凑子集**（不设 `RETAIN_GIDS`，否则 CID-keyed CFF 仍保留全部原 GID 空间，Noto Sans CJK 12 字子集达 690 KB），再用 `hb_subset_plan_old_to_new_glyph_mapping` 取 old→new GID 映射，经 `CFF ` 表 `charset` 把新 GID 还原为原 CID 作为 PDF 编码（ISO 32000-1 §9.7.4.2：name-keyed CFF 的 CID = 新 GID 直接查 CharStrings INDEX；CID-keyed CFF 用 charset 由 CID 反查 GID），内容流按新编码重写。实测 Noto Sans CJK SC（16.4 MB / 65,535 字形）12 字：紧凑子集 5,336 B、PDF 5,928 B（`RETAIN_GIDS` 为 689,584 B）。
- 注意：HarfBuzzSharp 15.0.0 native 的 `hb_subset_plan_execute_or_fail` 实际返回 **face 句柄**而非 blob，须再 `hb_face_reference_blob` 取字节；CFF2 可变字体明确抛错（暂不支持）。
- `hb-subset` 位于 HarfBuzzSharp 自带的 native `libharfbuzz` 中，托管 API 未暴露 `Subsetter`，通过 P/Invoke 调用；参数、结构体布局与返回值检查须有单元测试。
- TTC 先按 face index 抽取单 face 再子集化；face 由 `FontResolver.SelectFace` 按 PostScript 名精确匹配（`NSimSun` 不会错配到 `SimSun`）；`/BaseFont` 加 6 字母子集标签（如 `ABCDEF+SimSun`）；每个字体维护 `/ToUnicode` CMap 保证文本可检索、可抽取。
- 子集字体解析用 `TrueTypeFont.Parse(subset, 0, requireCmap: false)`：仅校验 `NumGlyphs > maxUsedGid`（RETAIN_GIDS 生效），不强制子集 cmap 可解析——仅含 `.notdef` 的字体组（整组 GID 0）子集 cmap 可能为空，不得据此抛错；若 cmap 存在仍校验 `UnicodeToGlyph[unicode] == gid` 防止重编号。
- 字体回退统一走 `FontResolver.ResolveForScript(family, bold, italic, eastAsian)`：目标字体缺中文字形（如 Arial 配中文）时按 `DefaultFontFamily` → `FontFallbacks` → `SimHei`/`Microsoft YaHei`/`SimSun` 回退；已知字体表含常规/粗体/斜体/粗斜体四变体，`Normalize` 后键去空格（`Times New Roman`→`timesnewroman`）。字体族名在本机找不到时，先按别名就近回退再落到默认字体：`FontResolver.FamilyAliases` 内置常见中文别名（华文仿宋→仿宋、华文楷体→楷体、华文中宋/方正小标宋简体→宋体、华文黑体/华文细黑→黑体、`*_GB2312` 变体等），DOCX 另把 `word/fontTable.xml` 的 `w:altName` 经 `RegisterAliases` 注入（每次转换独立实例，无全局状态）；原名命中本机字体时仍优先用原名。
- 合成斜体：`FontSource.SyntheticItalic` 由 `FontResolver` 在「请求斜体但选中文件不带斜体字形」时置位（判定 `TrueTypeFont.IsItalic`：`head.macStyle` bit1 / `OS/2.fsSelection` bit0，或 PostScript 名含 `Italic`/`Oblique`）；`PdfWriter.AppendText` 对该字体写文本矩阵 `1 0 0.213 1 x y Tm`（tan 12°），基线位置与 TJ 字距不变，不影响 `/ToUnicode` 抽取。自带斜体字形的字体（`ariali.ttf` 等）不得再叠加斜切。合成粗体：`FontSource.SyntheticBold` 由 `FontResolver.HasBoldGlyphs` 在「请求粗体但选中文件自带 `IsBold` 且 PostScript 名不含 Bold/Heavy/Black」时置位；`PdfWriter.AppendText` 用 `q`/`Q` 包裹该段文本，写 `RG` 描边色、`w` 线宽 `字号 × 0.04` 与 `2 Tr`（填充+描边）；DOCX/PPTX 合并相邻 run 须比较 `Bold`、XLSX/Markdown 比较 `SyntheticBold`，否则粗体会被并进常规片段丢失。字体无粗体变体时当前不做合成粗体。
- 子集失败时**不得静默回退整份嵌入**，必须报错或按 `ConversionOptions` 明确策略处理。
- 验收：中文样本（300–500 个不同汉字）嵌入字体流总量在几十~两百 KB 量级；PDFiumCore 抽取文本与源文档一致。

## 3. 图像嵌入分级

| 格式 | 方式 |
|---|---|
| JPEG | 字节透传为 Image XObject，`/Filter /DCTDecode`，不解码不重编码 |
| PNG | 解析 IHDR/IDAT，按 `/Predictor 15` 写 `/Filter /FlateDecode`；RGBA 拆出 `/SMask` 灰度蒙版 |
| BMP / GIF / TIFF / WEBP | 可选 SkiaSharp（MIT）解码为 RGBA 后编码为 JPEG 或 FlateDecode |
| EMF / WMF | SkiaSharp 无完整解析器；v1 输出占位图 + 明确告警，二期再接专门渲染器 |

图像尺寸、裁剪（`a:srcRect`）、旋转与 DPI 由布局引擎算成目标矩形；写入器只负责放置 XObject 与 `/CTM`。

## 4. 明确禁止与许可红线

- **禁止用 SkiaSharp 的 `SKDocument.CreatePdf` 生成 PDF**：官方 NuGet 构建未开启 `skia_use_harfbuzz` / `skia_pdf_subset_harfbuzz`，会整份嵌入字体（实测 5 个日文字符 → 8.16 MB PDF）。
- **禁止用 PDFiumCore 生成 PDF**：无字体子集化 API，编辑接口只是裸对象级；PDFiumCore 仅用于测试校验。
- **禁止引入**：
  - `SixLabors.ImageSharp` 3+（Split License，4.0 起直接依赖需构建期 license key）
  - QuestPDF（Community License 限制通用 PDF 生成库/SDK）
  - iText / PdfSharp / Aspose / IronPDF 等 AGPL 或商业库
  - 需商业授权的字体随包分发
- 主包运行时依赖只应有 `DocumentFormat.OpenXml`（MIT）+ `HarfBuzzSharp`（MIT）；SkiaSharp 与 PDFiumCore 不进主包依赖。

## 5. PDFiumCore 校验项（仅 `Transtopdf.Tests`）

每次端到端测试至少断言：
1. 文档可正常打开、页数与页面尺寸符合 `w:sectPr`；
2. 逐页渲染为位图，与基线页图做视觉回归比对；
3. 抽取全文文本与源文档一致（验证 `/ToUnicode` 在子集化后仍正确）；
4. 枚举嵌入字体流大小，确认未出现整字体嵌入；
5. 检查超链接注释、书签目标与图像数量。

## 6. PDF 结构合规

- 对象表与 xref 必须可被 PDFiumCore 与常见阅读器正常解析；使用对象流或增量更新时须有对应测试。
- 内容流使用 FlateDecode 压缩；图像与字体流同样压缩。
- 文档元数据（标题、作者、创建时间）来自 OOXML `core.xml`，不泄露宿主路径。

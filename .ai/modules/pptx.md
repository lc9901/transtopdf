# 子规则：PPTX 解析与映射领域约定

**读取时机**：任务涉及 `Transtopdf.Pptx`、PresentationML 元素映射、主题/版式继承、形状几何、幻灯片文本排版时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍与设计见 `doc/01-总体方案与选型.md`、`doc/04-PPTX转换设计.md`。

---

## 1. OOXML 包入口（DocumentFormat.OpenXml，命名空间 `p:` / `a:`）

| Part | 用途 |
|---|---|
| `ppt/presentation.xml` | `p:sldSz`（`cx`/`cy` EMU，缺省 4:3 9144000×6858000）、`p:sldIdLst/p:sldId@r:id` 幻灯片顺序、`p:notesSz` |
| `ppt/slides/slideN.xml` | 单张幻灯片：`p:cSld/p:bg`、`p:spTree`（`p:sp`/`p:pic`/`p:cxnSp`/`p:grpSp`/`p:graphicFrame`）、`p:clrMapOvr`、`p:sld@show` |
| `ppt/slideLayouts/slideLayoutN.xml` | 版式：占位符几何/文本样式、版式背景、`p:clrMapOvr` |
| `ppt/slideMasters/slideMasterN.xml` | 母版：`p:txStyles`（`titleStyle`/`bodyStyle`/`otherStyle`）、占位符、背景、`p:clrMap` |
| `ppt/theme/themeN.xml` | `a:clrScheme`（`dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink`）、`a:fontScheme`（`majorFont`/`minorFont` 的 `latin`/`ea`/`cs`）、`a:fmtScheme` |
| `ppt/media/*` | 图片二进制，由 `a:blip@r:embed` 按 `r:id` 关联 |
| `ppt/notesSlides/*` / `ppt/charts/*` / `ppt/diagrams/*` | 备注、图表、SmartArt；首版不渲染，图表降级占位 |
| `[Content_Types].xml` 与 `*.rels` | 内容类型与关系解析入口，禁止手工拼路径 |

关系一律通过 OpenXml 的 `GetPartById(r:id)` / 关系 API 获取，不按文件名猜测；`TargetMode="External"` 的外部关系不得下载。

## 2. 对象映射与处理要点

| 类别 | 元素 | 处理要点 |
|---|---|---|
| 页面与顺序 | `p:sldSz`、`p:sldIdLst` | 幻灯片尺寸即 PDF 页面尺寸（EMU ÷ 12700 → pt）；每张幻灯片一页；顺序按 `sldIdLst` 而非文件名；`p:sld@show="0"` 为隐藏幻灯片，默认跳过并告警 |
| 背景 | `p:bg` / `p:bgPr` / `p:bgRef` | 沿 slide → layout → master 继承；`bgPr` 可含 `a:solidFill`/`a:gradFill`/`a:blipFill`；`bgRef@idx` 指向主题 `fmtScheme.bgFillStyleLst`（1 起） |
| 占位符 | `p:ph@type` / `p:ph@idx` | 形状在 layout（找不到再 master）按 `idx` 匹配占位符；未指定 `type` 按 `obj`/`body` 处理；继承几何（`xfrm`）、`bodyPr`/`lstStyle` 与填充/线条，直接属性优先 |
| 文本默认样式 | `p:txStyles`、`a:lstStyle` | 母版 `titleStyle`/`bodyStyle`/`otherStyle` 按 `a:lvlNpPr` 分级；占位符文本再叠加 layout/master 占位符的 `lstStyle`；直接 `a:pPr`/`a:rPr` 优先。字体经 `FontResolver.ResolveForScript` 解析：中文段缺 CJK 字形时按 `DefaultFontFamily` → `FontFallbacks` → 系统 CJK 字体回退；斜体中文回退到 `SimHei` 等无斜体变体字体时由写入器合成斜切，`EmitLine` 合并相邻 run 须比较 `Italic` |
| 形状几何 | `a:xfrm`、`a:prstGeom`、`a:custGeom` | `off@x/@y`、`ext@cx/@cy`（EMU）；`rot` 单位为 1/60000 度，正值为顺时针，绕形状中心旋转；`flipH`/`flipV` 镜像；`p:grpSp` 子坐标按 `chOff`/`chExt` 映射：`x' = off.x + (x − chOff.x) × ext.cx / chExt.cx` |
| 填充与线条 | `a:solidFill`、`a:gradFill`、`a:noFill`、`a:blipFill`、`a:ln` | `srgbClr@val`/`schemeClr@val`/`prstClr@val`；`schemeClr` 下可带变换 `tint/shade/lumMod/lumOff/satMod/alpha/alphaMod`（`a:alpha@val` 为千分比 0..100000）；`a:ln@w` EMU，`a:prstDash@val`；形状无直接填充/线条时读 `p:style`（`lnRef`/`fillRef`/`effectRef`/`fontRef`） |
| 文本体 | `a:txBody` / `a:bodyPr` / `a:p` / `a:r` / `a:rPr` | `bodyPr@lIns/tIns/rIns/bIns` 缺省左/右 91440 EMU（7.2pt）、上/下 45720 EMU（3.6pt）；`anchor` 缺省 `t`；`wrap` 缺省 `square`，`none` 不换行；`a:rPr@sz` 为 1/100 pt（缺省 1800 → 18pt），`b`/`i`/`u`/`strike` 布尔属性，`baseline` 千分比（正上标/负下标）；`a:pPr@algn`（l/ctr/r/just/dist）、`@lvl` 0–8、`@marL`/`@indent` EMU；`a:lnSpc` 为百分比（`spcPct@val`，100000 = 100%）或磅值（`spcPts@val` 为 1/100 pt）；`a:buChar`/`a:buAutoNum@type`/`a:buNone`；`a:normAutofit@fontScale/@lnSpcReduction` |
| 图片 | `p:pic` / `p:blipFill` | `a:blip@r:embed` 取图片 part；`a:srcRect` 四边裁剪比例以 1/1000 百分数计（100000 = 100%），换算为 0..1 的 `ImageCrop`；`a:stretch/a:fillRect` 拉伸；JPEG/PNG 透传，其他格式走 `ConversionOptions.ImageFallback` |
| 线条/连接符 | `p:cxnSp` / `a:ln` | 复用直线绘制；箭头 `a:headEnd`/`a:tailEnd` 在 2.3 实现 |
| 组合 | `p:grpSp` | 递归解析子形状，坐标经 `chOff`/`chExt` 映射到父坐标系，再叠加父级旋转/翻转 |
| 表格 | `p:graphicFrame` → `a:tbl` | `a:tblGrid/a:gridCol@w` 定列宽；`a:tr@h` 行高（EMU）；`a:tc@gridSpan`/`@rowSpan`/`@hMerge`/`@vMerge`；`a:tcPr` 填充、`a:lnL/R/T/B` 边框、`a:marL/R/T/B` 内边距、`@anchor` 垂直对齐；行高不足时按文本增高并下推后续行 |
| 图表/SmartArt/OLE/媒体 | `c:chart`、`dgm:`、`p:oleObj`、`a:videoFile`/`a:audioFile` | 首版不解析内部，按外框降级占位 + 告警；`mc:AlternateContent` 只取一份（优先 `mc:Choice`） |
| 超链接 | `a:hlinkClick@r:id` | 2.4 起写 `PdfLinkAnnotation`，协议白名单复用 `LinkUriPolicy`（http/https/mailto） |
| 动画/切换 | `p:timing`、`p:transition` | 忽略（输出静态版式） |

## 3. 三个会导致渲染错误的硬事实

1. **主题字体是占位写法**：`a:latin@typeface="+mj-lt"`、`"+mn-ea"` 等必须经 `fontScheme` 的 `majorFont`/`minorFont` 解析成真实字体名；`a:sysClr`（如 `windowText`/`window`）要用其 `@lastClr` 取值。
2. **形状顺序与层叠**：`p:spTree` 子元素按文档顺序由底到顶绘制；`p:grpSp` 的 `off/ext` 与 `chOff/chExt` 不相等时必须做坐标映射，否则组内位置整体偏移。
3. **占位符继承有三层**：slide 直接属性 → layout 同名占位符 → master 同名占位符（再叠加 `txStyles`）；漏掉一层会导致文本框位置或字号与 PowerPoint 明显不同。

## 4. 安全与解析上限

- `XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；不自动下载外部关系。
- ZIP 条目数、单条目解压大小、总解压大小沿用 `ConversionOptions` 上限；条目路径做穿越检查。
- 缺失 slide/theme/layout、损坏图片、未知 `r:id`：明确告警或抛 `ConversionException`，不静默失败；不把 `TargetMode="External"` 当作本地 part 读取。
- 关系一律走 OpenXml API，不按 ZIP 文件名猜测 part 路径。

## 5. 阶段分级（与 `doc/04` 第 6 节一致）

- **2.1（已实现，2026-12-28）**：`presentation.xml`（`sldSz`、顺序、隐藏）、`slideN.xml`、图片 part；纯色/图片背景；`p:sp` 矩形与文本框基础排版、`p:pic` JPEG/PNG、直线；`PptxConverter` 门面；`RawPptx` 构造器、`PptxConverterTests` 与 P1 视觉样本。
- **2.2（已实现，2026-12-28）**：`SlideStyleResolver` 解析 `theme1.xml`（`clrScheme`/`fontScheme`/`fmtScheme`）、`p:clrMap`/`p:clrMapOvr`、`schemeClr` 变换与主题字体；`slide`→`layout`→`master` 背景/`bgRef`、占位符几何/`bodyPr`/`lstStyle`/`p:style` 与 `p:txStyles` 继承；项目符号/自动编号、多级缩进、百分比段距、`normAutofit`、`a:hlinkClick` 链接注释；`PptxStyleTests` 13 项与 P2 视觉样本。
- **2.3a（已实现，2026-12-28）**：`a:tbl` 单元格排版（列宽、行高自动增高、边框底纹、`gridSpan`/`rowSpan`/`hMerge`/`vMerge`）、`p:grpSp` 子坐标变换（`chOff`/`chExt` 等比缩放子坐标与字号），`PptxTableAndGroupTests` 5 项与 P3 视觉样本；不扩展 Core IR。注意：`hMerge`/`vMerge` 续格不额外占列、不重复绘制。
- **未来扩展（D16）**：精确非矩形几何与 `a:custGeom`、`rot`/`flip` 全支持、透明度/渐变精确渲染、线条虚线与箭头（需 Core 绘制指令扩展，属审批项）；`c:chart` 真实绘制、SmartArt/OLE/媒体、3D/阴影/发光、艺术字变形、竖排文本、备注页导出、动画/切换。详见 `PROGRESS.md`「未来扩展（PPTX）」P1–P11。
- **降级/占位**：图表、SmartArt、OLE、媒体、阴影/发光/3D、渐变（首色标纯色）、非矩形预设几何（外接矩形）、竖排文本、`alphaModFix`。
- **不做**：宏、ActiveX、动画/切换输出、外部数据连接。

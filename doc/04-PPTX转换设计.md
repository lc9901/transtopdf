# 04 · PPTX 转换设计（草案）

本文档定义 PPTX → PDF 的分层、数据模型、布局规则边界、对象范围与公开 API 契约。OOXML 元素映射与硬事实见 `.ai/modules/pptx.md`，PDF 输出与字体裁剪细节见 `.ai/modules/pdf-backend.md`。

状态：2026-12-28 起草（D15 启动阶段 2）；**常见内容 2.1、2.2、2.3a 均已实现并验证**（P1–P3 基线，146/146 通过）；按 D16「最常见 PPTX 内容满足要求」标准，PPTX 阶段完成并转入 XLSX，§5 的 Core 绘制指令扩展不再排期（低频项见 `PROGRESS.md`「未来扩展（PPTX）」）。

---

## 1. 流水线总览

```
pptx (ZIP/OOXML)
  └─ PptxParser（Transtopdf.Pptx）
       ├─ presentation.xml → 幻灯片顺序、p:sldSz 页面尺寸
       ├─ slide / slideLayout / slideMaster / theme → 继承链
       └─ PresentationModel（Transtopdf.Pptx 内部 IR）
            └─ SlideStyleResolver（继承解析：占位符、主题色、文本样式）
                 └─ PptxLayoutEngine
                      ├─ 形状几何与坐标变换（EMU → pt）
                      ├─ 文本排版（HarfBuzzSharp 整形与字宽测量）
                      ├─ 图片 / 线条 / 填充
                      └─ 输出每页 DrawCommand 列表 + 每字体 GlyphId 集合
                           └─ PdfWriter（Transtopdf.Pdf，不解剖 OOXML）
                                └─ PDF 字节流（每张幻灯片一页）
```

约束（同 D11）：解析层不调用 PDF API、不做几何测量；布局层是唯一几何来源；写入层不认识 OOXML；字体子集化、图片嵌入、PDF 序列化全部复用 `Transtopdf.Pdf`，不另起输出路径。

## 2. 演示文稿 IR 草案（`Transtopdf.Pptx` 内部类型，`internal`）

| 类型 | 职责 |
|---|---|
| `PresentationModel` | 根：幻灯片尺寸 `SlideWidth`/`SlideHeight`（pt）、`SlideModel` 列表（按 `p:sldIdLst` 顺序）、主题/母版/版式字典 |
| `SlideModel` | 单张幻灯片：背景（`BackgroundModel`）、形状树（`ShapeNode` 列表）、隐藏标记、所属 layout 引用 |
| `ShapeNode`（抽象） | 位置与变换（`ShapeTransform`：左上角 pt、宽高、旋转、flipH/flipV）、占位符引用（类型 + idx）、名称 |
| `AutoShapeNode` | `p:sp`：预设几何 `PresetGeometry` 或自定义路径（`PathFigure` + `PathSegment`）、填充、线条、文本体 |
| `TextBoxShapeNode` | 带 `a:txBody` 的文本框（单独类型便于测试，实际可与 `AutoShapeNode` 合并为 `HasText` 标记） |
| `PictureNode` | `p:pic`：图片 part（`PdfImageSource`）、裁剪 `ImageCrop`、填充模式（拉伸） |
| `ConnectorNode` | `p:cxnSp`：连接线，复用线条绘制 |
| `GroupNode` | `p:grpSp`：子形状 + 子坐标系变换（`chOff`/`chExt` → 外层 `off`/`ext` 的线性映射） |
| `TableFrameNode` | `a:tbl`（`p:graphicFrame`）：列宽、行高、单元格（文本体、填充、边框、合并跨度、内边距、垂直对齐） |
| `PlaceholderGraphicsNode` | 图表（`c:chart`）/ SmartArt（`dgm`）/ OLE / 媒体：仅记录外框与类型，布局时走占位 + 告警 |
| `TextBodyModel` | `a:txBody`：内边距（`lIns`/`tIns`/`rIns`/`bIns`）、垂直锚点（`anchor`）、换行开关（`wrap`）、`a:bodyPr` 自动调整模式（`noAutofit`/`normAutofit`/`spAutoFit`）、段落列表 |
| `TextParagraph` | 对齐、级别（`lvl`）、缩进（`marL`/`indent`）、行距（`lnSpc` 百分比或磅值）、段前段后、项目符号（`buNone`/`buChar`/`buAutoNum`）、`Inline` 序列（`TextRun` / 换行 `a:br` / 域 `a:fld`） |
| `TextRun` | 文本 + `RunStyle`（字体族 latin/ea、字号 pt、粗/斜/下划线/删除线、颜色含 alpha、`baseline` 上标/下标、字距 `spc`） |
| `FillModel` | `None` / `SolidFill(PdfColor, Alpha)` / `GradientFill`（首末色线性近似，待 2.3 评估）/ `BlipFill`（背景图片） |
| `LineModel` | 宽度、颜色、虚线样式（`prstDash`）、头尾箭头、连接样式 |
| `ShapeStyleRules` | `SlideStyleResolver` 解析后的主题色表（`clrScheme` + `schemeClr` 变换）与字体表（`fontScheme`）、`p:txStyles` 默认文本样式 |

主题色变换（`tint`/`shade`/`lumMod`/`lumOff`/`satMod`/`alpha`）在 `SlideStyleResolver` 内完成，布局引擎只拿最终 `PdfColor`/透明度。

## 3. 样式与单位

- 长度统一为 **PDF point**：`1 pt = 12700 EMU`；文本字号 `sz` 为 1/100 pt（2100 → 21pt，缺省 1800 → 18pt）。
- 坐标：幻灯片左上角为原点；布局层输出 `DrawCommand` 时转换为 PDF 坐标系（原点左下、Y 向上）。
- 继承顺序：`slide` 直接属性 → `slideLayout` → `slideMaster` → `theme`；占位符按 `type` + `idx` 在 layout 中查找（`title`/`body`/`ctrTitle`/`subTitle`/`dt`/`ftr`/`sldNum` 等），未找到回落 `idx` 匹配；文本默认样式按 `p:txStyles`（`titleStyle` / `bodyStyle` / `otherStyle`）逐级解析 `lvl1pPr`…`lvl9pPr`。
- 颜色：`srgbClr` 直接取值；`schemeClr` 按 theme `clrScheme` 取 `dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink` 再应用变换（`alpha` 换算为透明度，`tint`/`shade`/`lumMod`/`lumOff`/`satMod` 按 HSL 近似计算）；`prstClr` 支持常用预设名（black/white/red/…）。
- 主题字体：`+mj-lt`/`+mj-ea`/`+mn-lt`/`+mn-ea` 等引用 `fontScheme`；实际字体获取走 `FontResolver.ResolveForScript`（`ConversionOptions.FontDirectories`/`FontFallbacks`/`DefaultFontFamily`）：中文字符若请求字体不含 CJK 字形（如 Arial/Calibri）按 `DefaultFontFamily` → `FontFallbacks` → SimHei/微软雅黑/宋体回退，拉丁字符仍用请求字体（2026-12-29 修复）。斜体：中文字符回退到 `SimHei` 等无斜体变体的字体时由写入器做合成斜体（文本矩阵斜切 tan 12°），`Arial` 等自带斜体变体的西文仍用 `ariali.ttf` 真斜体；`EmitLine` 合并相邻 run 时比较 `Italic`，直体与斜体不合并（2026-12-29 补充）。

## 4. 布局引擎职责

| 领域 | 规则 |
|---|---|
| 画布与分页 | 每张幻灯片一页，页面尺寸直接取 `p:sldSz`（EMU ÷ 12700 得到 pt）；不跨页、不分栏；隐藏幻灯片 `p:sld@show="0"` 默认跳过并告警一次；动画与切换忽略（输出静态版式） |
| 背景 | `p:bg` 沿 slide → layout → master 继承；`bgPr` 支持纯色、`gradFill`（2.3 近似）、`blipFill` 图片；`bgRef` 按主题 `fmtScheme.bgFillStyleLst` 解析（2.2） |
| 形状几何 | `p:spTree` 内形状按文档顺序绘制；坐标 `a:xfrm`（`off`/`ext`）；`p:grpSp` 子形状按 `chOff`/`chExt` 映射到父坐标系；`rot` 绕中心旋转（需扩展绘制指令支持变换，见 §5 待确认）；`flipH`/`flipV` 镜像；预设几何先支持 rect/roundRect/ellipse/line/triangle/diamond/parallelogram/trapezoid/rightArrow/leftArrow 等常用集 |
| 填充与线条 | 纯色填充（含 alpha 透明）、`noFill`、`gradFill` 线性近似 + 告警一次；`a:ln` 线宽（EMU → pt）、颜色、`prstDash` 实线/虚线/点线、圆头/方头、头尾箭头（2.3）；形状无显式填充时按 `p:style` 引用主题样式（2.2） |
| 文本排版 | `a:txBody` 在形状去掉 `bodyPr` 内边距后的矩形内排版；`wrap="none"` 不换行并允许水平溢出；按字符/词边界断行（复用 Core 的 HarfBuzz 测量与断行工具）；行距 `lnSpc`（百分比按 1.2×字号折算、磅值直接用）、`spcBef`/`spcAft`、`marL`/`indent`、`algn`（l/ctr/r/just/dist）；项目符号与自动编号（`buChar`/`buAutoNum` 的 arabic/roman/alpha 等，2.2）；`anchor` 垂直对齐 t/ctr/b；`normAutofit` 按 `fontScale`/`lnSpcReduction` 或按溢出比例缩放字号、`spAutoFit` 扩框、`noAutofit` 截断并告警；`vert` 竖排与 `upright` 暂不支持，按水平排布并告警 |
| 图片 | `p:pic` 的 `a:blipFill`：`a:blip r:embed` 取图片 part，`a:srcRect` 裁剪比例复用 `ImageCrop`；`a:stretch/a:fillRect` 拉伸铺满；JPEG/PNG 透传，其余按 `ConversionOptions.ImageFallback`；`a:alphaModFix` 暂忽略并告警 |
| 表格 | `a:tbl`：列宽取 `a:tblGrid/a:gridCol@w`，行高取 `a:tr@h`（文本超出时行高自动增高并下推后续行）；单元格 `a:tc` 内文本按 `TextBodyModel` 排版；`tcPr` 填充、四边边框（`a:lnL/R/T/B`）、内边距（`marL/R/T/B`）、垂直对齐；`gridSpan` 横合并、`rowSpan` 纵合并（`hMerge`/`vMerge` 续格跳过） |
| 图表/SmartArt/OLE/媒体 | `p:graphicFrame` 内 `c:chart`、`dgm`、`p:oleObj`、音视频：按外框走 `ImageFallbackPolicy`（占位框 + 告警 / 跳过 / 抛 `ConversionException`）；不解析内部数据（二期视样本再评估柱/折线/饼图基础绘制） |
| 备注与批注 | 备注页（`notesSlides`）默认不导出；批注忽略 |
| 字形收集 | 与 DOCX 相同：每次 `DrawText` 累加实际 glyph ID 到 `(fontFace, style)` 集合，写入器统一子集化 |

## 5. Core 绘制指令扩展需求（待确认）

现有 `DrawCommand` 仅支持轴对齐矩形、线段、文本与整图（含裁剪）。PPTX 需要的增量：

| 需求 | 原因 | 建议 |
|---|---|---|
| 路径绘制 `DrawPathCommand`（M/L/C/Z，可填充可描边） | 预设几何（三角形/箭头/圆角矩形/椭圆）、`a:custGeom`、线条箭头 | Core 新增 `DrawPathCommand`（点列 + 闭合 + fill/stroke）与 `PdfPathCommand`；写入器输出 `m/l/c/re/h/f/S` 操作符 |
| 旋转与变换 | `a:xfrm@rot`（形状与文本整体旋转）、`flipH`/`flipV` | 写入器内容流 `q cm ... Q` 做矩阵变换，或 Core 指令带 `RotationDegrees`；优先采用「布局层把旋转折算为 PDF 变换矩阵，写入器按 `q cm` 包裹」以不改已有指令语义 |
| 颜色 alpha（透明度） | `schemeClr/srgbClr` 的 `alpha`/`alphaModFix`、形状半透明填充/线条/文字 | 写入器通过 ExtGState `/ca` `/CA` 支持；`PdfColor` 是否增加 Alpha 字段或另加 `Opacity` 参数需评估兼容性（建议指令上加可选 `double Opacity = 1`，不破坏现有调用） |
| 渐变填充 | `a:gradFill` | 首版用线性近似（首末色插值）或平均色纯色 + 告警；需要时输出 PDF `/Shading` Type 2/3 |

以上属于 IR 公共类型变更，需用户确认后再实施；若暂不扩展，2.1 可先用轴对齐矩形/线段/文本/图片跑通，2.3 再补路径与旋转。

## 6. 阶段 2 对象范围

**2.1（骨架与基础渲染）必做**：解析 `presentation.xml`（`sldSz`、幻灯片顺序）、`slideN.xml`、关系与图片 part；纯色/图片背景；`p:sp` 矩形与文本框（段落、`a:rPr` 字体/字号/粗斜/颜色、`a:pPr` 对齐与缩进、内边距、垂直锚点）；`p:pic` JPEG/PNG；`p:cxnSp`/`a:ln` 直线；`PptxConverter` 门面；`PptxConverterTests` + P1 视觉样本。

**2.1 实现记录（2026-12-28）**：已按上述范围落地，实际实现与测试见 `PROGRESS.md`「变更记录」2026-12-28 阶段 2.1 条目；与草案的差异/细化：
- 主题相关：`schemeClr` 按内置 Office 默认主题色近似（含 `tx1/bg1/tx2/bg2` 映射）、主题字体引用回落默认字体、渐变按首个色标纯色、颜色透明度忽略、`bgRef` 按引用色近似，均告警一次，2.2 替换为真实 `theme1.xml`/母版/版式解析。
- 几何相关：仅 `rect` 与 `line` 精确绘制，`roundRect`/`ellipse`/其他预设几何按外接矩形近似并告警（2.3 引入路径指令后替换）；旋转忽略并告警；组合 `p:grpSp` 与表格 `a:tbl` 跳过并告警；图片裁剪负值（外扩）忽略并告警。
- 文本：按 CJK（`a:ea`）与非 CJK（`a:latin`）字符分段选字体；`just` 暂按左对齐、`spcPct` 段前段后按 0、`normAutofit`/`spAutoFit` 按原始字号、竖排按横排，均告警；行高按 `1.2 × 字体`、基线距行顶 `0.82 × 字体`（单倍行距），`lnSpc` 百分比乘该行高，`spcPts` 为固定行高。
- 隐藏幻灯片 `p:sld@show="0"` 跳过并告警；`p:graphicFrame` 的图表/SmartArt/OLE 按 `ImageFallbackPolicy` 占位（灰框）/跳过/抛 `ConversionException`；图片格式不支持同样走该策略。
- 测试：`PptxConverterTests` 14 项 + `VisualRegressionTests.Pptx_P1_MatchesVisualBaseline`（`tests/baselines/P1-p1.png`）。P1 实测：1 页 / PDF 58,294 B / 字体流压缩 50,394 B、解压 514,784 B（720×540pt @150DPI 渲染 1500×1125）。

**2.2（主题与继承，已实现 2026-12-28）**：新增 `SlideStyleResolver` 解析 `theme1.xml`（`clrScheme`/`fontScheme`/`fmtScheme`）、`p:clrMap`/`p:clrMapOvr`、颜色变换与主题字体；`slide`→`layout`→`master` 背景/`bgRef`、占位符几何/`bodyPr`/`lstStyle`/`p:style` 与 `p:txStyles` 继承；项目符号与自动编号、多级缩进、百分比段距、`normAutofit` 字号缩放、`a:hlinkClick` 链接注释；P2 视觉样本与 `PptxStyleTests` 13 项。实测：1 页 / PDF 53,789 B / 字体流压缩 46,947 B、解压 511,056 B；全量 140/140 通过。

**2.3a（表格与组合，已实现 2026-12-28）**：`Model` 增 `GroupNode`/`TableNode`/`TableCell`/`TableBorders`；`PptxParser` 递归解析 `p:grpSp` 与 `a:tbl`（`tblGrid`、`tr`、`tc`、`gridSpan`/`rowSpan`/`hMerge`/`vMerge`、单元格 `tcPr` 填充与四边边框回落表级 `tblPr`、内边距与垂直锚点）；`PptxLayoutEngine` 按 `chOff`/`chExt` → `off`/`ext` 线性映射子坐标并等比缩放线宽/字号，表格按文本自然高度自动增高行高并下推后续行、合并续格不重复占列、边框去重绘制；新增 `PptxTableAndGroupTests` 5 项与 P3 视觉样本。实测：1 页 / PDF 50,549 B / 字体流压缩 43,583 B、解压 498,768 B；全量 146/146 通过。

**D16 未来扩展（原 2.3/2.4 低频项）**：精确非矩形几何与 `a:custGeom`、`rot`/`flip` 全支持、透明度与渐变精确渲染、线条虚线与箭头（需 §5 的 Core 扩展）；`c:chart` 真实绘制、SmartArt/OLE/媒体、3D/阴影/发光、艺术字变形、竖排文本、备注页导出、动画/切换。详见 `PROGRESS.md`「未来扩展（PPTX）」P1–P11。

**降级/占位**：图表、SmartArt、OLE、媒体、阴影/发光/3D、渐变（首色标纯色）、非矩形预设几何（外接矩形）、竖向文本框、`alphaModFix`。

**不做**：宏、ActiveX、动画/切换输出、外部数据连接。

## 7. 公开 API 契约（草案，待确认）

```csharp
namespace Transtopdf;

public static class PptxConverter
{
    public static void Convert(Stream pptx, Stream pdf, ConversionOptions? options = null);
    public static Task ConvertAsync(Stream pptx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default);
    public static void Convert(string pptxPath, string pdfPath, ConversionOptions? options = null);
}
```

- 复用现有 `ConversionOptions`：`FontDirectories`/`FontFallbacks`/`DefaultFontFamily`/ZIP 安全上限/`ImageFallback` 均适用于 PPTX；PPTX 专属选项（若需要，如导出备注页）在对应里程碑再提出并默认不改现有行为。
- 与 `DocxConverter` 相同的约定：可重入、线程安全、无静态可变状态、不暴露内部 IR、异常用 `ConversionException`（消息不泄露宿主绝对路径）。
- 公开 API 变更与新增 `.csproj` 属审批项，确认后实施。

## 8. 项目职责（`src/`）

| 项目 | 职责 | 进 NuGet 主包 |
|---|---|---|
| `Transtopdf.Core` | 公共模型、异常、选项、字体注册表、`DrawCommand`、HarfBuzz 封装（PPTX 需要的路径/变换扩展另评） | 是 |
| `Transtopdf.Pptx`（阶段 2 新增） | PPTX 解析、主题/继承解析、布局引擎 | 是 |
| `Transtopdf.Pdf` | `IPdfWriter`、PDF 写入器、字体子集化、图像嵌入（复用，不变） | 是 |
| `Transtopdf` | 主包门面，导出 `DocxConverter`、`PptxConverter`、`XlsxConverter` | 是（唯一主包） |
| `Transtopdf.Tests` | 新增 `RawPptx` 最小包构造器、`PptxConverterTests`、PPTX 视觉样本与基线 | 否 |
| `Transtopdf.Samples` | 增加 PPTX 示例入口（阶段末） | 否 |

## 9. 安全约束

- 继承 DOCX 的全部约束：`XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；ZIP 条目数/单条目/总大小上限（`ConversionOptions`）；ZIP 路径穿越校验；关系通过 OpenXml `GetPartById` 解析，不按文件名拼路径。
- 外部关系（`TargetMode="External"`）一律不下载，仅用于超链接且通过 `LinkUriPolicy` 白名单（http/https/mailto）。
- 损坏的 slide/theme/layout part、缺失图片、未知 `r:id`：明确告警或抛 `ConversionException`，不静默失败；单张幻灯片解析失败是否中断整份文档，需在 2.1 实现时按「损坏即抛」原则处理。
- 文本与形状数量上限：沿用 ZIP 安全上限；极端形状数量导致的内存膨胀在 2.1 实现时评估是否加保护常量。

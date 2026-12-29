# 05 · XLSX 转换设计（草案）

本文档定义 XLSX → PDF 的分层、数据模型、网格分页与数字格式边界、对象范围与公开 API 契约。OOXML 元素映射与硬事实见 `.ai/modules/xlsx.md`，PDF 输出与字体裁剪细节见 `.ai/modules/pdf-backend.md`。

状态：2026-12-28 起草（D15 启动阶段 3 设计）；**3.1–3.3 已实现并验证**（`Transtopdf.Xlsx`、`XlsxConverter`、`NumberFormatter`，X1–X3 视觉基线，176/176 测试通过）；按 D17「90% 常见场景」标准收口，剩余低频项见 `PROGRESS.md`「未来扩展（XLSX）」。

---

## 1. 流水线总览

```
xlsx (ZIP/OOXML)
  └─ XlsxParser（Transtopdf.Xlsx）
       ├─ xl/workbook.xml + 关系 → 工作表顺序、隐藏、definedNames（打印区域/打印标题）、date1904
       ├─ xl/styles.xml → cellXfs（numFmt/字体/填充/边框/对齐）
       ├─ xl/sharedStrings.xml → 共享字符串（富文本拼纯文本）
       └─ xl/worksheets/sheetN.xml → 列宽、行高、单元格、合并、页面设置、页眉页脚
            └─ WorkbookModel（Transtopdf.Xlsx 内部 IR）
                 └─ XlsxLayoutEngine
                      ├─ 网格坐标（列宽/行高/隐藏/缩放）
                      ├─ 分页（可打印区域、纸张边距、自动分页、分页符、重复标题）
                      ├─ 数字格式（NumberFormatter）
                      ├─ 单元格排版（填充/边框/字体/对齐/换行/溢出/旋转）
                      └─ 输出每页 DrawCommand 列表 + 每字体 GlyphId 集合
                           └─ PdfWriter（Transtopdf.Pdf，不解剖 OOXML）
                                └─ PDF 字节流
```

约束（同 D11）：解析层不调用 PDF API、不做几何测量；布局层是唯一几何来源；写入层不认识 OOXML；字体子集化、图片嵌入、PDF 序列化全部复用 `Transtopdf.Pdf`。

## 2. 工作簿 IR 草案（`Transtopdf.Xlsx` 内部类型，`internal`）

| 类型 | 职责 |
|---|---|
| `WorkbookModel` | 根：`SheetModel` 列表（按 `workbook.xml` 顺序，标记可见性）、`Date1904` 日期系统、每表打印区域/打印标题（来自 `definedNames`） |
| `SheetModel` | 单工作表：`Columns`（`ColumnModel`：起止列、字符宽、隐藏、样式索引）、`Rows`（`RowModel`：行号、高 pt、自定义高度、隐藏）、`Cells`（稀疏字典 `(Row, Col) → CellModel`）、合并区域、`SheetFormat`（默认列宽/默认行高）、`PageSetupModel` |
| `CellModel` | 行/列（1 起）、类型（Number/Text/Boolean/Error/InlineText）、原始值文本、缓存值、公式缓存标记、样式索引 |
| `CellStyleModel` | 由 `cellXfs` 解析：`NumberFormat`（格式代码或内置 ID）、字体（族、字号、粗斜下划线删除线、颜色）、填充（`PdfColor`）、边框（四边 + 对角、线宽/颜色/线型）、对齐（水平/垂直/`wrapText`/`shrinkToFit`/`indent`/`textRotation`） |
| `PageSetupModel` | 纸张尺寸（`paperSize` → pt）、方向、`scale`（%）、`fitToWidth`/`fitToHeight`（配合 `sheetPr/pageSetUpPr@fitToPage`）、`pageOrder`（先列后行/先行后列）、页边距（左右上下/页眉页脚，英寸 → pt）、`printOptions`（网格线、行列标题、水平/垂直居中）、`headerFooter`（奇偶/首页）、分页符列表 |
| `MergedRange` | 左上/右下行列；内容只取左上角单元格，其余格跳过，边框按区域合并后绘制 |
| `DrawingAnchorModel` | 单元格图片锚点：`TwoCell`（起止单元格 0 起坐标 + 偏移 pt）、`OneCell`/`Absolute`（单元格或工作表坐标 + 尺寸）、`PdfImageSource` + `ImageCrop`、名称 |
| `ConditionalFormatRule` / `DxfStyle` | 条件格式规则：区域列表、`cellIs`（运算符 + 阈值公式 + dxf 填充/字体色）、`colorScale`（`ColorScaleStop` 档位与 RGB 颜色）；`DxfStyle` 来自 `styles.xml` 的 `dxfs` |
| `NumberFormatSpec` | 解析后的格式规则（正/负/零/文本段、占位符、字面量、日期时间标记、千分位、百分比、缩放系数），供 `NumberFormatter` 使用 |
| `StyleTable` | 去重后的字体/填充/边框/数字格式表，供布局引擎快速查询 |

IR 类型全部 `internal`，不暴露到公开 API。

## 3. 单位与换算

- 长度单位统一为 **PDF point**。`ht`/`defaultRowHeight` 直接是 pt；页边距、页眉页脚距离为英寸（×72）；`xdr` 锚点偏移为 EMU（÷12700）。
- 列宽：`w:col@width` 为字符宽度单位（最大数字宽度 MDW 的倍数）。按 Excel 规则近似换算为像素：
  `px = Truncate(((256 × width + Truncate(128 / MDW)) / 256) × MDW) + 5`，默认字体 MDW = 7（Calibri 11）；再 × 0.75 得 pt。校验基准：默认列宽 8.43 字符 ≈ 64 px = 48 pt。
- 默认值：`sheetFormatPr@defaultColWidth` 缺省 8.43，`defaultRowHeight` 缺省 15 pt；隐藏行/列宽高按 0 处理但仍保留坐标累计（不影响后续列坐标，只是不占宽度）。
- 日期：`workbookPr@date1904` 为 1 时用 1904 日期系统（1904-01-01 为序列 0），否则 1900 系统（序列 1 = 1900-01-01，含 1900-02-29 历史偏差：序列 60 按 1900-02-29 处理）。
- 纸张：`paperSize` 枚举 → pt（9 = A4 595.28×841.89、1 = Letter 612×792、8 = A3 841.89×1190.55、11 = A5 419.53×595.28 等常用值，未知按 A4 并告警）；方向 `landscape` 时宽高互换。
- 缩放：`scale`（10–400，默认 100）或 `fitToPage` 生效时的 `fitToWidth`/`fitToHeight`（0 = 自动，1 = 一页宽/高）；缩放影响列宽、行高、字体与线条宽度。

## 4. 布局引擎职责

| 领域 | 规则 |
|---|---|
| 网格坐标 | 列坐标按列宽累计、行坐标按行高累计；隐藏行列宽高 0；合并区域按矩形范围占位；坐标原点为打印区域左上角 |
| 分页 | 可打印区域取 `_xlnm.Print_Area`（缺省整表已用范围）；每页可用区域 = 纸张尺寸 − 页边距（页眉页脚另占上下边距内固定空间）；按列从左到右、行从上到下切页，`pageSetup@pageOrder` 控制先列后行（默认 downThenOver）或先行后列；`scale` / `fitToWidth`/`fitToHeight` 先求统一缩放系数再切页；`rowBreaks`/`colBreaks` 强制换页；`printTitles` 在每页重复标题行/列（`$1:$1`、`$A:$B`）；无内容工作表输出 1 页空白页 |
| 合并单元格 | 内容仅在左上角单元格排版（可溢出/换行）；跨越分页边界的合并区域：按页裁剪并在各页绘制其被裁剪部分的填充与边框，内容只在起始页绘制，告警一次 |
| 单元格渲染 | 按纸张坐标绘制填充矩形（无填充跳过）；边框四边各自独立（`thin/medium/thick/dashed/dotted/double/hair` 等线宽映射，`double` 用双线近似或单线加宽 + 告警）；相邻单元格共享边由单元格自身边框决定（左/上边与右/下边各自读取）；文本按字体/字号/颜色绘制，水平对齐 left/center/right/general、垂直对齐 top/center/bottom、缩进、`wrapText` 按列宽自动折行、`shrinkToFit` 缩字号适配、`textRotation` 仅支持 0/90/-90（其余近似并告警） |
| 文本溢出与截断 | 水平 `general`/left 对齐且右邻单元格为空时向右溢出（不越过已占用单元格与打印区域边界）；`wrapText` 时按单元格宽度折行、行高不足截断并告警；数字列宽不足时按 Excel 显示 `###`（3.2 实现） |
| 数字与日期格式 | `NumberFormatter` 支持内置 `numFmtId` 0–49 与自定义 `numFmt` 代码：`General`、`0`、`#`、`?`、`.`、`,`、`%`、`E+`、`@`、引号/反斜杠转义、`_`/`*` 占位近似；日期时间 `y/m/d/h/s/AM/PM/[h]/[m]/[s]`；四段式 `正;负;零;文本`；颜色段（`[Red]`）忽略颜色仅取格式；错误值 `#DIV/0!`/`#N/A` 等原样输出；布尔值 `TRUE`/`FALSE` |
| 公式 | 只读取 `<v>` 缓存值渲染；无缓存值（未计算文件）按空单元格处理并告警一次；不实现公式求值引擎；共享/数组公式同样仅取缓存值 |
| 页眉页脚 | `oddHeader`/`oddFooter`（`even`/`first` 视设置）按 `&L/&C/&R` 三段解析，替换 `&P` 当前页、`&N` 总页数、`&D`/`&T` 日期时间、`&F` 文件名、`&A` 表名、`&&` 转义；字号默认 8–9pt 小号，按页边距位置绘制 |
| 网格线与标题 | `printOptions@gridLines="1"` 打印单元格网格线（浅灰 0.5pt）；`headings="1"` 打印列标 A/B/C 与行号；`horizontalCentered`/`verticalCentered` 内容在页内居中 |
| 图片与图表 | `xl/drawings/*` 的 `xdr:twoCellAnchor`/`oneCellAnchor`/`absoluteAnchor` 解析 `xdr:pic`，按锚点计算矩形（`from`/`to` 的 `col/colOff/row/rowOff` 与 `pos`/`ext` 为子元素，EMU÷12700）、`a:srcRect` 千分比裁剪；图片在单元格之上绘制，锚点参与已用范围扩展；JPEG/PNG 透传，其余按 `ConversionOptions.ImageFallback`（`Throw` 抛错，其余告警跳过）；跨分页边界整幅绘制并告警；图表（`c:chart`）、形状/文本框（`xdr:sp`）、组合/连接符（`xdr:grpSp`/`xdr:cxnSp`）告警跳过（未来扩展 X1/X4） |
| 条件格式 | `x:conditionalFormatting@sqref` + `cfRule`：`cellIs`（`greaterThan`/`lessThan`/`greaterThanOrEqual`/`lessThanOrEqual`/`equal`/`notEqual`/`between`/`notBetween`，阈值支持数值字面量与单元格引用如 `$D$1`，仅数值单元格）按 `dxfId` 覆盖填充色（`dxfs/dxf/fill/patternFill/bgColor`）与字体颜色；`colorScale` 2/3 档色阶（`cfvo` 支持 `min`/`max`/`num`/`percent`/`percentile`，RGB 颜色线性插值）；其他规则类型与主题色/非法 dxf 告警忽略（未来扩展 X2） |
| 富文本 | `sharedStrings`/`inlineStr` 的 `x:r` 片段按文档顺序拼为纯文本（保留 `xml:space` 空白），不保留逐段颜色/字体（未来扩展 X3） |
| 字形收集 | 与 DOCX 相同：每次 `DrawText` 累加实际 glyph ID 到 `(fontFace, style)` 集合，写入器统一子集化 |

## 5. 阶段 3 对象范围

**3.1（骨架与基础分页）— 已实现**：解析 `workbook.xml`（表顺序、隐藏、`date1904`、打印区域）、`styles.xml`（`numFmt`/`fonts`/`fills`/`borders`/`cellXfs`/`numFmts`）、`sharedStrings.xml`、`worksheets/sheetN.xml`（`sheetFormatPr`/`cols`/`rows`/`c`/`mergeCells`/`pageMargins`/`pageSetup`/`printOptions`）；`XlsxLayoutEngine` 完成网格坐标、基础分页（`scale` 与统一缩放、行列切页）、纯文本与基本数字（General/整数/小数/千分位/百分比）、字体/字号/粗斜/下划线/颜色、纯色填充、基本边框（thin/medium/dashed/dotted 按线宽近似）、水平垂直对齐、换行、隐藏行列、合并单元格、打印网格线；`XlsxConverter` 门面；`XlsxConverterTests` 12 项 + X1 视觉样本。`fitToPage`/`fitToWidth`/`fitToHeight` 与 `pageOrder` 已在 3.1 提前实现。

**3.2（数字格式与打印设置补强）— 已实现**：`NumberFormatter` 完整 `numFmt` 代码与内置 ID 0–49；日期/时间/科学计数/货币/文本/四段式与颜色段；`printTitles` 重复标题行列；`rowBreaks`/`colBreaks`；`headerFooter` 与 `&P`/`&N` 等代码；`printOptions` 的 `headings`、`horizontalCentered`/`verticalCentered`；`shrinkToFit`、数字不足显示 `###`、缩进、旋转 0/90/-90（逐字竖排近似）；X2 视觉样本（2 页）。

**3.3（XLSX 增强）— 已实现**：单元格图片（`twoCellAnchor`/`oneCellAnchor`/`absoluteAnchor` + `a:srcRect` 裁剪，JPEG/PNG 透传，`ImageFallbackPolicy` 兜底，锚点扩展已用范围）、条件格式基础规则（`cellIs` 数值比较 + 字体/填充覆盖、`colorScale` 2/3 档插值）、富文本取纯文本、`xdr:sp`/图表/组合告警跳过；X3 视觉样本（1 页）。

**二期/未来扩展**：图表绘制（柱/折线/饼）、数据透视表（取缓存单元格值）、公式求值引擎（重算无缓存值的公式）、富文本逐段着色、条件格式全集（dataBar/iconSet/top10/expression/containsText）、绘图形状与文本框、批注、切片器/迷你图；详见 `PROGRESS.md`「未来扩展（XLSX）」X1–X7。

**降级/占位**：图表、形状、文本框、迷你图、条件格式复杂规则、错误值原样输出、未计算公式按空值告警。

**不做**：宏、ActiveX、外部数据连接、公式重算引擎。

## 6. 公开 API 契约（草案，待确认）

```csharp
namespace Transtopdf;

public static class XlsxConverter
{
    public static void Convert(Stream xlsx, Stream pdf, ConversionOptions? options = null);
    public static Task ConvertAsync(Stream xlsx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default);
    public static void Convert(string xlsxPath, string pdfPath, ConversionOptions? options = null);
}
```

- 复用现有 `ConversionOptions`：`FontDirectories`/`FontFallbacks`/`DefaultFontFamily`/ZIP 安全上限/`ImageFallback` 均适用于 XLSX；单元格文本按字符脚本经 `FontResolver.ResolveForScript` 选字体，中文字符落到不含 CJK 字形的字体（如 Arial）时按 `DefaultFontFamily` → `FontFallbacks` → SimHei/微软雅黑/宋体回退；XLSX 专属选项（如最大单元格数/最大文本长度保护）在 3.1 实现时提出，默认值不改变现有行为。斜体：`<i/>` 字体的中文段回退到 `SimHei` 等无斜体变体字体时由写入器做合成斜体（文本矩阵斜切 tan 12°），西文段（如 `Arial`）使用自带斜体文件（`ariali.ttf`），`DrawLabel`/正文绘制按 `Font.Key` 与 `SyntheticItalic` 分段 Flush（2026-12-29 补充）。
- 与 `DocxConverter` 相同的约定：可重入、线程安全、无静态可变状态、不暴露内部 IR、异常用 `ConversionException`。
- 公开 API 变更与新增 `.csproj` 属审批项，确认后实施。

## 7. 项目职责（`src/`）

| 项目 | 职责 | 进 NuGet 主包 |
|---|---|---|
| `Transtopdf.Core` | 公共模型、异常、选项、字体注册表、`DrawCommand`、HarfBuzz 封装 | 是 |
| `Transtopdf.Xlsx`（阶段 3 新增） | XLSX 解析、数字格式、网格布局与分页 | 是 |
| `Transtopdf.Pdf` | `IPdfWriter`、PDF 写入器、字体子集化、图像嵌入（复用，不变） | 是 |
| `Transtopdf` | 主包门面，导出 `DocxConverter`、`PptxConverter`、`XlsxConverter` | 是（唯一主包） |
| `Transtopdf.Tests` | 新增 `RawXlsx` 最小包构造器、`XlsxConverterTests`、XLSX 视觉样本与基线 | 否 |
| `Transtopdf.Samples` | 增加 XLSX 示例入口（阶段末） | 否 |

## 8. 安全约束

- 继承 DOCX 的全部约束：`XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；ZIP 条目数/单条目/总大小上限（`ConversionOptions`）；ZIP 路径穿越校验；关系通过 OpenXml `GetPartById` 解析。
- 单元格坐标 `r="A1"`/区域 `ref` 解析做边界校验（列 1..16384、行 1..1048576，越界告警跳过），防止恶意坐标导致超大内存分配。
- 超大表保护：单元格数、共享字符串总长度、绘制指令数在 3.1 评估上限（默认常量或 `ConversionOptions` 新选项，需审批）。
- 损坏 part、缺失图片、未知关系、非 UTF 文本：明确告警或抛 `ConversionException`，不静默失败。
- 外部关系（`TargetMode="External"`）一律不下载；超链接（若后续支持）经 `LinkUriPolicy` 白名单。

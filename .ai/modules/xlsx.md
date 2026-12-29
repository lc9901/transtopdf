# 子规则：XLSX 解析与映射领域约定

**读取时机**：任务涉及 `Transtopdf.Xlsx`、SpreadsheetML 元素映射、单元格样式、数字格式、网格分页、打印设置时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍与设计见 `doc/01-总体方案与选型.md`、`doc/05-XLSX转换设计.md`。

---

## 1. OOXML 包入口（DocumentFormat.OpenXml，命名空间 `x:`）

| Part | 用途 |
|---|---|
| `xl/workbook.xml` | `x:sheets/x:sheet@name/@sheetId/@r:id/@state`（`visible`/`hidden`/`veryHidden`）、`x:workbookPr@date1904`、`x:definedNames/x:definedName@name/@localSheetId`（`_xlnm.Print_Area`、`_xlnm.Print_Titles`） |
| `xl/worksheets/sheetN.xml` | `x:sheetPr/x:pageSetUpPr`、`x:sheetFormatPr`、`x:cols/x:col`、`x:sheetData/x:row/x:c`、`x:mergeCells`、`x:pageMargins`、`x:pageSetup`、`x:printOptions`、`x:headerFooter`、`x:rowBreaks`/`x:colBreaks`、`x:drawing@r:id` |
| `xl/styles.xml` | `x:numFmts/x:numFmt`、`x:fonts/x:font`、`x:fills/x:fill`、`x:borders/x:border`、`x:cellXfs/x:xf`、`x:cellStyleXfs`、`x:dxfs` |
| `xl/sharedStrings.xml` | `x:sst/x:si`：文本在 `x:t` 或 `x:r/x:t` 序列（富文本需按顺序拼接） |
| `xl/theme/theme1.xml` | 主题色与字体（样式未指定颜色时的兜底，按需解析） |
| `xl/drawings/drawingN.xml` | `xdr:twoCellAnchor`/`xdr:oneCellAnchor`/`xdr:absoluteAnchor` 内的 `xdr:pic`（图片）、`xdr:sp`（形状）、图表引用 |
| `xl/media/*` | 图片二进制，由 drawing 的 `a:blip@r:embed` 按 `r:id` 关联 |
| `[Content_Types].xml` 与 `*.rels` | 内容类型与关系解析入口，禁止手工拼路径 |

关系一律通过 OpenXml 的 `GetPartById(r:id)` / 关系 API 获取；`TargetMode="External"` 的外部关系不得下载。

## 2. 对象映射与处理要点

| 类别 | 元素 | 处理要点 |
|---|---|---|
| 工作表顺序与隐藏 | `x:sheets/x:sheet` | 顺序按 `workbook.xml` 的 `x:sheet` 元素顺序（不是文件名）；`@state="veryHidden"` 不导出，`hidden` 默认不导出（打印范围）；`@r:id` 取 worksheet part |
| 单元格定位 | `x:c@r`、`x:c@t`、`x:c@s` | `r` 为 A1 引用（如 `B3`）；若 `r` 缺省按上一格列号 +1 推断（部分生成器省略）；`t` 缺省为 `n`；`t="s"` 值为 sharedStrings 索引，`inlineStr` 取 `x:is` 文本，`str` 为公式字符串结果，`b` 为 `0/1`，`e` 为错误值文本 |
| 单元格值与公式 | `x:v` / `x:f` / `x:is` | 只取 `x:v` 缓存值渲染；`x:f` 不计算；共享公式（`x:f@t="shared"@si`）与数组公式同样只取缓存值；无 `x:v` 按空并告警一次；行/列遍历顺序不必与 `r` 一致，按 `r` 解析后的行列坐标定位 |
| 列宽 | `x:cols/x:col@min/@max/@width/@hidden/@customWidth/@style` | `min`/`max` 为 1 起闭区间；宽度为字符单位；像素近似公式见 `doc/05` §3（默认 8.43 字符 ≈ 64px = 48pt）；`hidden="1"` 宽 0 |
| 行高 | `x:row@r/@ht/@customHeight/@hidden` | `ht` 单位 pt；缺省用 `sheetFormatPr@defaultRowHeight`（缺省 15pt）；行可稀疏，缺失行按默认行高补位 |
| 样式链 | `x:c@c@s` → `x:cellXfs/x:xf` | `s` 为 `cellXfs` 0 起索引（缺省 0）；`numFmtId`/`fontId`/`fillId`/`borderId` 指向对应表；对齐在 `x:alignment`（`horizontal`/`vertical`/`wrapText`/`shrinkToFit`/`indent`/`textRotation`）；`apply*` 属性通常忽略（直接使用引用的格式即可） |
| 填充 | `x:fills/x:fill` | **索引 0/1 为保留值**（0 = none，1 = gray125），自定义填充从 2 起；`patternFill@patternType="solid"` 取 `fgColor`（`rgb` ARGB 或 `theme`+`tint`）；其他图案按纯色近似 |
| 边框 | `x:borders/x:border` | `left`/`right`/`top`/`bottom`/`diagonal` 各自有 `style`（thin/medium/thick/dashed/dotted/double/hair/…）与 `color`；`diagonalUp`/`diagonalDown` 首版不支持 |
| 数字格式 | `x:numFmts/x:numFmt@numFmtId/@formatCode` | 内置 ID 0–49（0 General、1 `0`、2 `0.00`、3 `#,##0`、4 `#,##0.00`、9 `0%`、10 `0.00%`、11 `0.00E+00`、14 `mm-dd-yy`、20 `h:mm`、22 `m/d/yy h:mm`、37–40 带负号/红色段、45–47 时间、49 `@`）；自定义 ID ≥ 164 查 `numFmt`；`x:numbers` 样式只放 `numFmtId` 也可；日期序列按 1900/1904 系统换算 |
| 合并区域 | `x:mergeCells/x:mergeCell@ref` | 只有左上角单元格保存值，其余格为空；排版时内容只在左上角；跨页时按页裁剪边框/填充，内容只画在起始页 |
| 页面设置 | `x:pageSetup`、`x:pageMargins`、`x:sheetPr/x:pageSetUpPr` | `fitToWidth`/`fitToHeight` **仅当** `pageSetUpPr@fitToPage="1"` 时生效，否则只使用 `scale`（缺省 100）；`orientation` 缺省 portrait；`paperSize` 9 = A4、1 = Letter（缺省按 A4）；`pageMargins@left/right/top/bottom/header/footer` 单位为**英寸**；缺省边距左/右 0.7、上/下 0.75、页眉页脚 0.3 英寸；`pageOrder` 缺省 `downThenOver` |
| 打印选项 | `x:printOptions` | `gridLines`/`headings`/`horizontalCentered`/`verticalCentered` 均为 `1` 生效；默认 false |
| 页眉页脚 | `x:headerFooter` | `oddHeader`/`oddFooter`（`even`/`first` 配合 `differentOddEven`/`differentFirst`）；格式代码 `&L`/`&C`/`&R`、`&P`（页）/`&N`（总页）/`&D`/`&T`/`&F`/`&A`/`&&` |
| 分页符 | `x:rowBreaks/x:brk@id/@max`、`x:colBreaks` | `id` 为分页符**之前**的行号/列号（`man="1"` 为手动分页符）；自动分页由纸张与边距计算 |
| 打印区域/标题 | `x:definedNames` | `localSheetId` 从 0 起对应 `workbook.xml` 的 sheet 顺序；`_xlnm.Print_Area` 形如 `Sheet1!$A$1:$F$50`（多区域取第一个并告警）；`_xlnm.Print_Titles` 形如 `Sheet1!$1:$1`（重复列）或 `Sheet1!$1:$1,Sheet1!$A:$B`（行列都重复） |
| 日期系统 | `x:workbookPr@date1904` | 为 1 时 1904 系统（序列 0 = 1904-01-01）；1900 系统序列 60 为 1900-02-29 历史偏差 |
| 错误值 | `x:c@t="e"` | 原样显示（`#DIV/0!`/`#N/A`/`#VALUE!` 等），不参与数字格式 |
| 图片 | `x:drawing@r:id` → `xdr:twoCellAnchor`/`oneCellAnchor`/`absoluteAnchor` 内 `xdr:pic` | 锚点几何：`twoCellAnchor` 的 `from`/`to` 各含 `col`/`colOff`/`row`/`rowOff`，`oneCellAnchor` 的 `from` + `ext`，`absoluteAnchor` 的 `pos` + `ext`；**这些是子元素不是属性**，偏移/尺寸为 EMU（÷12700 → pt）；`col`/`row` 为 0 起；`a:blip@r:embed` 经 drawing 关系取 `ImagePart`；`a:srcRect` 千分比 → `ImageCrop`；JPEG/PNG 透传，其他走 `ImageFallbackPolicy`（`Throw` 抛错，否则告警跳过）；锚点扩展已用范围（打印区域缺省时图片参与分页）；`xdr:sp`/`graphicFrame`/`grpSp`/`cxnSp` 告警跳过 |
| 条件格式 | `x:conditionalFormatting@sqref` + `x:cfRule`、`styles.xml` 的 `x:dxfs/x:dxf` | `sqref` 可空格分隔多区域；`cellIs` 的 `operator` + `formula`（阈值支持数值字面量与单元格引用 `$D$1`，仅数值单元格），dxf 填充取 `fill/patternFill/bgColor`（注意与 cellXfs 用 `fgColor` 相反）并可覆盖字体颜色；`colorScale` 的 `cfvo`（`min/max/num/percent/percentile`）与 `color` 做线性插值；其他类型（dataBar/iconSet/top10/expression/containsText 等）告警忽略 |

## 3. 三个会导致渲染错误的硬事实

1. **`fillId` 0/1 是保留索引**：0 为无填充、1 为 gray125；直接按 `fills` 下标取色会把“无填充”画成黑/灰。
2. **`fitToWidth`/`fitToHeight` 要看 `fitToPage` 开关**：`sheetPr/pageSetUpPr@fitToPage="1"` 未开时，Excel 只用 `scale`；忽略这个开关会让“调整为 1 页宽”的表格被错误缩放。
3. **共享字符串必须拼接富文本**：`x:si` 下可能是多个 `x:r/x:t` 片段（部分片段带 `xml:space="preserve"`），只读 `x:si/x:t` 会丢文字；同理 `inlineStr` 在 `x:is` 下。
4. **样式表根元素是 `x:styleSheet`（大写 S）**，不是 `stylesheet`；写错会误判「缺少样式表」而丢失全部 `cellXfs`。
5. **中英混排按字体 CJK 覆盖能力分段**：`x:font/x:name` 只有一个家族名，经 `FontResolver.ResolveForScript` 解析——若请求字体对「中」返回 `.notdef`（GID 0），CJK 段按 `DefaultFontFamily` → `FontFallbacks` → SimHei/微软雅黑/宋体回退；字体切换处必须累加上一分段宽度再推进 `runX`，否则整段文字叠印在同一坐标。页眉页脚（`DrawLabel`）同理按 `piece.Font.Key` 与 `SyntheticItalic` 分段 Flush，逐段 `cursorX += runWidth`。`<i/>` 中文段回退 `SimHei` 等时由写入器合成斜切（文本矩阵），西文段仍用 `ariali.ttf` 等自带斜体文件。
6. **打印标题行/列与正文四块拼接**：每页由「左上角标题交点、顶部标题行、左侧标题列、正文区」四块按 `contentLeft/contentTop` 与 `titleW/titleH` 偏移各自 `DrawBlock`；标题必须在打印区域起始行/列，否则告警忽略；标题分组不得参与正文切组（`SplitGroups` 只切正文），否则会重复绘制标题并多出空白页。
7. **`NumberFormatter` 判断顺序**：先看 `CellStyleModel.NumFmtCode` 是否为空，为空才用 `NumFmtId` 查内置表；否则带自定义码但 `numFmtId=0` 的单元格会被误判为 General。负值取四段式第 2 段、零取第 3 段；`Math.Round(..., AwayFromZero)` 才符合 Excel 的 1234.5→`$1,235`。
8. **`xdr` 锚点的 `from`/`to`/`pos`/`ext` 是元素**：`col`/`colOff`/`row`/`rowOff`、`x`/`y`、`cx`/`cy` 都是 XML 子元素文本而非属性，按属性读会全部得到 0（表现为图片全挤在 A1 或被当成 0 尺寸跳过）。
9. **dxf 的纯色背景在 `bgColor`**：`cellXfs` 的 `fills` 取 `fgColor`，但条件格式 `dxfs/dxf/fill/patternFill` 的纯色底色写在 `bgColor`；只读 `fgColor` 会导致高亮底色丢失。优先级：后出现的规则覆盖先出现的规则。
10. **图片锚点会扩展已用范围**：没有显式 `Print_Area` 时，Excel 会把图片锚点纳入分页范围；若只按 `MaxRow/MaxCol` 取单元格范围，锚在空单元格区域的图片会被裁掉。`to` 标记偏移为 0 时覆盖到 `to` 前一列/行（`ToCol + (ToColOff > 0 ? 1 : 0)`）。

## 4. 安全与解析上限

- `XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；不自动下载外部关系。
- ZIP 条目数、单条目解压大小、总解压大小沿用 `ConversionOptions` 上限；条目路径做穿越检查。
- 单元格引用/区域解析做边界校验（列 1..16384、行 1..1048576），越界告警跳过，不按恶意坐标分配大数组。
- 超大工作表：单元格数、共享字符串总长度、页数/绘制指令数在 3.1 评估保护上限。
- 缺失 part、损坏样式表、未知 `r:id`：明确告警或抛 `ConversionException`，不静默失败。

## 5. 阶段分级（与 `doc/05` 第 5 节一致）

- **3.1（已实现并验证）**：`workbook.xml`/`styles.xml`/`sharedStrings.xml`/`sheetN.xml` 基础解析；网格坐标、基础分页（`scale`、`fitToPage`/`fitToWidth`/`fitToHeight`、`pageOrder`、`printArea`、打印网格线）、文本与基本数字（General/整数/小数/千分位/百分比）、字体/填充/边框/对齐/换行、隐藏行列、合并单元格；`XlsxConverter` 门面；`RawXlsx` 构造器、`XlsxConverterTests` 12 项与 X1 视觉样本（`tests/baselines/X1-p1.png` 已人工核对）。
- **3.2（已实现并验证）**：`NumberFormatter` 完整 `numFmt` 代码与内置 ID 0–49（日期/时间/科学计数/货币/文本/四段式/颜色段忽略）；`printTitles` 重复标题行列（仅起始行/列，否则告警忽略）；`rowBreaks`/`colBreaks` 手动分页；`headerFooter` 与 `&P`/`&N`/`&D`/`&T`/`&A`/`&&` 代码（`&F` 暂为占位「工作簿」）；`printOptions` 的 `headings`/水平垂直居中；`shrinkToFit`、数字不足 `###`、缩进、旋转 0/90/-90（90°/-90° 逐字竖排近似并告警）；X2 视觉样本（2 页基线已人工核对）。
- **3.3（已实现并验证）**：单元格图片（`twoCellAnchor`/`oneCellAnchor`/`absoluteAnchor`、`a:srcRect` 裁剪、JPEG/PNG 透传、`ImageFallbackPolicy`、锚点扩展已用范围）、条件格式基础规则（`cellIs` 数值比较 + dxf 填充/字体色、`colorScale` 2/3 档插值）、富文本拼纯文本、图表/形状/文本框告警跳过；X3 视觉样本（1 页基线已人工核对）。
- **未来扩展（X1–X7）**：`c:chart` 真实绘制、条件格式全集（dataBar/iconSet/top10/expression/文本规则）、富文本逐段着色、`xdr:sp`/文本框/组合渲染、批注/数据透视表取缓存/迷你图、真实样本基线、图片跨页裁剪与非 RGB 颜色。
- **不做**：宏、ActiveX、外部数据连接、公式重算。

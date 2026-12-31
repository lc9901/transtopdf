# 子规则：DOCX 解析与映射领域约定

**读取时机**：任务涉及 `Transtopdf.Docx`、OOXML 元素映射、样式、表格、文本框、目录/域、编号列表时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍与决策依据在 `doc/01-总体方案与选型.md`、`doc/02-DOCX转换设计.md`。

---

## 1. OOXML 包入口（DocumentFormat.OpenXml，命名空间 `w:`）

| Part | 用途 |
|---|---|
| `word/document.xml` | 正文块级流（`w:body` 下 `w:p` / `w:tbl` / `w:sdt` / `w:sectPr`） |
| `word/styles.xml` | 段落/字符/表格/编号样式，`basedOn` 继承链 |
| `word/numbering.xml` | `abstractNum` / `num` / `lvl`，多级编号与项目符号 |
| `word/theme/theme1.xml` | 主题字体与配色，中文字体回退依据 |
| `word/fontTable.xml` | 字体声明表，`w:font/w:altName` 作为本机缺失该字体时的替代字体别名 |
| `word/settings.xml` | `evenAndOddHeaders`、`defaultTabStop`、`compat` 兼容开关 |
| `word/header*.xml` / `word/footer*.xml` | 由 `w:headerReference` / `w:footerReference` 按 `r:id` 关联 |
| `word/footnotes.xml` / `endnotes.xml` / `comments.xml` | 脚注、尾注、批注 |
| `word/media/*` | 图片二进制，由 `a:blip r:embed` 按 `r:id` 关联 |
| `[Content_Types].xml` 与 `*.rels` | 内容类型与关系解析入口，禁止手工拼路径 |

关系一律通过 `OpenXmlPart` 的 `GetPartById(r:id)` 获取，不按文件名猜测。

## 2. 块级与内联对象映射

| 类别 | 元素 | 处理要点 |
|---|---|---|
| 段落/run | `w:p` / `w:r` / `w:rPr` / `w:pPr` | 样式继承顺序：默认样式 → `basedOn` 链 → 段落样式 → 直接 `pPr` → 字符样式 → 直接 `rPr`。`w:rFonts` 的西文槽（`ascii`/`hAnsi`，及 `asciiTheme`/`hAnsiTheme`）与东亚槽（`eastAsia`/`eastAsiaTheme`）分别保存为 `AsciiFont`/`EastAsiaFont`，主题引用经 `word/theme/theme1.xml` 的 `a:fontScheme` 解析（`a:ea` 为空时按 `script="Hans"` 回退）；布局按 `TextScript.IsEastAsian` 分段用 `FontResolver.ResolveForScript` 取字体。`w:b`/`w:i` 带 `BoldSet`/`ItalicSet`，允许 `w:val="0"` 覆盖样式继承。段距：`w:beforeAutospacing`/`afterAutospacing` 为真时按 `默认字号 × 7/12`（模型 `SpaceBeforeIsAuto`/`SpaceAfterIsAuto`）；`w:beforeLines`/`afterLines`（百分之一行 × 1.2em，0 视为未指定）优先于 `before`/`after`；**显式 `w:spacing@before`/`@after` 由 `SpaceBeforeSet`/`SpaceAfterSet` 标记，值为 0 时必须覆盖样式继承的段前/段后距**（只凭值 0 判未声明会让 Title 等样式段距无法清零）；相邻段落一侧自动段距与另一侧显式段距相接时丢弃自动侧（段距折叠），换页到新区域时丢弃段前距。行距：显式 `w:spacing@line` 由 `ParagraphProperties.LineSpacingSet` 标记覆盖样式继承值，**不得只凭 `LineSpacing == 1.0` 判未声明**——单倍 `line=240` 解析为 1.0，若被 Normal 样式的 1.5 倍盖掉，表格单元格行高会从 15.6pt 膨胀为 23.4pt，导致节尾空段落被挤出成空白页、整表被推跨页（2026-12-30 真实样本 `手工测试文档_03.docx`）。斜体：`w:i` 传到 `FontSource.SyntheticItalic`（字体无斜体变体时写入器合成斜切），`DrawLine`/`Flush` 合并相邻 run 时比较 `Italic` 与 `Font.Key`，直体与斜体不得合并 |
| 表格 | `w:tbl` | `tblGrid`/`gridCol` 定宽；`gridSpan` 横合并、`vMerge` 纵合并；`tblHeader` 跨页重复表头、`cantSplit` 行不拆页；`tc` 内可递归嵌套段落与表格；未设 `cantSplit` 且非 `trHeight hRule="exact"` 的行超高时按段落行跨页/跨栏拆分续排（1.11 已实现，嵌套表格整体不拆）；表格上方无额外间距；行高 = 内容高 + `RowBorderAllowance`（优先内部横线宽度，否则上下外框宽），单元格内容起点与拆分行首片段同样下缩该厚度；单元格段落参与行网格（仅当节有 `w:docGrid` 且段落 `snapToGrid` 未关，页眉页脚/文本框不参与）；**`w:tcBorders` 未声明的边必须回落 `w:tblBorders` 对应边**（只有显式 `w:val="none"/"nil"` 才取消继承，否则局部单元格只写一条边会丢掉其余三边）；**`w:vMerge` 纵向合并区按列定位抑制内部横线，底纹与左右边框沿合并区连续，内容只在 restart 格绘制一次，合并区末行底边仍须绘制**；**`w:tcPr/w:vAlign`（top 缺省/center/bottom）解析为 `TableCellNode.VerticalAlign`，`DrawTableRow` 以 `MeasureCellContentHeight` 算内容高后按 `verticalOffset = free/2`（center）或 `free`（bottom）在行高内定位，vMerge restart 格用 `MeasureVMergeAreaHeight` 取合并区行高总和定位（拆分路径 `DrawRowFragment` 未实现 vAlign）**；**表格单元格网格单倍行高必须用实际 run 字号（`line.LineFontSize`）乘字体比例，不能用段落默认字号（Normal 12pt）**——10.5pt 华文仿宋单元格 12×1.301=15.612 会误占 2 格 31.2（WPS 为 23.4） |
| 节与页面 | `w:sectPr` | 纸型、方向、页边距、装订线、分栏 `w:cols`（`num`/`space`/`equalWidth`/`sep`/`w:col`，1.7 已实现等宽分栏）、文档网格 `w:docGrid`（`type`/`linePitch`/`charSpace`，1.9 已实现行网格吸附，字符网格未实现）、`w:pgNumType` 起始页码与页码格式（`w:fmt`，如 `lowerRoman`/`upperRoman`/`lowerLetter`/`upperLetter`/`decimal`，作用于 `PAGE` 域及 `PAGEREF` 目标页；`PAGE` 域的 `\* roman`/`\* ROMAN`/`\* ALPHABETIC`/`\* alphabetic`/`\* ARABIC` 开关优先于节格式）；`w:titlePg` 首页不同 |
| 页眉页脚 | `headerReference` / `footerReference` | 页眉页脚内部也走同一套段落/表格/图片渲染管线；页眉实际底边超过上边距时下推正文起点（`MeasureHeaderPushedTop`）；**节未声明某类型（default/first/even）的 `headerReference`/`footerReference` 时表示「链接到前一节」，解析阶段逐类型继承前一节同类型引用；显式引用（即使指向空部件）表示断开链接** |
| 编号列表 | `w:numPr` + `numbering.xml` | 多级编号、中文数字、项目符号、悬挂缩进 |
| 分页与保持 | `w:br type="page"` / `w:br type="column"`、`pageBreakBefore`、`keepNext`、`keepLines` | 布局引擎硬约束，不得忽略；分页符回到新页首栏，分栏符切到下一栏（末栏则换页首栏）；三开关按 ST_OnOff 语义读取并由 `KeepNextSet`/`KeepLinesSet`/`PageBreakBeforeSet` 三态支持直接格式 `w:val="0"` 取消样式继承（见第 3 节硬事实 4） |
| 制表符/符号 | `w:tab`、`w:sym`、`w:br`、`w:noBreakHyphen` | `w:tabs` 决定落点，目录前导点依赖制表位；`w:sym` 由 `SymbolNode` + `FontResolver.ResolveSymbol` 渲染（本机有 Wingdings/Wingdings 2/Webdings/Symbol 字体用原 PUA 码位；缺失时仅对 `F000–F0FF` 按映射表转 Unicode 等价字符 ⇒ ☑/⬜ 等再选 Segoe UI Symbol/MS Gothic 等含该字形的字体；无映射告警跳过，不得输出 `.notdef` 或普通字母） |
| 段落边框 | `w:pPr/w:pBdr` | `top/bottom/left/right` 解析为 `ParagraphBorder(Present, Color, Width, Space)`（`sz`÷8=pt，`space` 夹 0..31，`val=none/nil` 无边框），默认样式 → 段落样式 → 直接 `pPr` 合并；首行上方/末行下方画横线（跨页左右竖线不连画），横线跨度为版心减去左右缩进；页眉段落的 `pBdr` 即页眉横线 |
| 超链接/书签 | `w:hyperlink`、`w:bookmarkStart/End` | 输出 PDF 链接注释；内部 `w:anchor` 映射到书签目标 |
| 域与目录 | `w:fldChar` / `w:instrText` / `w:fldSimple` / `w:sdt` | **优先渲染域缓存结果**（见第 3 节） |
| 内嵌/浮动图 | `w:drawing`（`wp:inline` / `wp:anchor`）、`w:pict`（VML） | `wp:extent`、`a:srcRect`、`wp:effectExtent` 决定目标矩形；`wp:anchor` 的 `positionH`/`positionV` 决定绝对位置，`wp:wrapSquare`/`wp:wrapTopAndBottom`/`wp:wrapTight`/`wp:wrapThrough`、`dist*` 与 `behindDoc`/`relativeHeight` 决定环绕与层序（1.5 定位、1.8 环绕与层序已实现；`tight`/`through` 按矩形近似） |
| 文本框 | `wps:txbx` → `w:txbxContent`、`v:textbox` | 内部是完整段落流甚至表格，必须递归进布局引擎（1.5 已实现） |
| 脚注尾注 | `footnotes.xml` / `endnotes.xml` + `w:footnoteReference` / `w:endnoteReference` | 上标编号 + 页底脚注区预留 + 文末尾注页（1.6 已实现）；`numRestart` 非 continuous 记告警 |
| 批注/修订 | `comments.xml`、`w:ins` / `w:del` | 二期；默认接受修订、不渲染批注，策略须可配置 |
| 数学公式 | `m:oMath` / `m:oMathPara` | 二期，先占位 |
| OLE/图表/SmartArt | `w:object`、`c:chart`、`dgm:` | 降级占位图 + 明确告警 |

## 3. 会导致渲染错误的硬事实

1. **`mc:AlternateContent` 只能取一份**：同一图形常同时带 `mc:Choice`（DrawingML）与 `mc:Fallback`（VML）。优先取 `mc:Choice`；两份都渲染会导致图片/文本框重复出现。
2. **目录渲染域缓存，不重算页码**：Word 保存时已把 `TOC` 域的结果（条目、前导点、页码、超链接）缓存在 `w:fldCharType="separate"` 与 `end` 之间。直接渲染缓存即可；只有缓存缺失或显式要求重算时才按标题样式生成。目录常包在 `w:sdt`（`docPartGallery="Table of Contents"`）里，不得把 `w:sdt` 漏读或读两遍。
3. **页眉页脚、文本框、表格单元格都是递归内容流**：解析与布局必须能重入，不能假设只有 `w:body` 一层。
4. **布尔开关必须按 ST_OnOff 语义读取**：省略 `w:val` 为真，`w:val` 为 `0`/`false`/`off` 为假（`DocxParser.ReadOnOff`）。**不得只看元素是否存在**——WPS 会给每个普通段落显式写出 `<w:keepNext w:val="0"/>`、`<w:keepLines w:val="0"/>`、`<w:pageBreakBefore w:val="0"/>`、`<w:widowControl w:val="0"/>`（真实样本 `手工测试文档_04.docx` 39 个段落全带），误判会把整篇文档变成每段强制分页（输出 44 页 vs 10 页）。`keepNext`/`keepLines`/`pageBreakBefore` 另带 `KeepNextSet`/`KeepLinesSet`/`PageBreakBeforeSet` 三态：直接格式 `val="0"` 必须能取消 `styles.xml` 样式继承的开关（标题样式常带 `keepNext`/`keepLines`）。`trPr` 的 `tblHeader`/`cantSplit`、`sectPr` 的 `titlePg`、`settings.xml` 的 `evenAndOddHeaders` 同样走 `ReadOnOff`。注意 `settings.xml` 必须经 `XDocument.Root` 读子元素——`XDocument.Element(name)` 只匹配根元素，直接调用会永远取不到 `evenAndOddHeaders`/`defaultTabStop`。

## 4. 安全与解析上限

- `XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；不自动下载任何外部关系。
- ZIP 条目数、单条目解压大小、总解压倍率设上限；条目路径做穿越校验。
- 缺失 part、损坏图片、未知 `r:id` 一律记录明确告警或抛公开异常，不静默跳过。

## 5. 阶段分级（与 `rules.md` 第 0 节一致）

- **阶段 1 必做**：段落与样式、编号列表、表格（合并/跨页表头/行不拆）、节与页面、页眉页脚页码、分页控制、超链接/书签、内嵌图片（JPEG/PNG）、域缓存与目录缓存、`mc:AlternateContent` 去重；2026-12-27 起 1.5 已补文本框（DrawingML + VML）与 `wp:anchor` 绝对定位，1.6 已补脚注尾注（`footnotes.xml`/`endnotes.xml` 解析、编号格式、页底脚注区与文末尾注页）；2026-12-28 起 1.7 已补等宽分栏（`w:cols` 栏数与栏间距、`w:sep` 竖向分隔线、`w:br type="column"` 分栏符、栏满换栏/末栏换页），同日 1.8 已补文字环绕（`wrapSquare/topAndBottom`、`wrapTight/through` 矩形近似、VML `mso-wrap-style`）与层序（`behindDoc` 置底、`relativeHeight` 升序叠放），1.9 已补 `w:docGrid` 行网格吸附（`type=lines/linesAndChars` 且 `linePitch>0` 时：`exact` 不吸附；`atLeast` 取 `max(自然, 行距)` 向上取整为 `linePitch` 整数倍；auto 单倍自然行高 = **行内主导文字片段实际字号 × 该字体自然行高比例**（`FontResolver.GetLineHeightRatio` = `(hhea ascender − descender + lineGap) / upm`，宋体/黑体/仿宋/楷体 1.141、微软雅黑 1.320、等线 1.042、华文仿宋 1.301，缺失时按请求家族名查 `KnownFamilyLineRatios`）向上吸附到 `linePitch` 整数倍，多倍取 `max(倍数 × linePitch, 吸附后的单倍行高)`，空段落/无文字行不乘字体比例，按 `line.Height`（默认字号 × 1.2）× 倍数回落（`LineFontSize = 0`）；含图片的行按 `(行高 + 降部×最大字号)` 向上取整；含内联文本框的行保持自然行高不吸附；段落 `w:snapToGrid=0` 可选关；页眉页脚/文本框/注区不吸附；表格单元格在节有网格且段落未关时参与吸附，且与实际 run 字号同规则）；2026-12-30 真实样本 `手工测试文档_03.docx` 对齐 WPS：vAlign 垂直居中（含 vMerge 合并区）、显式段距 0 覆盖样式、字体自然行高比例（封面空段 1.5 倍 23.4pt、华文仿宋 12pt 附录 31.2pt、表格 10.5pt 23.4pt，样本 9 页）；同日（后半）1.11 已补表格行跨页拆分（`cantSplit` 仍不拆、`trHeight exact` 不拆，其余行超高时按行内段落行切分到下一栏/页并重复表头）；2026-12-29 对齐 WPS 行距/段距：网格行统一基线 `(行高 − (升部+降部)×最大字号)/2 + 升部×最大字号`（升/降部取行内主导字体 `hhea`，`FontResolver.GetVerticalMetrics`，缺省 0.86/0.14），非网格保持 `行高 − 0.132em`（底对齐）或 `0.82em`，行尾收尾标点悬挂（`IsHangingPunctuation`）。
- **DOCX 二期**：基础形状、不等宽分栏与末页等高分栏（balance）、批注/修订、OMML 公式、目录重算、脚注编号重启规则与尾注定位；文字环绕补强（多边形/图片轮廓精确避让、表格单元格避让、锚点之前的上文回绕）；文档字符网格（`snapToChars`/`charSpace`）与网格原点整体对齐。
- **降级/占位**：OLE、图表、SmartArt、复杂渐变阴影、东亚禁则与标点压缩；已知残余（真实样本对照 WPS）：页眉/页脚小字号非网格行高与基线偏差约 1–2.7pt、目录中西文空格宽度、字符网格 `snapToChars`/`charSpace`。
- **明确不做**：ActiveX、宏、外部数据连接。

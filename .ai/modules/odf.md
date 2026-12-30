# 子规则：ODF（ODT / ODS / ODP）转换约定

**读取时机**：任务涉及 `Transtopdf.Odf`、`Odt/Ods/OdpConverter`、ODF 包读取、样式继承或页面/表格/形状排版时，动手前先读完本文件。

方案取舍与覆盖范围见 `doc/11-ODF转换设计.md`。

---

## 1. 模块与入口

| 文件 | 职责 |
|---|---|
| `src/Transtopdf/Odf/OdfModel.cs` | 内部 IR（段落/run/列表/表格/帧/页面/样式） |
| `src/Transtopdf/Odf/OdfPackage.cs` | 安全 ZIP 读取、`mimetype` 校验、XML 防御式加载、图片 part |
| `src/Transtopdf/Odf/OdfStyleResolver.cs` | 自动/命名样式继承、长度单位换算、字体与颜色 |
| `src/Transtopdf/Odf/OdtParser.cs`、`OdtLayoutEngine.cs` | 文字处理解析与排版 |
| `src/Transtopdf/Odf/OdsParser.cs`、`OdsLayoutEngine.cs` | 电子表格解析与网格分页 |
| `src/Transtopdf/Odf/OdpParser.cs`、`OdpLayoutEngine.cs` | 演示文稿解析与页面绘制 |
| `src/Transtopdf/{Odt,Ods,Odp}Converter.cs` | 公开门面（Stream / 文件路径 × 同步 / 异步） |

命名空间 `Transtopdf.Odf`。**零新增运行时依赖**（只用 BCL `ZipArchive` + `XmlReader`/`XDocument`），复用 `Core`/`Pdf` 的 `FontResolver`、`PdfImageSource`、`LinkUriPolicy`、`PdfWriter`。

## 2. 会直接导致写错代码的硬事实

1. **`mimetype` 必须校验且与格式匹配**：ODT=`application/vnd.oasis.opendocument.text`、ODS=`...spreadsheet`、ODP=`...presentation`；类型不符抛 `ConversionException`，不按扩展名猜测。
2. **ZIP 上限沿用 `ConversionOptions`**（`MaxZipEntries`/`MaxUncompressedEntryBytes`/`MaxTotalUncompressedBytes`），逐条目做路径穿越校验；**XML 必须 `DtdProcessing = Prohibit` + `XmlResolver = null`**。
3. **ODF 单位是带后缀字符串**：`cm`/`mm`/`in`/`pt`/`px`/`%`，统一在 `OdfStyleResolver` 换算成 PDF point（1 cm = 72/2.54 pt、1 in = 72 pt、1 px = 0.75 pt），不得散落进布局层。
4. **样式合并要沿 `style:parent-style-name` 链递归并防环**：`office:automatic-styles` 覆盖 `office:styles` 同名项，按 `style:family` 区分；`style:font-name` 需经 `office:font-face-decls` 的 `svg:font-family` 解析后再走 `FontResolver.ResolveForScript`。
5. **ODS 重复属性是硬事实**：`table:number-columns-repeated` / `table:number-rows-repeated` / `table:table-cell@table:number-columns-repeated` 决定真实网格尺寸，忽略会把大表压成几格；合并格由起始格 `number-*-spanned` + 后续 `table:covered-table-cell` 表示，covered 格不重复输出文本。
6. **ODP 页面尺寸取 `style:page-layout-properties`**（`fo:page-width`/`fo:page-height`），不是写死 4:3；`draw:frame` 的 `svg:x/y/width/height` 与 `draw:z-index` 决定位置与层序，文档顺序为默认底到顶。
7. **链接、图片走既有策略**：外部 `xlink:href` 经 `LinkUriPolicy` 白名单；`Pictures/*` 经 `PdfImageSource.TryCreate`，其他格式按 `ConversionOptions.ImageFallback`；字体切换前先 Flush 并累加宽度再推进 X。

## 3. 阶段分级（D25）

- **8.1（已实现）**：公共层 + ODT + O1 基线；**8.2**：ODS + O2；**8.3**：ODP + O3。
- **未来扩展**：公式求值、图表/OLE 真实渲染、SVG 自由路径、ODT 脚注尾注/批注修订、ODS 条件格式、ODP 动画与 3D（见 `PROGRESS.md`）。
- **不做**：宏、外部数据连接、加密 ODF。

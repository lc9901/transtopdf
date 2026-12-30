# 11 · ODF（ODT / ODS / ODP）转换设计（阶段 8，D25）

本文定义 OpenDocument Format 三类文档（文字处理 `.odt`、电子表格 `.ods`、演示文稿 `.odp`）转 PDF 的解析、样式继承、版式、公开 API 与边界。全部在进程内以 .NET 内置 `System.IO.Compression.ZipArchive` + `XmlReader`/`XDocument` 实现，**零新增运行时依赖**，复用 `Transtopdf.Core` 与 `Transtopdf.Pdf` 的字体、图像与写入管线。

---

## 1. 模块与公开 API

| 文件 | 职责 |
|---|---|
| `src/Transtopdf/Odf/OdfModel.cs` | ODF 内部模型：段落/run/列表/表格/帧/页面/样式属性与页面布局 |
| `src/Transtopdf/Odf/OdfPackage.cs` | 安全 ZIP 读取、`mimetype` 校验、XML 防御式加载、图片 part 解析 |
| `src/Transtopdf/Odf/OdfStyleResolver.cs` | `content.xml`/`styles.xml` 自动样式与命名样式继承、单位换算、字体与颜色解析 |
| `src/Transtopdf/Odf/OdtParser.cs` + `OdtLayoutEngine.cs` | ODT 文本解析与排版 |
| `src/Transtopdf/Odf/OdsParser.cs` + `OdsLayoutEngine.cs` | ODS 表格解析与网格分页 |
| `src/Transtopdf/Odf/OdpParser.cs` + `OdpLayoutEngine.cs` | ODP 幻灯片解析与页面绘制 |
| `src/Transtopdf/{Odt,Ods,Odp}Converter.cs` | 公开门面（`namespace Transtopdf`） |

三个门面均提供 `Stream` / 文件路径 × 同步 / 异步共 4 个同构重载，只接受既有 `ConversionOptions?`；无静态可变状态、线程安全、可重入。内部模块命名空间统一为 `Transtopdf.Odf`。

## 2. 包解析与安全（公共层）

1. `mimetype` 首条目必须匹配预期类型：`application/vnd.oasis.opendocument.text` / `...spreadsheet` / `...presentation`；类型不符抛 `ConversionException`，不猜测格式。
2. ZIP 安全上限复用 `ConversionOptions.MaxZipEntries`、`MaxUncompressedEntryBytes`、`MaxTotalUncompressedBytes`；逐条做路径穿越校验（禁止 `..`、根目录绝对路径、盘符），解压时逐字节计数防 zip bomb。
3. XML 使用 `XmlReaderSettings { DtdProcessing = Prohibit, XmlResolver = null }` 加载为 `XDocument`；禁止外部实体与远程 schema 下载。
4. `Pictures/*` 图片经 `PdfImageSource.TryCreate` 识别 JPEG/PNG；其他格式按 `ConversionOptions.ImageFallback`（`Throw` 抛错，其余告警跳过/占位）；`xlink:href` 外部链接仅经 `LinkUriPolicy` 白名单（http/https/mailto）写 PDF `/Link` 注释。
5. 缺失 `content.xml`、损坏 `styles.xml`、未知图片路径均给出明确异常或告警，不静默跳过。

## 3. 样式与单位（公共层）

- 长度解析：`cm`（×72/2.54）、`mm`（×72/25.4）、`in`（×72）、`pt`（×1）、`px`（×0.75）、`%`（相对页面宽或版心宽，按上下文）；无单位按 pt。
- 样式查找：`office:automatic-styles` 与 `office:styles` 合并为按 `style:name` 索引的字典，沿 `style:parent-style-name` 链递归合并（防环），按 `style:family` 区分 paragraph / text / table / table-column / table-row / table-cell / graphic。
- 文本属性：`fo:font-size`、`fo:font-weight`（bold / ≥600）、`fo:font-style`（italic/oblique）、`fo:color`、`style:font-name` → `office:font-face-decls/style:font-face/svg:font-family`（再经 `FontResolver.ResolveForScript` 处理 CJK 回退与合成斜体）。
- 段落属性：`fo:text-align`（start/center/end/justify）、`fo:margin-left/right/top/bottom`、`fo:text-indent`、`fo:line-height`、`fo:keep-with-next`、`fo:break-before`。
- 图形/单元格属性：`fo:background-color`、`fo:border` / `fo:border-left|right|top|bottom`、`fo:padding-*`、`style:vertical-align`。
- 页面布局：`styles.xml` 的 `style:master-page` → `style:page-layout-name` → `style:page-layout-properties` 的 `fo:page-width`/`fo:page-height`/`fo:margin-*`；缺失时回退 A4 纵向（595.28 × 841.89 pt，边距 72 pt）。

## 4. 各格式覆盖范围

### 4.1 ODT（文字处理）
- `office:body/office:text` 下递归解析 `text:p`、`text:h`（`text:outline-level` 收集 `/Outlines`）、`text:list`/`text:list-item`（项目符号与自动编号、悬挂缩进）、`text:table`（表头重复、列宽、合并单元格）、`text:span`、超链接 `text:a`、制表符 `text:tab`、换行 `text:line-break`、多空格 `text:s@text:c`、特殊空格。
- 页眉页脚：`style:header`/`style:footer`（含 `style:header-left`/`footer-left` 在 `style:print-orientation` 或 `style:header-style` 声明奇偶不同时生效），内部走同一段落管线；页码字段 `text:page-number` 与总页数 `text:page-count` 按两遍布局回填。
- 图片：`draw:frame` → `draw:image@xlink:href`；内联按目标矩形等比缩放，浮动 `svg:x`/`svg:y` 按绝对定位绘制。
- 版式常量：无样式指定时正文 `10.5 pt` / 行高 `1.5`，页边距取页面布局；中英混排按脚本分段折行，跨页表头重复。

### 4.2 ODS（电子表格）
- `office:body/office:spreadsheet/table:table`（按文档顺序逐表输出），`table:table-column@table:number-columns-repeated`、列样式宽，`table:table-row@table:number-rows-repeated`、行样式高。
- 单元格：`table:table-cell` / `table:covered-table-cell@table:number-columns-repeated`；`office:value-type`（string / float / percentage / currency / boolean / date / time）取显示文本 `text:p`，数值按基本数字格式（通用/小数位/千分位/百分比/货币符号/ISO 日期）格式化；`table:number-columns-spanned`/`number-rows-spanned` 与 covered 格做合并；`table:style-name` 提供底纹、边框、字体、对齐、自动换行。
- 打印设置：`table:print-ranges`（多区域取第一并告警）、`table:table@table:print="false"` 跳过、分页按页面可用高度与列宽自动切分（横向超宽时自动横向页或等比压缩到版心，按设计实现并记录）；跨页重复 `table:table-header-rows`。

### 4.3 ODP（演示文稿）
- 页面：`office:body/office:presentation/draw:page` 一张一页，页面尺寸取 `style:page-layout-properties`（缺省 28 cm × 21 cm ≈ 793.7 × 595.28 pt）；`draw:page@draw:master-page-name` 的母版背景色/背景图与占位符按页绘制；`presentation:visibility="hidden"` 默认跳过并告警。
- 对象：按 `p:spTree` 等价的文档顺序由底到顶绘制 `draw:frame`（`svg:x/y/width/height` 与 `draw:z-index` 层序）：
  - `draw:text-box`：内部 `text:p`/`text:h`/`text:list` 走 ODT 文本排版，支持 `draw:text-horizontal-align`、`draw:text-vertical-align`；
  - `draw:image`：JPEG/PNG 等比缩放或按框拉伸；
  - `draw:rect`/`draw:ellipse`/`draw:custom-shape`：按外接矩形绘制填充、边框与内部文本（椭圆/自由形状按外接矩形近似并告警）；
  - `draw:line`/`draw:connector`：按端点画直线。
- 超链接 `text:a` 经 `LinkUriPolicy` 写 PDF 链接注释。

## 5. 安全上限与阶段分级

- 公共上限：50 MB 输入、ODT 100,000 段落块 / ODS 500,000 单元格 / ODP 1,000 页、最大 500 个输出页、单页 200,000 绘制指令；超限抛 `ConversionException` 或截断告警。
- **8.1（已实现，2026-12-30）**：`OdfPackage`、`OdfStyleResolver`、`OdtParser`/`OdtLayoutEngine`、`OdtConverter`，`OdtConverterTests` 10 项与 O1 视觉基线。
- **8.2（已实现，2026-12-30）**：`OdsParser`/`OdsLayoutEngine`、`OdsConverter`，`OdsConverterTests` 6 项与 O2 视觉基线。
- **8.3（已实现，2026-12-30）**：`OdpParser`/`OdpLayoutEngine`、`OdpConverter`，`OdpConverterTests` 6 项与 O3 视觉基线。
- **未来扩展**：ODF 公式与 `table:formula`、图表与 OLE 真实渲染、复杂 SVG 矢量与自由曲线、ODT 修订与批注/脚注尾注、ODS 条件格式与数据透视表缓存、ODP 动画与 3D 效果、自定义纸张与页眉页脚字段全集。
- **不做**：宏与脚本、外部数据连接、加密 ODF、公式重算。

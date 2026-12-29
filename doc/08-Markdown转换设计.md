# 08 · Markdown（GFM 子集）转换设计

状态：2026-12-28 设计并实现（D20）；**阶段 6 已完成并验证**（`Transtopdf.Markdown`、`MarkdownConverter`、M1 视觉基线，216/216 测试通过）。

## 1. 范围与边界

| 分类 | 内容 | 处理 |
|---|---|---|
| **本轮完成** | ATX/Setext 标题（1–6 级）、段落与软/硬换行、粗体/斜体/删除线/行内代码/反斜杠转义、链接（`LinkUriPolicy` 白名单）与自动链接 `<url>`、`<br>`、围栏代码块（可带语言）、无序/有序（含起始编号）/嵌套/任务列表、引用（可嵌套）、GFM 管道表格（对齐 + `\|` 转义 + 跨页重复表头）、分隔线、独占段落的本地 JPEG/PNG 图片；编码探测复用纯文本模块 | 手写块级 + 行内解析器产出 `MarkdownDocument`，`MarkdownLayoutEngine` 排版 |
| **近似/告警** | HTML 块跳过并告警；行内图片按替代文本输出并告警；非白名单协议链接只保留文字并告警；远程/内联（`http/https/data/file`）图片跳过并告警；相对路径图片在无基准目录时跳过并告警；非 JPEG/PNG 按 `ImageFallbackPolicy`；嵌套深度超过 8 层按纯文本降级防栈溢出；表格数据行列数多于表头时多余列忽略并告警 | 去重告警，不静默失败 |
| **后续扩展** | 数学公式（LaTeX/OMML）、HTML 内联渲染、脚注、引用式链接（`[text][id]` + 定义）、行内图片嵌入、Setext 之外的扩展语法（如目录、定义列表）、代码块语法高亮 | 见 `PROGRESS.md`「未来扩展（Markdown）」 |

不执行脚本、不加载远程资源、不下载网络图片；`data:` 内联图片不解析。

## 2. 流水线

```
字节流（上限 50 MB）
  → PlainTextEncoding.Decode（复用纯文本模块：BOM → UTF-16 启发 → 严格 UTF-8 → GB18030 → Latin-1）
  → MarkdownParser（块级 → 块模型；行内 → MdRun 列表；上限 MaxBlocks / MaxNesting）
  → MarkdownLayoutEngine（A4 版式、折行、分页、字体分段与绘制指令收集）
  → PdfPage / DrawCommand / PdfLinkAnnotation → PdfWriter（字体子集化与写入器复用）
```

## 3. 模块与文件

| 文件 | 职责 |
|---|---|
| `src/Transtopdf.Markdown/MarkdownModel.cs` | `MarkdownDocument`、`MdBlock` 及其派生记录（段落/标题/代码块/分隔线/图片块/引用/列表/表格）、`MdRun` 与 `MdRunFlags` |
| `src/Transtopdf.Markdown/MarkdownParser.cs` | 块级与行内解析；常量 `MaxInputBytes = 50 MB`、`MaxBlocks = 100_000`、`MaxNesting = 8` |
| `src/Transtopdf.Markdown/MarkdownLayoutEngine.cs` | 唯一几何来源：版式常量、折行与字体分段、分页、列表/引用/代码块/表格/图片绘制、链接注释 |
| `src/Transtopdf/MarkdownConverter.cs` | 公开门面（流/路径 + 异步版本，相对图片按源文件目录解析） |

命名空间是 `Transtopdf.Markdown`；该模块引用 `Transtopdf.PlainText`（复用 `PlainTextEncoding` 与 `WarningSink`）与 `Transtopdf.Core`（`FontResolver`、`PdfImageSource`、`LinkUriPolicy`），通过 `InternalsVisibleTo` 访问内部能力。

## 4. 版式常量

| 常量 | 值 |
|---|---|
| 纸张 | A4 纵向 595.28 × 841.89 pt |
| 页边距 | 左右 `MarginX = 60`，上下 `MarginTop = MarginBottom = 64`（版心宽 475.28） |
| 正文字号 / 行距 | 10.5 pt，行高系数 1.7 |
| 基线 | 行顶向下 `1.08 × 字号`（`BaselineFactor`） |
| 标题字号（H1–H6） | 19 / 16 / 14 / 12.5 / 11.5 / 11 pt；行高系数 1.35；段前 14/12/10/8/6/6，段后 5；强制粗体；H1 下 1.0pt 横线、H2 下 0.7pt 横线（`RuleColor`）；标题色 `(20,24,28)` |
| 列表 | `ListIndent = 18`，符号 X = indent + 1，文本 X = indent + 18；无序符号 `•` / `◦` / `▪` 轮换；有序从列表首个 marker 数字起编号；任务列表符号 `[ ]` / `[x]` |
| 引用 | `QuoteIndent = 12`，左侧竖线宽 2.5（灰 `RuleColor`），文字色 `QuoteColor(89,99,110)`，可嵌套 |
| 代码块 | 等宽字体 `Courier New`（家族名规范化后为 `CourierNew`），字号 9，行高 13.2，内边距 6，底色 `CodeBgColor(244,246,248)`，按行折行分页、每页重绘背景矩形 |
| 行内代码 | 正文字号 × 0.92，等宽字体，颜色 `InlineCodeColor(130,45,60)` + 紧贴文字宽度的底色矩形 |
| 行内强调 | 粗体使用字体粗体变体文件；斜体：西文/代码段使用自带斜体文件（如 `couri.ttf`），中文回退 `SimHei` 时由写入器合成斜体（文本矩阵斜切 tan 12°）；`DrawPieces` 合并相邻片段时比较 `Font.Key` 与 `SyntheticItalic`，直体与斜体不合并 |
| 表格 | 字号 9.5，单元格内边距 X=3 / Y=2.5，边框宽 0.5，表头底色 `TableHeaderBgColor(240,243,246)`；列宽按各列自然宽度比例分配铺满版心、单列最小 32pt；跨页重复表头 |
| 链接 | 文字色 `LinkColor(9,105,218)` + 下划线（基线 −1.4pt），按行合并写入 `PdfLinkAnnotation` |
| 图片 | 自然尺寸按 96 DPI（`px × 72 / 96` pt），只缩小不放大，限制在版心宽与页高内并水平居中；失败降级为斜体 `[图片] alt` 段落 |
| 页数上限 | 500 页，超出截断并告警 |

## 5. 解析规则要点

### 5.1 块级

- 先统一换行（`\r\n` / `\r` → `\n`）、剔除不可打印控制字符并告警，前导 tab 按 4 空格展开（`ExpandLeadingTabs`）。
- 判定顺序：围栏代码块 → ATX 标题 → 分隔线 → 引用 → 列表（避免把 `- - -` 误判为列表项）→ GFM 表格（当前行含 `|` 且下一行是分隔行）→ 独占段落图片 `![alt](src)` → HTML 块（跳过并告警）→ 段落（含 Setext 标题）。
- 段落终止条件 `StartsNewBlock`；硬换行（行尾两空格或 `\`）记为 `"\n"`，软换行两侧均为 CJK 直接拼接、否则补一个空格。
- 表格：解析 `\|` 转义，分隔行 `:---:`/`:---`/`:---` 决定 center/right/left；数据行列数多于表头时多余列忽略并告警。

### 5.2 行内

- 反斜杠转义（`Escapable` 集合）→ 行内代码（等长反引号配对，两侧各裁一个空格）→ 行内图片按替代文本输出并告警 → 链接 `[text](url "title")` 与自动链接 `<url>`（经 `LinkUriPolicy` 白名单，失败只保留文字并告警）→ `<br>` → 强调 `**`/`__`/`*`/`_`/`~~`（`_` 要求词边界，`snake_case` 不当作斜体）→ 普通文本。
- 相邻同 flags/同链接的 run 合并（`"\n"` 不合并），减少绘制指令数量。

## 6. 公开 API 契约

```csharp
public static class MarkdownConverter
{
    void Convert(Stream markdown, Stream pdf, ConversionOptions? options = null, string? imageBaseDirectory = null);
    void Convert(string markdownPath, string pdfPath, ConversionOptions? options = null);
    Task ConvertAsync(Stream markdown, Stream pdf, ConversionOptions? options = null,
        string? imageBaseDirectory = null, CancellationToken cancellationToken = default);
    Task ConvertAsync(string markdownPath, string pdfPath, ConversionOptions? options = null,
        CancellationToken cancellationToken = default);
}
```

- 流重载的相对路径图片按 `imageBaseDirectory` 解析（为空则跳过并告警）；路径重载自动以源 Markdown 所在目录为基准；
- 每次调用独立创建 `FontResolver`/`WarningSink`/解析与布局实例，无跨调用共享状态、线程安全、可重入；
- 输出 PDF 元数据仅含创建时间，不泄露宿主路径；不暴露内部 IR（`MarkdownDocument`/`MdBlock`/`MdRun` 均为 `internal`）。

## 7. 验收

- `MarkdownConverterTests` 18 项：端到端 PDFium 抽取与字体流子集、异步与路径重载、ATX/Setext 标题、行内样式与 `snake_case`、链接协议白名单与注释、标题/正文坐标与 H1 分隔线、硬换行与中英软换行、列表解析与悬挂缩进/编号、代码块背景与等宽字体、引用竖线与灰色文字、表格解析（对齐/转义）与跨页重复表头、图片嵌入与远程/无基准目录降级、分隔线与 HTML 块告警、自动分页、嵌套深度安全上限与超 50 MB 抛错、空输入单空白页；
- M1 视觉样本两页基线（`tests/baselines/M1-p1.png`、`M1-p2.png`，1240×1754），实测数据见 `doc/03` §4.17。

# 子规则：Markdown（GFM 子集）转 PDF 约定

**读取时机**：任务涉及 `Transtopdf.Markdown`、`MarkdownConverter`、Markdown 解析（块级/行内）、列表/引用/代码块/表格/图片排版、链接注释时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍见 `doc/08-Markdown转换设计.md`。

---

## 1. 模块与入口

| 文件 | 职责 |
|---|---|
| `src/Transtopdf.Markdown/MarkdownModel.cs` | `MarkdownDocument`、`MdBlock` 派生记录、`MdRun`、`MdRunFlags` |
| `src/Transtopdf.Markdown/MarkdownParser.cs` | 块级与行内解析；`MaxInputBytes = 50 MB`、`MaxBlocks = 100_000`、`MaxNesting = 8` |
| `src/Transtopdf.Markdown/MarkdownLayoutEngine.cs` | 唯一几何来源：版式常量、折行、字体分段、分页、各类块绘制、链接注释 |
| `src/Transtopdf/MarkdownConverter.cs` | 公开门面（流 + `imageBaseDirectory`、路径重载自动取源 md 所在目录、异步） |

引用 `Transtopdf.PlainText`（复用 `PlainTextEncoding.Decode` 与 `WarningSink`）与 `Transtopdf.Core`（`FontResolver`、`PdfImageSource`、`LinkUriPolicy`）；两个内部访问依赖 `InternalsVisibleTo Transtopdf.Markdown`。

## 2. 解析硬事实

1. 块判定顺序不能乱：围栏 → ATX → 分隔线 → 引用 → 列表（先排 `- - -` 分隔线，否则 `!ThematicRegex.IsMatch(line)` 失败会被当成无序列表）→ GFM 表格（当前行含 `|` 且下一行是分隔行）→ 独占图片 → HTML 块（跳过并告警）→ 段落。
2. `MdRunFlags`：`Bold=1, Italic=2, Code=4, Strike=8, CodeBlock=16`。**围栏代码块必须用 `CodeBlock` 而不是 `Code`**——`Code` 会给每个非空行画行内代码底色小矩形并把字号缩小 0.92（首轮实测 8 行代码画出 9 个矩形）。
3. 行内代码等长反引号配对，两侧各裁一个空格；`_` 强调要求词边界（`snake_case` 不当斜体）；相邻同 flags/同链接 run 合并（`"\n"` 不合并）。
4. 链接只经 `LinkUriPolicy` 白名单（http/https/mailto）；不合法只保留文字并告警，不写注释。
5. 有序列表起始编号取首项 marker 数字（`[3. ...]` 从 3 开始），不是固定从 1。
6. 嵌套深度超过 `MaxNesting(8)` 时按纯文本降级（不递归），40 个 `>` 不得栈溢出。
7. 前导 tab 展开为 4 空格；控制字符剔除并告警。

## 3. 布局硬事实

1. 版式：A4 纵向、`MarginX = 60`、`MarginTop = MarginBottom = 64`、正文 10.5pt / 行高 ×1.7、`BaselineFactor = 1.08`、`MaxPages = 500`；`_cursorY` 以页顶向下计。
2. 字体分段：`Tokenize` 把连续 CJK 合成一段、英文按词、空白单独；折行时 CJK 逐字填、英文整词换行、超宽 token 按字符（保留代理对）强拆；相邻同字体/字号/颜色 piece 用 `FlushGroup` 合并为一条 `DrawTextCommand`，**切字体/字号/颜色前必须先 Flush 再推进 cursorX**（与 XLSX/TXT 同坑，否则叠字）。
3. 字体家族名会被 `FontResolver` 去空格规范化：`"Courier New"` 得到 `FontSource.FamilyName == "CourierNew"`，断言/缓存键按此比较。
4. 行内代码：字号 ×0.92、等宽字体、`InlineCodeColor`、底色矩形只画在 `Flags.HasFlag(Code) && !piece.IsSpace`；围栏代码块（`CodeBlock`）不缩小、不用行内色，整块画背景矩形（每页重画）。
5. 列表悬挂缩进：符号 X = indent + 1、文本 X = indent + `ListIndent(18)`，首段与符号同基线；引用左侧竖线 `DrawLineCommand(indent + 1.5, …, RuleColor, QuoteBarWidth)` 每页插入，文字用 `QuoteColor`。
6. 表格列宽 `AllocateColumns` 按各列自然宽度（表头/数据最大宽 + 2×padding）比例铺满版心、单列最小 32pt；跨页重复表头；边框为单元格矩形。
7. 图片：自然尺寸 `px × 72 / 96`（96 DPI），只缩小不放大，`scale = min(1, min(width/naturalW, maxHeight/naturalH))`，X 居中 `indent + (width - w)/2`、Y = `PageHeight - (_cursorY + h)`；只读本地路径（相对路径按 `imageBaseDirectory`），`http/https/data/file` 跳过告警；失败降级为斜体 `[图片] alt` 段落；`Throw` 策略对非 JPEG/PNG 抛 `ConversionException`。
8. 空输入输出 1 页空白页；超页告警「…超过 500 页上限，已截断后续内容。」。

## 4. 阶段分级（D20）

- **阶段 6（已实现并完成）**：上述块级/行内解析、A4 版式、列表/引用/代码块/表格/图片/分隔线/链接注释、安全上限；`MarkdownConverterTests` 18 项与 M1 两页视觉基线。
- **未来扩展**：数学公式、HTML 内联渲染、脚注、引用式链接、行内图片嵌入、代码高亮（见 `PROGRESS.md`「未来扩展（Markdown）」）。
- **不做**：执行脚本、加载远程资源、下载网络图片、解析 `data:` 内联图片。

# 子规则：纯文本（TXT）解析与排版约定

**读取时机**：任务涉及 `Transtopdf.PlainText`、`TxtConverter`、文本编码探测、纯文本折行/分页版式时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍见 `doc/06-纯文本转换设计.md`。

---

## 1. 模块与入口

| 文件 | 职责 |
|---|---|
| `src/Transtopdf/PlainText/Model.cs` | `PlainTextModel`（`Lines`、`EncodingName`）、`PlainTextLine(Text, StartsNewPage)`、`WarningSink` |
| `src/Transtopdf/PlainText/PlainTextEncoding.cs` | 编码探测与解码（`Decode` 返回 `(Text, EncodingName)`） |
| `src/Transtopdf/PlainText/PlainTextParser.cs` | 读字节（`MaxInputBytes = 50 MB`，超限抛 `ConversionException`）、解码、换行/换页/控制字符处理、`MaxLines = 200_000` 截断 |
| `src/Transtopdf/PlainText/PlainTextLayoutEngine.cs` | 版式常量与折行/分页/绘制；`MaxPages = 500` |
| `src/Transtopdf/TxtConverter.cs` | 公开门面（4 重载，与其它 Converter 同构） |

命名空间是 **`Transtopdf.PlainText`**，不是 `Transtopdf.Text`（后者会遮蔽 OpenXml 的 `Text` 类，导致测试项目大面积 CS0118）。

## 2. 编码探测硬事实

1. 必须静态注册 `Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)`（`System.Text.Encoding.CodePages`，MIT）才能 `Encoding.GetEncoding("GB18030")`；.NET 8 默认没有 GBK 代码页。
2. BOM 判断顺序：**UTF-32 LE（`FF FE 00 00`）必须在 UTF-16 LE（`FF FE`）之前**，否则 UTF-32 LE 会被当成 UTF-16 LE 解出含 NUL 垃圾。
3. 无 BOM 的 UTF-16 按 NUL 字节分布启发（奇数位 NUL 多为 LE，偶数位多为 BE）；纯中文的 UTF-16 无 BOM 两者都低，会落到严格 UTF-8 检测。
4. 严格 UTF-8 用 `new UTF8Encoding(false, true)`，抛 `DecoderFallbackException` 才回退 GB18030。极少数 GBK 序列恰构成合法 UTF-8 会误判（已知限制，不用统计模型）。
5. 测试构造字节时注意：`Encoding.UTF32.GetBytes` / `Encoding.Unicode.GetBytes` **不含 BOM**，需显式拼 `GetPreamble()`；`GB18030` 在测试里同样要先注册 provider。
6. `DecoderFallbackException` 继承 `ArgumentException`，同一 try 里 `catch (ArgumentException)` 之后不能再写 `catch (DecoderFallbackException)`（CS0160）。

## 3. 解析硬事实

1. `\r\n` 先替换再替换裸 `\r`，否则一个 CRLF 变成两个换行。
2. 换页符 `\f`：只结束**非空**当前行并置 `pendingNewPage=true`；行首/文首 `\f` 不产生空行，连续 `\f` 合并，文末 `\f` 丢弃（避免整页空白）。
3. `\n` 总是落行（保留空行）；以 `\n` 结尾时末尾不再补空行（靠"循环结束后 sb 非空才补行"自然实现）。
4. 控制字符（`< 0x20` 且非 `\t`/`\n`/`\f`，以及 `0x7F`）移除并统计，告警一次。

## 4. 版式常量与坐标

- A4 纵向 `595.28 × 841.89`，四边 `Margin = 72`，字号 `10.5`，行距 `1.5`（行高 15.75），每页 44 行；`BaselineFactor = 1.1`（基线距行顶）。
- 首行基线（PDF y）= `PageHeight - Margin - 10.5 * 1.1 = 758.34`；X 恒为 `Margin`。
- 字号取 `ConversionOptions.DefaultFontFamily`（缺省 SimHei），CJK 段在请求字体不支持 CJK 时回退 `SimHei`；同一行内同字体片段合并为一条 `DrawTextCommand`，切换字体时**先保存宽度 `Flush()` 再 `cursorX += completedWidth`**（与 XLSX 同坑：先清空再累加会把字叠印）。
- 制表位按逻辑行内宽度展开为 4 空格宽的整数倍（折行后不重算），展开后的空格是 `Piece(IsSpace: true)`；行长满时行尾空白裁掉，行首缩进保留。
- 页数上限判断：`if (pages.Count >= MaxPages) overflow = true`（`pages.Count` 是已完成页数，不能用 `+1 >= MaxPages`，否则少一页）。
- 空文档必须输出 1 页空页（`PdfPage` 指令为空），不输出 0 页。

## 5. 阶段分级（D18）

- **阶段 4（已实现并完成）**：上述编码探测、解析规则、A4 版式、折行/制表位/换页符/自动分页、安全上限；`TxtConverterTests` 11 项与 T1 三页视觉基线。
- **未来扩展**：自定义纸张/字号/字体/行距选项、Markdown/CSV/TSV 结构化排版、页码与页眉页脚、等宽字体切换（见 `PROGRESS.md`「未来扩展（TXT）」）。
- **不做**：标记语言解析、宏、外部转换工具。

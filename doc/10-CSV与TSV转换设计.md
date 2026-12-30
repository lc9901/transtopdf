# 10 · CSV / TSV 转换设计（阶段 7，D24）

本文定义 CSV（逗号分隔）与 TSV（制表符分隔）转 PDF 的解析、版式、公开 API 与边界。两类格式共用一套表格解析与布局管线，作为单一程序集 `Transtopdf.dll` 内的模块目录实现，复用 `Transtopdf.Core` 与 `Transtopdf.Pdf`，不新增依赖。

---

## 1. 模块与公开 API

| 文件 | 职责 |
|---|---|
| `src/Transtopdf/Tabular/TabularModel.cs` | `TabularDocument`、`TabularRow`、`TabularCell`、分隔符常量 |
| `src/Transtopdf/Tabular/TabularParser.cs` | RFC 4180 状态机解析、编码探测、控制字符清理、安全上限 |
| `src/Transtopdf/Tabular/TabularLayoutEngine.cs` | 唯一几何来源：列宽分配、单元格折行、分页、表头重复、绘制指令 |
| `src/Transtopdf/CsvConverter.cs` | 公开门面（CSV，`,` 分隔） |
| `src/Transtopdf/TsvConverter.cs` | 公开门面（TSV，`\t` 分隔） |

命名空间 `Transtopdf.Tabular` 为内部模块；门面位于 `namespace Transtopdf`。两个门面均提供 4 个同构重载（`Stream` / 文件路径 × 同步 / 异步），只接受既有 `ConversionOptions?`，不新增选项类型、不改 `ConversionOptions` 默认值：

```csharp
public static class CsvConverter
{
    public static void Convert(Stream csv, Stream pdf, ConversionOptions? options = null);
    public static void Convert(string csvPath, string pdfPath, ConversionOptions? options = null);
    public static Task ConvertAsync(Stream csv, Stream pdf, ConversionOptions? options = null,
        CancellationToken cancellationToken = default);
    public static Task ConvertAsync(string csvPath, string pdfPath, ConversionOptions? options = null,
        CancellationToken cancellationToken = default);
}
// TsvConverter 签名相同
```

线程安全、可重入、无静态可变状态；每次调用独立创建解析、字体与布局实例。

## 2. 解析规则

1. **编码探测**：复用 `PlainTextEncoding.Decode`（UTF-8 BOM / UTF-32 BOM / UTF-16 BOM 与无 BOM 启发 / 严格 UTF-8 → GB18030 → Latin-1），GB18030 由 `PlainTextEncoding` 静态注册 `CodePagesEncodingProvider`。
2. **RFC 4180 状态机**：
   - 字段以 `"` 包围时，内部的分隔符与换行（CRLF / LF / CR）属于字段内容；`""` 转义为一个 `"`；
   - 非引号字段在分隔符或行尾结束；引号未闭合到文件末尾时按闭合处理并告警；
   - 行结束符统一归一化，末尾仅由换行产生的空行忽略；含空字段的行保留；
   - TSV 不把 `"` 当作引号（避免制表符文本中的引号破坏列结构），字段仅按 `\t` 切分，行内换行按 `\n` / `\r\n` / `\r` 切分。
3. **控制字符**：剔除 `< 0x20` 且非 `\t`/`\r`/`\n` 及 `0x7F`，告警一次；`\t` 在 CSV 字段中视为普通制表符并按 4 空格展开。
4. **安全上限**：输入 50 MB、200,000 行、1,024 列；超限抛 `ConversionException`（行数/列数超限时给出明确消息，不按恶意坐标预分配大数组）。

## 3. 版式与几何（唯一几何来源为布局引擎）

- 页面：A4 纵向 `595.28 × 841.89 pt`，左右边距 `36 pt`、上下边距 `48 pt`，版心宽 `523.28 pt`；固定纸张，不暴露纸张选项。
- 字号与行高：正文 `9 pt`、行高 `12.5 pt`；表头 `9 pt` 加粗，浅灰底纹 `RGB(238,241,245)`，首行表头在每一页顶部重复。
- 列宽：按各列自然宽度（表头与数据最大单行宽度 + `2 × CellPadding`，下限 24 pt）分配；**单列自然宽封顶为版心的 45%**（避免一列超长 URL 把其余列压成竖条），每列保留最小宽 `min(max(MinColumnWidth, 56), usableW / colCount)`；随后最多 5 轮迭代按 `usableW / 总宽` 等比缩放并逐列夹在 `[minAllowed, cap]` 内，最后把残差并入最宽列，使总宽精确等于版心宽；超宽列由单元格折行容纳。
- 单元格：左右内边距 `4 pt`、上下 `2 pt`，细边框 `0.5 pt` `RGB(180,186,196)`；单元格内折行遵循 CJK 逐字、英文整词、超长 token 按字符（保留代理对）强拆；中英混排按 `FontResolver.ResolveForScript` 分段并先累加前段宽度再推进 X 坐标（避免叠字），相邻同字体片段合并为一条 `DrawTextCommand`。
- 分页：行高按该行各单元格折行后的最大行数 × 行高 + 上下内边距计算；当前页剩余高度不足时换页，表头行在续页重新绘制；单行高度超过整页可用高度时按折行切片跨页续排（各单元格独立续排且不重复输出内容）。
- 空输入输出 1 页空页；页数上限 `500`，超出截断并告警「…超过 500 页上限，已截断后续内容。」。
- 坐标系：内部自顶向下累计，输出绘制指令时转换为 PDF point、原点左下、Y 轴向上。

## 4. 阶段分级与验收

- **阶段 7（已实现，2026-12-30）**：上述 RFC 4180 / TSV 解析、编码探测、列宽、折行、表头重复、分页、字体裁剪与安全上限；`CsvConverterTests` 10 项（`TsvConverter` 复用同一测试覆盖）与 C1/C2 视觉基线。
- **未来扩展**：自定义分隔符/引号/编码选项、首行不作表头开关、数字右对齐与日期/货币格式化、多表合并、合并单元格、CSV 公式与注释行。
- **不做**：自动类型推断与公式求值、外部编码猜测统计模型、HTML 内嵌渲染。

**验收样本 C1**：A4 纵向 2 页 CSV，覆盖中英混排、引号内逗号与换行、`""` 转义、长 URL 强拆、空字段、列宽比例与跨页重复表头；TSV 以同一数据制表符版本 `C2` 验证字段不把引号当包围符。基线为 150 DPI PNG，见 `doc/03`。

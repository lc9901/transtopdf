# 子规则：CSV / TSV（结构化表格）转换约定

**读取时机**：任务涉及 `Transtopdf.Tabular`、`CsvConverter`、`TsvConverter`、RFC 4180 解析、列宽与单元格折行时，动手前先读完本文件。

方案取舍见 `doc/10-CSV与TSV转换设计.md`。

---

## 1. 模块与入口

| 文件 | 职责 |
|---|---|
| `src/Transtopdf/Tabular/TabularModel.cs` | `TabularDocument`、`TabularRow`、`TabularCell`、分隔符常量 |
| `src/Transtopdf/Tabular/TabularParser.cs` | RFC 4180 / TSV 状态机、编码探测、控制字符清理、上限 |
| `src/Transtopdf/Tabular/TabularLayoutEngine.cs` | 唯一几何来源：列宽、折行、表头重复、分页、绘制指令 |
| `src/Transtopdf/CsvConverter.cs`、`TsvConverter.cs` | 公开门面（Stream / 文件路径 × 同步 / 异步） |

命名空间 `Transtopdf.Tabular`；复用 `PlainTextEncoding.Decode`、`FontResolver`、`PdfWriter`。不新增依赖，不改 `ConversionOptions` 默认值。

## 2. 会直接导致写错代码的硬事实

1. **TSV 不启用引号状态机**：`"` 在 TSV 中是普通字符，只按 `\t` 切列；CSV 才按 RFC 4180 处理 `"` 包围与 `""` 转义，避免 TSV 中带引号文本破坏列结构。
2. **编码探测直接调 `PlainTextEncoding.Decode`**，不要另写 BOM 判断；UTF-32 LE 必须先于 UTF-16 LE。
3. **行尾空行忽略、含空字段的行保留**：只有「末尾由换行产生的空行」丢弃；`,,` 产生的空字段必须保留列位。
4. **中英混排按 `FontResolver.ResolveForScript` 分段**：切换字体前必须先 `Flush()` 当前片段并累加其宽度再推进 `cursorX`，否则整段叠字（与 XLSX/TXT/Markdown 同坑）。
5. **列宽按自然宽度比例铺满版心**，单列最小 40pt；单行超高时按单元格折行切片跨页续排，续页重复表头。
6. 上限：50 MB 输入、200,000 行、1,024 列、500 页；页数判断用 `pages.Count >= MaxPages`（不是 `+1`）。空输入输出 1 页空页。

## 3. 阶段分级（D24）

- **阶段 7（已实现）**：上述解析、版式、分页与 C1（CSV）/ C2（TSV）视觉基线。
- **未来扩展**：自定义分隔符/引号/编码、首行不作表头、数字右对齐与格式化、多表合并（见 `PROGRESS.md`）。
- **不做**：公式求值与类型自动推断、HTML 内嵌渲染。

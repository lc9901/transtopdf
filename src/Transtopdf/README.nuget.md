# Transtopdf

纯托管 C# 文档转 PDF 库：DOCX / PPTX / XLSX / TXT / JPEG·PNG 图片 / Markdown / CSV·TSV / ODT·ODS·ODP → PDF。  
全进程内解析与生成，**不依赖 Office / WPS / OnlyOffice / LibreOffice / COM 或任何外部转换进程**；PDF 内置字体子集裁剪（只嵌入实际使用的字形），不整份嵌入字体。

- 目标框架：**.NET 8.0**
- 运行时依赖：`DocumentFormat.OpenXml`（MIT）、`HarfBuzzSharp`（MIT）、`System.Text.Encoding.CodePages`（MIT）
- 许可：MIT · 源码与示例：<https://github.com/lc9901/transtopdf>

> 当前为预览版（`0.2.0-preview`），接口与版式细节可能随版本调整。

## 安装

```bash
dotnet add package Transtopdf
```

## 支持的格式

| 输入 | 转换器 | 说明 |
|---|---|---|
| `.docx` | `DocxConverter` | 样式与字体（含主题字体、CJK 回退与合成斜体）、编号列表、表格（合并/跨页表头/行拆分）、分节与页面、页眉页脚、图片、超链接与书签、PDF 书签大纲（Outlines）、目录域求值与制表位前导符、文本框与浮动对象、脚注尾注、等宽分栏、文字环绕、文档网格与行距/段距对齐、CFF/OTF 字体 |
| `.pptx` | `PptxConverter` | 幻灯片尺寸与顺序、主题色/主题字体、母版与版式继承、项目符号、表格、组合、图片、超链接、背景 |
| `.xlsx` | `XlsxConverter` | 网格/样式/合并单元格、数字格式（日期/货币/百分比/科学计数等）、打印区域与打印标题、分页符、页眉页脚、图片、条件格式（`cellIs`/`colorScale`） |
| `.txt` | `TxtConverter` | 编码探测（UTF-8/UTF-16/UTF-32/GB18030）、换页符、制表位、中英折行、自动分页 |
| `.jpg` / `.png` | `ImageConverter` | 一图一页、A4 横纵向自适应、等比居中；支持多图按顺序合并为一本 PDF |
| `.md` | `MarkdownConverter` | GFM 常见子集：标题、段落、强调、行内代码、链接、围栏代码块、列表/任务列表、引用、管道表格、分隔线、本地图片 |
| `.csv` / `.tsv` | `CsvConverter` / `TsvConverter` | RFC 4180 引号/转义/引号内换行（TSV 不启用引号状态机）、编码探测、A4 表格版式、表头每页重复、单元格折行与超长 token 强拆 |
| `.odt` | `OdtConverter` | 标题大纲（PDF 书签）、段落/字符样式继承、列表、表格、链接、图片、页眉页脚与页码字段 |
| `.ods` | `OdsConverter` | 重复行列与合并单元格、数字/货币/百分比/日期格式、打印区域与隐藏表、跨页重复表头 |
| `.odp` | `OdpConverter` | 幻灯片一页一张、自定义页面尺寸、母版背景、形状填充与边框、文本框、图片、超链接 |

## 快速开始

```csharp
using Transtopdf;
using Transtopdf.Core; // ConversionException 在这个命名空间

// 文件路径：同步
DocxConverter.Convert("input.docx", "output.pdf");
PptxConverter.Convert("deck.pptx", "deck.pdf");
XlsxConverter.Convert("report.xlsx", "report.pdf");
TxtConverter.Convert("notes.txt", "notes.pdf");
MarkdownConverter.Convert("README.md", "readme.pdf");   // 相对图片按 md 所在目录解析
CsvConverter.Convert("table.csv", "table.pdf");
TsvConverter.Convert("data.tsv", "data.pdf");
OdtConverter.Convert("doc.odt", "doc.pdf");
OdsConverter.Convert("sheet.ods", "sheet.pdf");
OdpConverter.Convert("slides.odp", "slides.pdf");

// 多张图片按顺序合并为一本 PDF（仅 JPEG/PNG）
ImageConverter.Convert(new[] { "p1.jpg", "p2.png" }, "album.pdf");
```

### 流 + 异步 + 选项

```csharp
using Transtopdf;
using Transtopdf.Core;

var options = new ConversionOptions
{
    // 额外字体目录（优先于系统字体目录）；Linux 服务器未装中文字体时指定
    FontDirectories = new[] { "/usr/share/fonts" },
    // 目标字体缺失时的回退顺序（家族名）
    FontFallbacks = new[] { "Noto Sans CJK SC", "SimSun", "Microsoft YaHei" },
    // 文档未指定有效字体时使用的默认字体
    DefaultFontFamily = "SimHei",
    // 不支持的图片/图形策略：PlaceholderWithWarning（默认）/ SkipWithWarning / Throw
    ImageFallback = ImageFallbackPolicy.Throw,
};

await using var input = File.OpenRead("input.pptx");
await using var output = File.Create("output.pdf");
await PptxConverter.ConvertAsync(input, output, options);
```

Markdown 流式转换可传 `imageBaseDirectory` 指定相对图片的基准目录：
`MarkdownConverter.Convert(markdownStream, pdfStream, options, imageBaseDirectory)`。

## 公开 API 一览

命名空间 `Transtopdf`：

| 类型 | 成员 |
|---|---|
| `DocxConverter` / `PptxConverter` / `XlsxConverter` / `TxtConverter` / `CsvConverter` / `TsvConverter` / `OdtConverter` / `OdsConverter` / `OdpConverter` | `Convert(Stream, Stream, ConversionOptions?)`、`ConvertAsync(Stream, Stream, ConversionOptions?, CancellationToken)`、`Convert(string path, string pdfPath, ConversionOptions?)` |
| `MarkdownConverter` | 上述重载 + `imageBaseDirectory` 参数（路径重载自动取源 md 所在目录） |
| `ImageConverter` | `Convert(Stream, Stream, …)`、`Convert(IReadOnlyList<byte[]>, Stream, …)`、`Convert(string, string, …)`、`Convert(IReadOnlyList<string>, string, …)`，以及流的异步版本 |
| `ConversionOptions` | `FontDirectories`、`FontFallbacks`、`DefaultFontFamily`、`MaxZipEntries`、`MaxUncompressedEntryBytes`、`MaxTotalUncompressedBytes`、`AcceptRevisions`、`ImageFallback` |
| `ImageFallbackPolicy` | `PlaceholderWithWarning`（默认）、`SkipWithWarning`、`Throw` |

命名空间 `Transtopdf.Core`：

- `ConversionException`：转换失败时抛出的公开异常（输入损坏、格式不支持且策略为 `Throw`、尺寸/页数超上限等）。

线程安全：所有转换器无静态全局可变状态，每次调用独立创建解析与布局实例，可重入、可在服务端并发调用。

## 字体与部署

- 默认使用**宿主系统字体**（Windows 常见 `SimHei`、`SimSun`、`Arial` 等；`DefaultFontFamily` 缺省为 `SimHei`）。
- Linux / 容器部署请安装中文字体，或用 `FontDirectories` 指定字体目录；字体缺失时可按 `FontFallbacks` 回退。
- PDF 只嵌入实际使用字形的子集（中文文档字体流通常在几十至两百 KB 量级）。
- 上游 `HarfBuzzSharp` 会带入各平台原生资产；若目标运行环境缺少对应 native 库，请按平台补充 `HarfBuzzSharp.NativeAssets.*`。

## 已知限制（当前预览版）

- 图片仅支持 JPEG 与 PNG（PNG 限 8-bit 非隔行）；文档类输入中其他位图格式按 `ImageFallback` 处理。
- 部分低频元素按占位/近似输出（如 PPTX 图表/SmartArt/OLE、XLSX 真实图表、DOCX OMML 公式与批注）；版式与覆盖边界详见仓库 `doc/` 目录。
- 支持 TTC 字体集合与多词家族名、粗/斜体变体（`Microsoft YaHei`、`Times New Roman`、`Courier New` 等自动匹配），中文字符落到不含 CJK 字形字体时按 `DefaultFontFamily` → `FontFallbacks` → 系统 CJK 字体回退；`SimHei`/`宋体` 等无斜体变体的字体自动按合成斜体（文本矩阵斜切）绘制。
- CSV/TSV 与 ODF（ODT/ODS/ODP）不新增运行时依赖（CSV/TSV 复用纯文本编码探测，ODF 使用 BCL `ZipArchive` + XML 解析）；ODF 不支持公式、图表/OLE 真实渲染、宏与加密包，ODP 椭圆/自由形状按外接矩形近似，ODT/ODS 处理主文档流。
- 各模块有输入体积与页数保护上限（如 500 页、TXT/CSV/TSV/Markdown 50 MB、CSV/TSV 20 万行、图片单张 100 MB）：超限时抛 `ConversionException` 或按上限截断；不建议用于超大文档。
- 暂不提供告警回调（内部按消息去重记录）；不支持的元素按 `ImageFallback` 策略降级。

## 更多文档

- 快速开始与完整示例：<https://github.com/lc9901/transtopdf/blob/main/doc/README.md>
- 包规划与格式设计、验收基线：<https://github.com/lc9901/transtopdf/tree/main/doc>

## 许可

MIT，详见仓库根目录 `LICENSE`。

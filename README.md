# transtopdf

C# 实现的 `docx` / `pptx` / `xlsx` / `txt` / 图片（`jpg`、`png`）/ `markdown` / `csv`、`tsv` / `odt`、`ods`、`odp` → PDF 转换库，对外以**单一 NuGet 包 `Transtopdf`**（单一程序集 `Transtopdf.dll`，**D21**）分发。

**核心约束**：全进程内解析与生成，不依赖 Microsoft Office、WPS、OnlyOffice、LibreOffice、COM 自动化或任何外部转换进程；PDF 必须做字体子集裁剪，不整份嵌入字体。

## 快速开始（NuGet）

```bash
dotnet add package Transtopdf
```

```csharp
using Transtopdf;
using Transtopdf.Core; // ConversionException

DocxConverter.Convert("input.docx", "output.pdf");
PptxConverter.Convert("deck.pptx", "deck.pdf");
XlsxConverter.Convert("report.xlsx", "report.pdf");
TxtConverter.Convert("notes.txt", "notes.pdf");
MarkdownConverter.Convert("README.md", "readme.pdf");
CsvConverter.Convert("table.csv", "table.pdf");
TsvConverter.Convert("data.tsv", "data.pdf");
OdtConverter.Convert("doc.odt", "doc.pdf");
OdsConverter.Convert("sheet.ods", "sheet.pdf");
OdpConverter.Convert("slides.odp", "slides.pdf");
ImageConverter.Convert(new[] { "1.jpg", "2.png" }, "album.pdf");   // 多图合一

// 流 + 异步 + 选项
var options = new ConversionOptions
{
    FontDirectories = new[] { "/usr/share/fonts" },
    FontFallbacks = new[] { "Noto Sans CJK SC", "SimSun" },
    ImageFallback = ImageFallbackPolicy.Throw,
};
await using var input = File.OpenRead("input.pptx");
await using var output = File.Create("output.pdf");
await PptxConverter.ConvertAsync(input, output, options);
```

完整使用示例、`ConversionOptions` 说明、字体部署与已知限制见 [`doc/09-快速开始与使用示例.md`](doc/09-快速开始与使用示例.md)；NuGet 包页面展示的 README 为 [`src/Transtopdf/README.nuget.md`](src/Transtopdf/README.nuget.md)。


## 当前状态

- 阶段 0（规则与工程底座）：已完成。
- 阶段 1（DOCX → PDF）：**功能封版**（1.1–1.11），普通文档主链路可用（文本/样式/表格与行拆分/页眉页脚/编号/插图/超链接与书签注释/图片裁剪/`mc:AlternateContent` 去重/文本框递归与 `wp:anchor` 浮动定位/脚注尾注/等宽分栏与分栏符/文字环绕与 `behindDoc`、`relativeHeight` 层序/`w:docGrid` 行网格吸附/CFF、OTF 字体紧凑子集嵌入 + S1–S11 视觉回归基线）；真实样本基线与增强项列入 `PROGRESS.md`「未来扩展（DOCX）」。
- 阶段 2（PPTX → PDF）：**常见内容已完成**（D16）：`Transtopdf.Pptx` + `PptxConverter` 覆盖页面尺寸/顺序/隐藏页、基础形状与文本/图片/连接符、主题色与主题字体、母版/版式占位符继承、项目符号、自动调整、超链接注释、表格与组合；P1–P3 视觉基线，146/146 测试通过；低频装饰/复杂对象见 `PROGRESS.md`「未来扩展（PPTX）」。
- 阶段 3（XLSX → PDF）：**常见内容已完成**（D17）：`Transtopdf.Xlsx` + `XlsxConverter` 覆盖工作簿/样式/共享字符串/工作表解析、列宽行高网格、自动分页与缩放、填充/边框/字体/对齐/换行、合并单元格、打印网格线与完整数字格式（日期/时间/货币/科学计数/四段式）、打印标题行列、手动分页符、页眉页脚、行列标题与居中、`shrinkToFit`/`###`/缩进/旋转、单元格图片（三种锚点与裁剪）、条件格式基础规则（`cellIs`/`colorScale`）；X1–X3 视觉基线，176/176 测试通过；低频项见 `PROGRESS.md`「未来扩展（XLSX）」。
- 阶段 4（纯文本 TXT → PDF）：**已完成**（D18）：`Transtopdf.PlainText` + `TxtConverter` 覆盖编码探测（UTF-8/UTF-16/UTF-32/GB18030）、换行与换页符、控制字符清理、A4 固定版式（1 英寸边距/10.5pt/1.5 倍行距/4 空格制表位）、中英字体回退、按词/按字折行与超长 token 强拆、自动分页；T1 三页视觉基线，188/188 测试通过。
- 阶段 5（图片 JPEG/PNG → PDF）：**已完成**（D19）：`Transtopdf.Image` + `ImageConverter` 覆盖一张图一页（按图片方向取 A4 横向/纵向、等比缩放居中、无页边距）、多张图片按顺序合并为一本 PDF、JPEG `/DCTDecode` 与 PNG FlateDecode 透传、非 JPEG/PNG 按 `ImageFallbackPolicy` 回退、500 页 / 100 MB 上限；I1 两页视觉基线，216/216 测试通过。
- 阶段 6（Markdown → PDF）：**已完成**（D20）：`Transtopdf.Markdown` + `MarkdownConverter` 覆盖 GFM 常见子集（ATX/Setext 标题、段落、粗体/斜体/删除线/行内代码/链接与协议白名单、围栏代码块、有序/无序/嵌套/任务列表、引用、GFM 管道表格跨页重复表头、分隔线、独占段落本地图片）、A4 纵向版式与中英字体分段折行、编码探测复用纯文本模块；M1 两页视觉基线，216/216 测试通过。
- 阶段 7（CSV / TSV → PDF）：**已完成**（D24）：`Transtopdf.Tabular` + `CsvConverter`/`TsvConverter`：RFC 4180 引号/转义/引号内换行（TSV 不做引号状态机）、编码探测复用纯文本、A4 表格版式（表头底纹与每页重复、列宽按自然宽封顶 45% 版心并迭代缩放、单元格折行与超长 token 强拆、跨页重复表头）；C1/C2 视觉基线，全量 274/274 测试通过。
- 阶段 8（ODT / ODS / ODP → PDF）：**已完成**（D25）：`Transtopdf.Odf` + `OdtConverter`/`OdsConverter`/`OdpConverter`：零新增依赖（`ZipArchive` + `XmlReader`），校验 `mimetype` 与 ZIP/XML 安全上限；ODT 标题大纲/样式继承/列表/表格/链接/图片/页眉页脚页码字段两遍回填/PDF 书签；ODS 重复行列/合并单元格/打印区域与隐藏表/数字日期格式/跨页表头；ODP 一页一张幻灯片、`z-index` 与文档顺序、母版背景、形状填充与 `svg:stroke-*` 边框、文本框、图片与链接注释；O1–O3 视觉基线，全量 274/274 测试通过。
- 分发（D21，2026-12-29）：8 个运行时项目合并为单项目 `src/Transtopdf` / 单程序集 `Transtopdf.dll` / 单 NuGet 包 `Transtopdf`；`0.1.0-preview.1` 打包与本地源第三方安装验证通过（产出 215 KB nupkg，依赖仅 OpenXml/HarfBuzzSharp/CodePages），已发布到 nuget.org；`0.2.0-preview` 已完成打包与本地复验，待手工上传。
- 字体修复（D22，2026-12-29）：`FontResolver` 支持多词家族名（`Microsoft YaHei`/`Times New Roman`/`Courier New` 等）、粗/斜体/粗斜体变体、TTC 按 PostScript 名精确选 face；DOCX 分离 `ascii`/`eastAsia` 字体槽并解析 `theme1.xml` 主题字体；DOCX/PPTX/XLSX/TXT/Markdown 统一按字符脚本回退 CJK 字体；`PdfWriter` 容忍仅含 `.notdef` 的字体子集（不再因 TTC/空 cmap 转换失败）；补充**合成斜体**：`SimHei`/`宋体` 等无斜体变体的字体被请求斜体时按 PDF 文本矩阵斜切（tan 12°）绘制，自带斜体变体的字体（`Arial` 等）仍用真斜体，直体与斜体不再被合并为同一绘制指令（DOCX/PPTX/XLSX/Markdown 全部格式生效）；全量 232/232 测试通过（`FontResolutionTests` 16 项），20 个 DOCX + 8 个 PPTX 字体变体探针全部成功；S1/M1/P1/X1 基线重生成并人工核对。注：粗体仍只用字体自带粗体变体文件，`SimHei`/`宋体` 暂无合成粗体。

## 技术路线

```
OOXML 解析（DocumentFormat.OpenXml）→ 文档 IR → 布局引擎 → 绘制指令 + glyph 使用集合
                                                        │
                                   ┌────────────────────┴────────────────────┐
                                   ▼                                         ▼
                     HarfBuzzSharp 整形/测字宽                    hb-subset 字体裁剪
                                   └────────────────────┬────────────────────┘
                                                        ▼
                                        IPdfWriter → 子集化 PDF
```

- 目标框架：**.NET 8.0**
- 工程形态（**D21**，2026-12-29）：运行时模块合并为**单一项目 `src/Transtopdf`**，内部按目录与命名空间分层（`Core/`、`Docx/`、`Pptx/`、`Xlsx/`、`PlainText/`、`Image/`、`Markdown/`、`Tabular/`、`Odf/`、`Pdf/` 与门面转换器），打包产出单个 `Transtopdf` NuGet 包 / 单个 `Transtopdf.dll`；分层约束（解析不碰 PDF、布局是唯一几何来源、写入器不认识 OOXML）不变
- 主包运行时依赖：`DocumentFormat.OpenXml`（MIT）+ `HarfBuzzSharp`（MIT）+ `System.Text.Encoding.CodePages`（MIT，仅用于 TXT/CSV/TSV 的 GBK/GB18030 解码）；CSV/TSV 与 ODF 模块零新增依赖
- PDFiumCore（Apache-2.0）：仅测试项目使用，负责渲染页图与文本抽取校验
- SkiaSharp（MIT）：可选依赖，仅用于非 JPEG/PNG 位图解码与复杂图形降级；不参与 PDF 生成
- 字体来源：默认使用宿主系统字体，可通过 `ConversionOptions.FontDirectories` 扩展；是否提供开源 CJK 字体附属包待定

## 发布到 NuGet

```powershell
# 打包（产出 Transtopdf.0.1.0-preview.1.nupkg / .snupkg）
dotnet pack src\Transtopdf\Transtopdf.csproj -c Release -o scripts\tmp\nupkg

# 发布（key 在 nuget.org → API keys 创建，Scope: Push new packages，Glob: Transtopdf*）
dotnet nuget push scripts\tmp\nupkg\Transtopdf.0.1.0-preview.1.nupkg -k $env:NUGET_API_KEY -s https://api.nuget.org/v3/index.json --skip-duplicate
dotnet nuget push scripts\tmp\nupkg\Transtopdf.0.1.0-preview.1.snupkg -k $env:NUGET_API_KEY -s https://api.nuget.org/v3/index.json --skip-duplicate
```

发布前把版本改为正式号（`src/Directory.Build.props` 的 `Version`）、提交并推送对应 commit（SourceLink 需要 GitHub 上可访问的 commit）。本地模拟第三方安装的验证步骤见 [`doc/09`](doc/09-快速开始与使用示例.md) 第 8 节。

## 目录结构

```
transtopdf/
├── README.md                  # 项目入口（本文件）
├── LICENSE                    # MIT 许可
├── PROGRESS.md                # 进度唯一源
├── doc/                       # 全部文档（doc/README.md 为索引）
├── tests/                     # 视觉基线（baselines/）与示例原始文件（samples/）
├── .ai/                       # AI 协作规则唯一源
├── scripts/                   # 辅助脚本（含 .ai 规则同步脚本）
└── src/                       # 全部代码与构建产物（运行时为单项目 src/Transtopdf）
```

## 示例与手动验证

`tests/samples/` 提供了一批原始示例文件（内容可控的合成样本），可直接用 Word / WPS / Excel / PowerPoint 打开（ODT/ODS/ODP 可用 WPS 文字/表格/演示或 LibreOffice 打开），或用仓库自带的命令行工具转成 PDF 对照检查：

| 目录 | 样本 | 覆盖点 |
|---|---|---|
| `docx/` | S1–S11（10 个） | 纯文字与字体、跨页表格与合并、图文混排与裁剪、多节纸张方向、页眉页脚与目录、文本框与浮动对象、脚注尾注、多栏排版、文字环绕与层序、文档网格行距 |
| `pptx/` | P1–P3 | 基础版式、主题与版式继承、表格与组合 |
| `xlsx/` | X1–X3 | 网格与样式、打印设置与数字格式、图片与条件格式 |
| `txt/` | T1 | UTF-8 中文、英文按词折行、制表符、换页符、自动分页 |
| `md/` | M1 + `figure.png` | 标题、行内样式、列表、引用、代码块、跨页表格、本地图片、分隔线 |
| `csv/` | C1（另附 `C1-GB18030编码样例.csv`） | 带引号字段、字段内逗号与换行、`""` 转义、空字段、超长 URL 折行、跨页重复表头；GB18030 样例用于验证编码探测 |
| `tsv/` | C2 | 制表符分列、引号为普通字符 |
| `odt/` | O1 | 标题大纲、段落/字符样式、列表、表格、超链接、内联 PNG 图片、页眉页脚与页码 |
| `ods/` | O2 | 列重复、表头底纹与边框、数值/百分比格式、跨页重复表头 |
| `odp/` | O3 | 母版背景、形状填充与边框、文本框、PNG 图片、超链接、两页幻灯片 |
| `image/` | 3 张（JPG + PNG，纵向/横向） | 单图转 PDF 与多图合并为一本 |

命令行工具 `src/Transtopdf.Samples`（不进 NuGet 主包；`convert` 单个文档按扩展名自动选择转换器，或把多张 JPG/PNG 按传入顺序合并为一本 PDF；`batch` 递归转换目录内所有支持的样本，各自生成同名 PDF）：

```bash
# 单个文档
dotnet run --project src/Transtopdf.Samples -c Release -- convert tests/samples/docx/S1-纯文字排版与字体.docx scripts/tmp/out/S1.pdf

# 多张图片合并为一本 PDF（仅 JPG/PNG，一张图一页）
dotnet run --project src/Transtopdf.Samples -c Release -- convert tests/samples/image/01-封面样例.jpg tests/samples/image/02-横向图表样例.png tests/samples/image/03-纵向文档样例.png scripts/tmp/out/图片合集.pdf

# 批量转换整个示例目录
dotnet run --project src/Transtopdf.Samples -c Release -- batch tests/samples scripts/tmp/out
```

说明：`batch` 会把每张图片各自单独转一份 PDF，多图合并请用 `convert` 多参数；输出请指向未纳入版本管理的目录（如 `scripts/tmp/`），不要把生成的 PDF 提交入库。

## 规则同步

改完 `.ai/` 后运行一次：

```bash
node scripts/link-ai-rules.mjs          # 同步到各 AI 工具
node scripts/link-ai-rules.mjs --check  # 检查是否漂移
```

Windows 可用 `scripts\link-ai-rules.bat`，Linux/Git Bash 可用 `sh scripts/link-ai-rules.sh`。

## 文档索引

详见 [`doc/README.md`](doc/README.md)。关键决策见 [`doc/01-总体方案与选型.md`](doc/01-总体方案与选型.md)，DOCX 设计见 [`doc/02-DOCX转换设计.md`](doc/02-DOCX转换设计.md)，纯文本设计见 [`doc/06-纯文本转换设计.md`](doc/06-纯文本转换设计.md)，图片设计见 [`doc/07-图片转换设计.md`](doc/07-图片转换设计.md)，Markdown 设计见 [`doc/08-Markdown转换设计.md`](doc/08-Markdown转换设计.md)，CSV/TSV 设计见 [`doc/10-CSV与TSV转换设计.md`](doc/10-CSV与TSV转换设计.md)，ODF 设计见 [`doc/11-ODF转换设计.md`](doc/11-ODF转换设计.md)，验收基线见 [`doc/03-验收样本与基线.md`](doc/03-验收样本与基线.md)，第三方接入示例见 [`doc/09-快速开始与使用示例.md`](doc/09-快速开始与使用示例.md)。

## 许可

项目代码采用 MIT（根目录 [`LICENSE`](LICENSE)）；所有运行时依赖均为 MIT / Apache-2.0，可随 NuGet 自由分发。禁止引入 AGPL、商业许可或限制通用 PDF 生成库分发的依赖（详见 `doc/01` 许可矩阵）。

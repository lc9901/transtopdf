# PROGRESS.md（进度唯一源）

## 阶段看板

| 阶段 | 状态 | 说明 |
|---|---|---|
| 阶段 0：规则与工程底座 | **已完成** | `.ai/` 规则、同步脚本、README、`doc/` 三份文档、`src/` 六项目骨架齐备；`SourceLink 8.0.0` 下 6 项目 `dotnet build -c Release` 全部成功（2 条无 Git 仓库警告属预期） |
| 阶段 1：DOCX → PDF 可用 | **进行中** | 1.1 字体裁剪写入器 + 1.2 OOXML 解析与布局引擎 + 1.3 图片嵌入（JPEG 透传、PNG //FlateDecode + /SMask、DrawingML 与 VML）已完成，18/18 测试通过；下一步 1.4 超链接/书签注释、真实样本视觉回归 |
| 阶段 2：PPTX → PDF | 未开始 | DOCX 达基线后启动 |
| 阶段 3：XLSX → PDF | 未开始 | DOCX 达基线后启动 |

## 下一步

1. 阶段 1.4：超链接与书签 PDF 注释（`/Annots` `/Subtype /Link` + 内部目标）、`mc:AlternateContent` 实测样本、S1–S6 真实样本视觉回归；图片 `a:srcRect` 裁剪与浮动定位（`wp:anchor` 当前降级为行内并记告警）。
2. 阶段 1.5：表格跨页拆分单元格内容、文本框递归、分栏、脚注尾注；CFF/OTF 子集化（当前仅 TrueType TTF/TTC，遇 CFF 明确报错）。
3. 图片可选格式（BMP/GIF/TIFF/WEBP）与 EMF/WMF：当前统一走 `ImageFallbackPolicy`，后续可接 SkiaSharp 解码附属包。
4. 中文字体来源按 D8：宿主系统字体 + `ConversionOptions.FontDirectories`；开源 CJK 附属包待定。

## 变更记录

- 2026-12-27：完成 `.ai/rules.md`（裁剪自 `pderreader_web/.ai`，剔除前端与旧项目专属规则，新增本项目红线、字体裁剪硬指标、许可红线、分层架构约束）。
- 2026-12-27：新增子规则 `.ai/modules/docx.md`、`.ai/modules/pdf-backend.md`。
- 2026-12-27：迁移并适配 `scripts/link-ai-rules.mjs` + `.bat` + `.sh`，新增 `scripts/README.md`；创建 `PROGRESS.md`、`.gitignore`。实测同步 8 个目标、`--check` 返回 0。
- 2026-12-27：新增根目录 `README.md`、`doc/README.md`、`doc/01-总体方案与选型.md`（D1–D12 决策表、SkiaSharp 实测、方案 A/C 对比、许可矩阵）、`doc/02-DOCX转换设计.md`（IR、布局、API 契约）、`doc/03-验收样本与基线.md`（S1–S6 样本、字体裁剪断言、视觉回归）。
- 2026-12-27：新增 `src/` 六项目骨架（`Directory.Build.props`、`Directory.Packages.props`、`Transtopdf.sln` 及 Core/Docx/Pdf/主包/Tests/Samples 的 `.csproj`），目标框架 `net8.0`，集中管理 7 个包版本；完成静态校验（sln 项目路径、csproj XML、包版本覆盖、规则 `--check` 全部通过）。
- 2026-12-27：用户执行 `dotnet restore` / `dotnet build -c Release`；`Microsoft.SourceLink.GitHub 11.0.101` 的 MSBuild 任务需 .NET 10 运行时，降级为 `8.0.0` 后 6 项目全部编译成功，同步修正 `doc/01` 版本记录。
- 2026-12-27：阶段 1.1 落地 `Core/DrawCommands.cs`、`Pdf/HarfBuzzNative.cs`、`Pdf/TrueTypeFont.cs`、`Pdf/PdfWriter.cs`、`Tests/PdfWriterTests.cs`；`Transtopdf.Pdf.csproj` 增加 `InternalsVisibleTo`。
- 2026-12-27：用户授权助手自行执行编译与测试；修正 `TrueTypeFont.cs` 两处编译错误（IReadOnlyDictionary 参数、ulong/int 比较），并修正 `RETAIN_GIDS` 断言语义（保留 GID 数值不变，numGlyphs 收缩至 maxGid+1，而非保持原 numGlyphs）。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 4/4 通过。
- 2026-12-27：初始化 Git 并提交 `47d8f43`（阶段 0 + 1.1，29 文件），配置 `.gitattributes` 与规则同步产物排除。
- 2026-12-27：阶段 1.2 落地 OOXML 解析与布局引擎：文本测量能力（HarfBuzzNative/TrueTypeFont）下沉到 `Transtopdf.Core`，新增 `ConversionOptions`/`FontResolver`；`Transtopdf.Docx` 新增 `Model.cs`、`DocxParser.cs`、`ContentParser.cs`、`StyleResolver.cs`、`NumberingFormatter.cs`、`LayoutEngine.cs`、`TableLayout.cs`；`Transtopdf` 新增 `DocxConverter` 门面；`Transtopdf.Tests` 新增 `DocxConverterTests`、`FontResolverTests`、`PdfiumHelper`。实测修复：OOXML 属性 `w:` 命名空间兼容、绘制指令合并（避免逐字 BT/ET 导致 PDFium 文本断行）、可变字形列表共享导致的清空、两遍布局编号计数器重置。`dotnet build -c Release` 成功，`dotnet test -c Release` 12/12 通过。
- 2026-12-27：阶段 1.3 落地图片嵌入：`Core/DrawCommands.cs` 新增 `DrawImageCommand`/`PdfImageSource`（JPEG/PNG 魔数与头校验、稳定 key）；`Pdf/PngImageReader.cs` 实现 PNG 全 5 种行过滤器还原与灰度/RGB/索引/RGBA + tRNS 拆分 → `/FlateDecode` + `/Predictor 15` + `/SMask`；`Pdf/PdfWriter.cs` 增加图像 XObject 透传 JPEG、每页 `/XObject` 资源与 `/ImN Do`；`Docx` 解析 `w:drawing`（`wp:inline`/`wp:anchor`）与 VML `w:pict`，按 part 的 rId 关系读取 `ImagePart`，EMU→pt 换算；`LayoutEngine` 支持行内图片宽度/高度缩放、分页与行高；新增 `ImageConversionTests`（6 项）。`dotnet build -c Release` 成功，`dotnet test -c Release` 18/18 通过。

## 待确认

- 中文字体来源：默认宿主系统字体（已按 D8 采用），是否额外提供开源 CJK 字体附属包（SIL OFL）待后续决定，不阻塞编码。
- 若 HarfBuzzSharp 15.0.0 在目标平台缺 native assets，需补对应 `HarfBuzzSharp.NativeAssets.*` 包（本机 win-x64 已实测通过）。

## 协作约定

- 本项目的编译与 `dotnet test` 由助手直接执行（2026-12-27 用户授权）。
- 每个阶段完成并验证通过后由助手提交本地 Git commit（不推远端）；规则同步产物与 `.workbuddy/` 不入库，新环境 clone 后运行 `scripts/link-ai-rules.bat` 重建。

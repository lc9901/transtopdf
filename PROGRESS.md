# PROGRESS.md（进度唯一源）

## 阶段看板

| 阶段 | 状态 | 说明 |
|---|---|---|
| 阶段 0：规则与工程底座 | **已完成** | `.ai/` 规则、同步脚本、README、`doc/` 三份文档、`src/` 六项目骨架齐备；`SourceLink 8.0.0` 下 6 项目 `dotnet build -c Release` 全部成功（2 条无 Git 仓库警告属预期） |
| 阶段 1：DOCX → PDF 可用 | **进行中** | 1.1 纯文本 + 字体裁剪 PDF 写入器闭环已通过编译与 4/4 测试（PDFiumCore 文本抽取 + 字体流体积断言）；下一步 1.2 OOXML 解析与布局 |
| 阶段 2：PPTX → PDF | 未开始 | DOCX 达基线后启动 |
| 阶段 3：XLSX → PDF | 未开始 | DOCX 达基线后启动 |

## 下一步

1. 进入 `src/Transtopdf.Docx` 的 OOXML 解析与布局引擎（阶段 1.2），按 `doc/02` 与 `.ai/modules/docx.md` 实施：先做样式解析、段落/字符格式化、页面与节、分页控制，再接入 `DrawCommand` 与 `PdfWriter`。
2. 中文字体来源按 D8：宿主系统字体 + `ConversionOptions.FontDirectories`；CFF/OTF 子集化留待后续里程碑（当前明确报错）。

## 变更记录

- 2026-12-27：完成 `.ai/rules.md`（裁剪自 `pderreader_web/.ai`，剔除前端与旧项目专属规则，新增本项目红线、字体裁剪硬指标、许可红线、分层架构约束）。
- 2026-12-27：新增子规则 `.ai/modules/docx.md`、`.ai/modules/pdf-backend.md`。
- 2026-12-27：迁移并适配 `scripts/link-ai-rules.mjs` + `.bat` + `.sh`，新增 `scripts/README.md`；创建 `PROGRESS.md`、`.gitignore`。实测同步 8 个目标、`--check` 返回 0。
- 2026-12-27：新增根目录 `README.md`、`doc/README.md`、`doc/01-总体方案与选型.md`（D1–D12 决策表、SkiaSharp 实测、方案 A/C 对比、许可矩阵）、`doc/02-DOCX转换设计.md`（IR、布局、API 契约）、`doc/03-验收样本与基线.md`（S1–S6 样本、字体裁剪断言、视觉回归）。
- 2026-12-27：新增 `src/` 六项目骨架（`Directory.Build.props`、`Directory.Packages.props`、`Transtopdf.sln` 及 Core/Docx/Pdf/主包/Tests/Samples 的 `.csproj`），目标框架 `net8.0`，集中管理 7 个包版本；完成静态校验（sln 项目路径、csproj XML、包版本覆盖、规则 `--check` 全部通过）。
- 2026-12-27：用户执行 `dotnet restore` / `dotnet build -c Release`；`Microsoft.SourceLink.GitHub 11.0.101` 的 MSBuild 任务需 .NET 10 运行时，降级为 `8.0.0` 后 6 项目全部编译成功，同步修正 `doc/01` 版本记录。
- 2026-12-27：阶段 1.1 落地 `Core/DrawCommands.cs`、`Pdf/HarfBuzzNative.cs`、`Pdf/TrueTypeFont.cs`、`Pdf/PdfWriter.cs`、`Tests/PdfWriterTests.cs`；`Transtopdf.Pdf.csproj` 增加 `InternalsVisibleTo`。
- 2026-12-27：用户授权助手自行执行编译与测试；修正 `TrueTypeFont.cs` 两处编译错误（IReadOnlyDictionary 参数、ulong/int 比较），并修正 `RETAIN_GIDS` 断言语义（保留 GID 数值不变，numGlyphs 收缩至 maxGid+1，而非保持原 numGlyphs）。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 4/4 通过。

## 待确认

- 中文字体来源：默认宿主系统字体（已按 D8 采用），是否额外提供开源 CJK 字体附属包（SIL OFL）待后续决定，不阻塞编码。
- 若 HarfBuzzSharp 15.0.0 在目标平台缺 native assets，需补对应 `HarfBuzzSharp.NativeAssets.*` 包（本机 win-x64 已实测通过）。

## 协作约定

- 本项目的编译与 `dotnet test` 由助手直接执行（2026-12-27 用户授权）。
- 每个阶段完成并验证通过后由助手提交本地 Git commit（不推远端）；规则同步产物与 `.workbuddy/` 不入库，新环境 clone 后运行 `scripts/link-ai-rules.bat` 重建。

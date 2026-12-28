# PROGRESS.md（进度唯一源）

## 阶段看板

| 阶段 | 状态 | 说明 |
|---|---|---|
| 阶段 0：规则与工程底座 | **已完成** | `.ai/` 规则、同步脚本、README、`doc/` 三份文档、`src/` 六项目骨架齐备；`SourceLink 8.0.0` 下 6 项目 `dotnet build -c Release` 全部成功（2 条无 Git 仓库警告属预期） |
| 阶段 1：DOCX → PDF 可用 | **进行中** | 1.1–1.9 已完成；1.9 完成 `w:docGrid` 行网格吸附（正文主流程 auto 行距行高向上取整为 `linePitch` 整数倍，`w:snapToGrid=0` 可关，`exact`/`atLeast`、含图/文本框行、表格单元格/页眉页脚/注区不吸附，字符网格告警）；新增 S11 视觉基线；95/95 测试通过；下一步 CFF/OTF 子集化、表格行拆分 |
| 阶段 2：PPTX → PDF | 未开始 | DOCX 达基线后启动 |
| 阶段 3：XLSX → PDF | 未开始 | DOCX 达基线后启动 |

## 下一步

1. CFF/OTF 子集化：`TrueTypeFont.Parse` 支持 CFF/`CFF ` 表轮廓与 CID 映射；`PdfWriter` 对 CFF 输出 `/FontFile3 /Subtype /CIDFontType0C`。
2. 表格行拆分：`TableLayout.LayoutTable` 在行高超过页面可用高度且未设 `cantSplit` 时按行内段落行切分续页。
3. 用真实 Word 样本替换 `VisualSamples` 的合成 S1–S11 并重新生成 `tests/baselines/` 基线（比对流程与阈值不变，基线更新需在变更记录注明样本来源）。
4. 图片可选格式（BMP/GIF/TIFF/WEBP）与 EMF/WMF：当前统一走 `ImageFallbackPolicy`，后续可接 SkiaSharp 解码附属包。
5. 中文字体来源按 D8：宿主系统字体 + `ConversionOptions.FontDirectories`；开源 CJK 附属包待定。
6. 脚注/尾注编号重启规则（`numRestart` ≠ `continuous`）当前仅记告警并按全文连续编号；尾注定位（`w:endnotePr` 的 `pos`）仍固定为文末单独成页。
7. 分栏补强：不等宽分栏（`w:col` 各自宽度）当前回落等宽并告警；分栏末页等高分栏（Word 的 balance）未实现，末页仍按「先填满第一栏」排布，待真实样本确认需求。
8. 文字环绕补强：`wrapTight`/`wrapThrough` 当前按外接矩形近似；表格单元格不参与页面避让区；仅从锚点所在行向下生效，锚点之前已排好的上文不回绕。
9. 文档网格补强：字符网格（`snapToChars` 与 `linesAndChars` 的 `charSpace`）仅读取并告警，未实现；逐行取整未做网格原点整体对齐（首行从段前间距后的自然位置起算，段前间距非 `linePitch` 整数倍时首行可能偏离网格线）。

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
- 2026-12-27：阶段 1.4 落地：①超链接与书签注释：Core 新增 `PdfLinkAnnotation`/`PdfDestination`/`LinkUriPolicy`（http/https/mailto 白名单）；`Model` 新增 `HyperlinkNode`/`BookmarkNode`；解析层引入 `ParseContext` 统一解析各 part 的图片与超链接关系，`w:hyperlink` 外部 `r:id`/内部 `w:anchor` 与 `w:bookmarkStart` 产出 IR；布局按行合并链接矩形并在全部页面排完后解析书签落点（页索引 + 行顶 PDF y），生成每页注释；写入器为页面预留对象号后输出 `/Annots /Subtype /Link`（外部 `/A /URI`，内部 `/Dest [page /XYZ x y null]`）并二次校验协议；②`a:srcRect` 与 VML crop 裁剪：`ImageCrop` + 写入器裁剪路径 `re W n`；③新增 `LinkAnnotationTests`（5 项）、`AlternateContentTests`（2 项）、`ImageCropTests`（3 项）、`VisualRegressionTests`（S1–S5 150 DPI 像素基线 + S6 长文档，6 项）；S6 实测 109 页 / PDF 131,695 B / 抽取 172,284 字符；S1 字体流压缩 25,310 B（解压 256,976 B，原 `simhei.ttf` 9,745,792 B）；基线页图入库 `tests/baselines/`。`dotnet build -c Release` 6 项目成功（2 条无远程 SourceLink 警告），`dotnet test -c Release` 42/42 通过。同步更新 `doc/01`（D13/D14）、`doc/02`、`doc/03`。

- 2026-12-27：阶段 1.5 落地文本框与浮动定位：①`Model` 新增 `AnchorPosition`/`TextBoxNode`，`ImageNode` 增加 `Anchor`；`ContentParser` 解析 DrawingML `wps:txbx` 与 VML `v:textbox`（尺寸、`bodyPr`/`inset` 内边距、`spPr`/`fillcolor`/`stroked` 填充描边、VML `mso-position-*-relative` 锚点），`wp:anchor` 读取 `positionH`/`positionV` 的 `relativeFrom`、`posOffset` 与 `align`；②修复 VML `style` 带单位长度（如 `72pt`）此前解析失败回落默认尺寸的问题；③`LayoutEngine` 浮动对象不占正文流宽度与行高，按页面/页边距/栏/字符/段落基准换算绝对坐标；文本框按内边距递归调用 `LayoutParagraph`/`LayoutTable`（不分页，超出边界截断并告警），内联文本框作为行内原子对象参与换行与行高；④新增 `TextBoxTests`（4 项）、`FloatingObjectTests`（2 项）、`RawDocx` 最小包构造器与 S7 视觉样本基线 `tests/baselines/S7-p1.png`；S7 实测 1 页 / PDF 20,957 B / 字体流压缩 16,700 B（解压 231,420 B）。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 51/51 通过。同步更新 `doc/02`、`doc/03`、`README.md`。
- 2026-12-27：阶段 1.6 落地脚注与尾注：①`Model` 新增 `NoteSettings`/`NoteModel`/`NoteReferenceNode`/`NoteMarkerNode` 与 `RunProperties.Superscript`，`StyleResolver.ResolvedRun` 同步；`DocxParser` 读取 `footnotes.xml`/`endnotes.xml`/`settings.xml`（`numFmt`/`numStart`/`numRestart`），`ContentParser` 解析 `w:footnoteReference`/`w:endnoteReference` 与注内 `w:footnoteRef`/`w:endnoteRef`；新增 `NoteFormatter` 覆盖 decimal/decimalZero/lowerRoman/upperRoman/lowerLetter/upperLetter/chineseCounting/none。②布局文档序预扫描分配连续编号，上标按 65% 字号 + 抬高基线排版；脚注登记到所在页并测量脚注区高度，`LayoutParagraph`/`LayoutTable` 在分页判断中扣减预留高度，页底绘制短分隔线并按引用顺序堆叠注文；尾注在文末另起新页，补页眉页脚。③修复尾注被误登记进页底脚注区导致重复渲染的问题。④新增 `FootnoteTests`（9 项）、扩展 `RawDocx` 支持注部件与 settings、新增 S8 视觉样本与 `S8-p1/p2.png` 基线（2 页：正文+页底脚注区 / 尾注页）。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 61/61 通过；`link-ai-rules.mjs --check` 退出码 0。
- 2026-12-27：**视觉基线更新（D14）**：S2-p1/p2 因修复「表格单元格末行文字被严格 `>` 浮点边界误截断」（分页判断增加 0.01pt 容差）而重生成，属改进而非退化；S8-p1/p2 为新增样本基线。逐张人工核对过 S8 两页：第一页仅含两条脚注、第二页仅含尾注。其余样本基线内容未变（`git status` 仅显示 S2 两页与 S8 两页）。
- 2026-12-27：真实文档实测修复行距 bug：WPS 导出的 `数字图书馆演示脚本.docx` 使用 `w:spacing w:line="285" w:lineRule="atLeast"`，解析层存为磅值 14.25 但布局层按倍数使用（10pt×1.2×14.25≈171pt），65 段被排成 22 页。新增 `LineSpacingAtLeast` 标记（`Model`/`StyleResolver`/`DocxParser`），布局改为：自动行距用倍数，`exact` 固定磅值，`atLeast` 取 `max(自然行高, 磅值)`；新增 2 项回归测试（atLeast 40 行 1 页内、exact 30pt 40 行跨页）。同一文档重转后为 2 页，44/44 测试通过。
- 2026-12-28：阶段 1.7 落地分栏：①`SectionModel` 新增 `ColumnCount`/`ColumnSpacing`/`ColumnSeparator`/`EqualColumns`/`ExplicitColumnWidths`，`DocxParser.ApplyColumns` 解析 `w:sectPr/w:cols`（`num`/`space`/`equalWidth`/`sep` 与 `w:col@w`，栏数上限 45）；`BreakNode` 增 `ColumnBreak`，`ContentParser` 识别 `w:br type="column"`。②`LayoutEngine` 新增 `_columns`/`_columnIndex`、`CurrentColumn`、`ComputeColumns`（等宽均分、栏宽下限 36pt、超出自动减栏并告警）、`AdvanceFlow`（溢出先换同页下一栏、末栏排满才新建页面回到首栏）、`ForceNewPage`；`BuildPages`/`LayoutParagraph`/`LayoutTable` 按当前栏排布，表格行溢出先换栏并在新栏重复表头；`DrawColumnSeparators` 按 `w:sep` 每页在栏间距中线画贯通正文区高度的竖线；`ResolveAnchorPosition` 的 `column` 基准指向所在栏；页眉页脚与尾注页固定满宽，并在渲染前后保存/恢复列几何与页号列表（顺带修复页眉溢出时 `_pageSectionIndex`/`_pageNumbers` 未还原的隐患）。③修正分隔符生效条件：独占一段的分页符与段尾分页符此前因 `li + 1 < lines.Count` 被判为无效而被忽略，现带分隔符的行尾必然换页/换栏且不再叠加段后间距；`keepLines` 仅在非栏顶时换栏，避免段落高于整栏时产生空白栏。④新增 `ColumnLayoutTests`（9 项）、S9 视觉样本与 `tests/baselines/S9-p1.png`、`S9-p2.png`（2 页 / 21,282 B / 字体流压缩 16,263 B、解压 230,160 B），其余基线未变。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 71/71 通过；`link-ai-rules.mjs --check` 退出码 0。
- 2026-12-28：阶段 1.8 落地文字环绕与层序：①`AnchorPosition` 增 `WrapMode`（none/square/tight/through/topAndBottom）/`WrapDistanceLeft/Top/Right/Bottom`/`BehindDoc`/`RelativeHeight`；`ContentParser.ParseAnchor` 解析 `wp:wrapNone`/`wrapSquare`/`wrapTight`/`wrapThrough`/`wrapTopAndBottom` 与 `wp:anchor@dist*`/`behindDoc`/`relativeHeight`（`wrapSquare@dist*` 优先），VML `v:shape` 解析 `mso-wrap-style`/`mso-wrap-distance-*`/`z-index`（负值视为 behindDoc）。②`LayoutEngine.SplitLines` 的整段切分重构为增量 `ParagraphLineBreaker`（`Next(availableWidth)` 逐行切分，断行/制表位/图片缩放/分隔符规则不变，`SplitLines` 作为其固定宽度包装供测量复用），`LayoutParagraph` 改为逐行取行并按需重算行区间；新增 `WrapZone`/`WrapBand`/`PendingFloat`、`ResolveWrapBand`（扣除与当前纵向带相交的避让矩形后取最宽空档，空档 < 24pt 或上下型阻挡带则把行下推到阻挡物下边界）、`RegisterWrapZone`、`WarnOnce`（`tight`/`through` 按矩形近似告警一次）；`WrapActive` 受 `_suppressWrap`（文本框、页眉页脚）与 `_renderingNotes`（注区）抑制。③`DrawLine` 浮动对象改为 `QueueAnchoredPiece` 定位并登记避让区与 `PendingFloat`，`FlushFloatingObjects` 在整页排版结束后绘制：`behindDoc` 合并到指令流最前（文字下方），其余按 `relativeHeight` 升序、同层按文档顺序追加在正文之后；`PageBuilder.Commands` 改为可替换，新增 `WrapZones`/`Floats`。④新增 `WrapAndLayerTests`（9 项：右侧/左侧四周型、上下型、tight 近似告警、VML 环绕、behindDoc 层序、relativeHeight 层序、多栏内避让仅作用于所在栏、整栏遮挡下推后分页不重叠）、S10 视觉样本与 `tests/baselines/S10-p1.png`（1 页 / 30,862 B / 字体流压缩 25,037 B、解压 244,572 B），其余基线未变。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 81/81 通过；`link-ai-rules.mjs --check` 退出码 0。
- 2026-12-28：阶段 1.9 落地 `w:docGrid` 行网格吸附：①`SectionModel` 增 `DocGridType`/`DocGridLinePitch`/`DocGridCharSpace` 与 `HasLineGrid`（仅 `type=lines/linesAndChars` 且 `linePitch>0` 启用，`default`/缺省无网格、`snapToChars` 仅字符网格），`DocxParser.ApplySection` 解析 `sectPr/docGrid`；`ParagraphProperties` 增可空 `SnapToGrid`（`w:pPr/w:snapToGrid`，`val=0/false/off` 为关），`StyleResolver` 沿样式链继承、`ResolvedParagraph.SnapToGrid` 缺省 true。②`LayoutEngine` 新增 `DocGridActive`（仅正文主流程 `allowPageBreak=true` 且非 `_suppressWrap`/`_renderingNotes`、节启用行网格、段落未关闭吸附）、`SnapAutoLineHeight`（向上取整为 `linePitch` 整数倍，自然行高 ≤ 一格取一格；含图片/文本框的行保持自然高度）、`ResolveLineHeight`/`EstimateLineHeight`（统一 exact/atLeast/auto 与网格规则，供 `LayoutParagraph` 逐行、`KeepLines` 整段估算与环绕纵向带估算共用）；`ReportDocGridLimitations` 对 `snapToChars` 与 `charSpace>0` 记告警。表格单元格、文本框、页眉页脚与注区不吸附（与各自高度测量保持一致）。③新增 `DocGridTests`（13 项：21pt/15.6pt 吸附、18pt 字号跨两格 42pt、`exact`/`atLeast` 不吸附、`snapToGrid=0` 紧凑并恢复、无网格/`default`/缺 `type`/`snapToChars` 不吸附、`linesAndChars` 吸附并告警、行内文本框行不吸附、表格单元格行高与行内文字仅随表格整体移动 6pt、模型字段解析）与 S11 视觉样本（`tests/baselines/S11-p1.png`，1 页 / 27,020 B / 字体流压缩 21,676 B、解压 251,264 B），其余基线未变。`dotnet build -c Release` 6 项目成功，`dotnet test -c Release` 95/95 通过；`link-ai-rules.mjs --check` 退出码 0。

## 待确认

- 中文字体来源：默认宿主系统字体（已按 D8 采用），是否额外提供开源 CJK 字体附属包（SIL OFL）待后续决定，不阻塞编码。
- 若 HarfBuzzSharp 15.0.0 在目标平台缺 native assets，需补对应 `HarfBuzzSharp.NativeAssets.*` 包（本机 win-x64 已实测通过）。
- S1–S11 当前为合成样本（`VisualSamples`，其中 S7/S8/S9/S10/S11 借 `RawDocx` 拼装原始 XML），是否有可提供的真实 Word 样本文档用于替换并重生成视觉基线（D14，不阻塞当前测试）。
- 文字环绕当前按矩形避让（`tight`/`through` 近似为 `square` 并告警一次），且避让区从锚点所在行起向下生效、表格单元格不参与避让；若真实文档强依赖不规则轮廓环绕，再按样本评估。
- 分栏当前仅支持等宽：`w:equalWidth="0"` 且各栏宽度不等时回落等宽并告警；分栏末页等高分栏（balance）未实现。是否有真实文档依赖这两项，待样本确认后再排期。
- 文档网格当前仅做逐行向上取整：字符网格（`snapToChars`/`charSpace`）未实现仅告警；未做网格原点整体对齐（首行从段前间距后的自然位置起算）。若真实中文 Word 文档出现「首行偏离网格线」或字符网格需求，再按样本评估是否按 `topMargin + k × linePitch` 吸附基线。

## 协作约定

- 本项目的编译与 `dotnet test` 由助手直接执行（2026-12-27 用户授权）。
- 每个阶段完成并验证通过后由助手提交本地 Git commit（不推远端）；规则同步产物与 `.workbuddy/` 不入库，新环境 clone 后运行 `scripts/link-ai-rules.bat` 重建。

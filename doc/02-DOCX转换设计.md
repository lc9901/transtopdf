# 02 · DOCX 转换设计

本文档定义 DOCX → PDF 的分层、数据模型、关键算法边界与公开 API 契约。OOXML 元素映射与硬事实见 `.ai/modules/docx.md`，PDF 输出与字体裁剪细节见 `.ai/modules/pdf-backend.md`。

---

## 1. 流水线总览

```
docx (ZIP/OOXML)
  └─ OpenXmlParser（Transtopdf.Docx）
       └─ DocumentModel（Transtopdf.Core，IR）
            └─ LayoutEngine（Transtopdf.Docx / Core）
                 ├─ 样式解析与单位换算
                 ├─ 分页、换行、表格、页眉页脚
                 ├─ HarfBuzzSharp 整形与字宽测量
                 └─ 输出 DrawCommand 列表 + 每字体 GlyphId 集合
                      └─ FontSubsetter（Transtopdf.Pdf）
                           └─ PdfWriter（Transtopdf.Pdf，IPdfWriter）
                                └─ PDF 字节流
```

约束：解析层不调用 PDF API、不做几何测量；布局层是唯一几何来源；写入层不认识 OOXML。

## 2. 文档 IR 草案（`Transtopdf.Core`）

| 类型 | 职责 |
|---|---|
| `DocumentModel` | 文档根，含节列表、样式表、编号定义、元数据、脚注/尾注容器 |
| `SectionModel` | 页面尺寸、方向、页边距、装订线、分栏、文档网格（`w:docGrid`）、页码起始、页眉页脚引用 |
| `BlockNode`（抽象） | 块级节点基类：`ParagraphNode` / `TableNode` / `SdtNode` |
| `ParagraphNode` | 段落属性 + `InlineNode` 序列 |
| `InlineNode`（抽象） | `RunNode` / `TabNode` / `BreakNode` / `HyperlinkNode` / `ImageNode` / `TextBoxNode` / `FieldNode` / `BookmarkNode` / `NoteReferenceNode` / `NoteMarkerNode` |
| `AnchorPosition` / `TextBoxNode` | `wp:anchor` 的 `positionH`/`positionV` 相对基准、偏移与对齐；文本框尺寸、内边距、填充描边与递归块级内容流 |
| `RunNode` | 文本与字符样式（字体族、字号、粗斜体、下划线、颜色、字距、缩放） |
| `TableNode` / `TableRow` / `TableCell` | 列宽、合并跨度、边框、底纹、内边距、单元格垂直对齐（`w:vAlign`）、跨页重复表头、行不拆页 |
| `StyleResolver` | 按 `basedOn` 链解析默认样式 → 段落样式 → 字符样式 → 直接格式 |
| `DrawCommand`（抽象） | 写入层唯一输入：`DrawText` / `DrawImage` / `DrawRect` / `DrawLine` / `DrawPath` / `AnnotateLink` |
| `PdfLinkAnnotation` / `PdfDestination` | 每页链接注释：页面坐标系矩形 + 外部 URI 或内部目标（页索引、X、Y），由写入器输出 `/Annots` |
| `ImageCrop` | 图像四边裁剪比例（`a:srcRect` 千分比 / VML crop 属性换算），供写入器生成裁剪路径 |
| `ConversionOptions` | 公开选项：字体目录、DPI、安全上限、图片降级策略、修订处理策略、取消令牌 |

IR 类型全部为 `internal`，不暴露到公开 API。

## 3. 样式与单位

- 单位统一换算为 **PDF point**（1 pt = 1/72 in）：twip ÷ 20，EMU ÷ 12700。
- 坐标系统一为 PDF 原始坐标系：原点在页面左下角，Y 轴向上。
- 样式优先级：默认样式 → `basedOn` 链 → 段落样式 → 直接 `pPr` → 字符样式 → 直接 `rPr`。
- 字体解析：`FontResolver` 将家族名规范化（去引号、去 `(...)` 后缀、去空格）后匹配内置已知字体表（含常规/粗体/斜体/粗斜体四个变体文件）或字体目录内同名文件；TTC 按 PostScript 名称精确匹配 face。`w:rFonts` 的西文槽（`ascii`/`hAnsi` 及 `asciiTheme`/`hAnsiTheme`）与东亚槽（`eastAsia`/`eastAsiaTheme`）分离保存，主题引用经 `word/theme/theme1.xml` 的 `a:fontScheme`（`majorFont`/`minorFont` 的 `latin`/`ea`，`ea` 为空时按 `script="Hans"` → Hant → Jpan → Hang 取东亚字体）解析；`docDefaults` 未声明字体时以主题次字体补齐。布局按字符脚本分派字体（东亚字符用东亚槽、拉丁字符用西文槽）：任一脚本字体缺少中文字形时，由 `FontResolver.ResolveForScript` 按 `ConversionOptions.DefaultFontFamily` → `FontFallbacks` → `SimHei`/`Microsoft YaHei`/`SimSun` 回退，避免中文落到 `.notdef`。`w:b w:val="0"`/`w:i w:val="0"` 显式取消样式继承的粗体/斜体。斜体：`FontResolver` 按字体样式位（`head.macStyle` bit1 / `OS/2.fsSelection` bit0）判断选中的文件是否自带斜体字形；字体自带斜体（如 `Arial` → `ariali.ttf`）直接使用，`SimHei`/`SimSun`/微软雅黑等无斜体变体的字体回落到常规文件时 `FontSource.SyntheticItalic = true`，写入器按合成斜体（PDF 文本矩阵斜切 tan 12°）模拟 Word/WPS 的仿斜体。布局合并相邻文本指令时比较 `Italic`，保证同一行内直体与斜体不被合并为一条指令。粗体：`FontResolver.HasBoldGlyphs` 判断选中文件是否自带粗体字形（`TrueTypeFont.IsBold` 或 PostScript 名含 Bold/Heavy/Black）；自带粗体变体（`msyhbd.ttc`、`arialbd.ttf`、`Dengb.ttf` 等）直接用变体文件，`SimHei`/`SimSun`/微软雅黑常规等无粗体变体的字体置 `FontSource.SyntheticBold = true`，写入器用 `q`/`Q` 包裹该文本块并写 `RG` 描边色、`w` 线宽（字号 × 0.04）与 `2 Tr`（填充+描边）模拟粗体；`DrawLine` 合并相邻 run 时比较 `Bold`，避免粗体被并入常规片段而丢失。段落边框：`w:pPr/w:pBdr` 的 `top/bottom/left/right` 解析为 `ParagraphBorder(Present, Color, Width, Space)`（`sz` ÷ 8 得 pt、`space` 夹在 0..31、`val=none/nil` 为无边框），沿默认样式 → 段落样式 → 直接 `pPr` 合并；布局层在段落首行上方与末行下方画横线（跨页时左右竖线不连画），横线范围取版心左右缩进后的宽度。符号字符：`w:sym`（`w:font` + 十六进制 `w:char`）生成 `SymbolNode`，`FontResolver.ResolveSymbol` 先尝试本机符号字体（Wingdings/Wingdings 2/Webdings/Symbol）直接用原 PUA 码位，字体缺失时按内置映射表把 `F000–F0FF` 转为 Unicode 等价字符（如 Wingdings 2 的 `F0A3`→⬜、`F052`→☑）再选带该字形的系统符号字体（Segoe UI Symbol、MS Gothic 等），无映射则告警跳过。段距：`w:spacing@before`/`@after` 解析时置 `SpaceBeforeSet`/`SpaceAfterSet`，值为 0 的显式段距必须覆盖样式链继承的段前/段后距（零段距压在文首/文末与邻段之间）。

## 4. 布局引擎职责

| 领域 | 规则 |
|---|---|
| 段落测量 | 用 HarfBuzzSharp 整形得到 glyph ID 与 advance 宽度，按行宽换行；处理 `w:tabs`、制表位与前导点 |
| 分页约束 | `w:br type="page"`、`pageBreakBefore`、`keepNext`、`keepLines`、`cantSplit` 为硬约束；布尔开关注释：OOXML `ST_OnOff` 省略 `w:val` 为真、`w:val` 为 `0`/`false`/`off` 为假（统一 `DocxParser.ReadOnOff`），`keepNext`/`keepLines`/`pageBreakBefore` 带三态 `*Set` 使直接格式 `w:val="0"` 能取消样式继承；`tblHeader`/`cantSplit`/`titlePg`/`evenAndOddHeaders` 同理 |
| 表格 | 先按 `tblGrid` / `tblW` 定列宽，再逐行测量；`w:tcPr/w:vAlign` 支持 top（缺省）/center/bottom：内容在行高内垂直定位，`vMerge` restart 格按合并区总高定位（超过当前页可用高度时截断，跨页合并区居中未实现）；`tblHeader` 跨页重复；`vMerge` 跨页继承；行高与单元格内边距参与分页；未设 `cantSplit` 且非 `trHeight hRule="exact"` 的行超高时按行内段落行跨页/跨栏拆分（1.11）：各单元格独立按剩余高度贪心装入完整行，片段高度取各格最大者，续页重复表头，分页/分栏处不画片段的下边框与续段的上边框，左右边框与底纹延续，末段补齐行最小高度；嵌套表格作为不可分整体随片段移动 |
| 页眉页脚 | 按节解析 `headerReference` / `footerReference`，支持 `titlePg` 首页不同与奇偶页不同；页码域 `PAGE` / `NUMPAGES` 在布局时求值 |
| 图片 | `wp:extent` EMU 转 pt 作为目标矩形（超宽/超高按比例缩放并参与分页）；`a:srcRect` 裁剪已实现（四边按比例放大完整图像并用 `re W n` 裁剪路径限定目标矩形），VML `cropleft` 等属性同样支持；`wp:anchor` 按 `positionH`/`positionV` 绝对定位并脱离正文流（支持 page/margin/column 及 character/paragraph/line 基准、`posOffset` 与 `align`）；VML `w:pict` + `v:imagedata` 按 `style` 宽高（支持带单位长度）解析；`mc:AlternateContent` 只取 `mc:Choice` 优先的一份 |
| 浮动对象与文字环绕 | `wp:anchor` 浮动图片与文本框不占用正文流宽度与行高，按锚点换算为距页面左上角的绝对坐标；环绕方式读取 `wp:wrapNone`/`wrapSquare`/`wrapTopAndBottom`（`wp:wrapTight`/`wrapThrough` 按外接矩形近似并告警一次）与 VML `mso-wrap-style`，四侧间距取 `wp:anchor@dist*`（`wrapSquare@dist*` 优先）或 VML `mso-wrap-distance-*`。布局时浮动对象在 `DrawLine` 处计算最终位置，并在所在页登记避让区（`square` 为矩形、`topAndBottom` 为整栏宽阻挡带，均按间距外扩）；段落逐行切分时按当前纵向带扣除遮挡矩形后取最宽空档作为行区间，空档窄于 24pt 或遇到上下型阻挡带时把行下推到阻挡物下边界之后（必要时自然触发换栏/换页）。`behindDoc="1"` 不参与避让；`tight`/`through` 的精确轮廓、表格单元格避让、锚点之前的上文回绕暂未实现。全部页面排版结束后统一绘制浮动对象并按层序合并指令：`behindDoc` 合并到页面指令最前（文字之下），其余按 `relativeHeight` 升序追加在正文之后（值大者在上、同层按文档顺序），因此文本框内的脚注引用也能先被脚注区收集 |
| 超链接与书签 | `w:hyperlink` 的 `r:id` 解析为外部地址（仅 http/https/mailto 通过白名单）、`w:anchor` 解析为内部书签；`w:bookmarkStart` 在布局时记录所在页索引与行顶 PDF y；同一链接按行合并矩形，全部页面排完后生成 `PdfLinkAnnotation`，缺失书签目标记告警并跳过 |
| 文本框 | `wps:txbx` + `w:txbxContent`（DrawingML）与 `v:textbox` + `w:txbxContent`（VML）都解析为 `TextBoxNode`，由布局引擎递归排版内部块级流（段落、表格、嵌套文本框）；内联文本框占用行宽与行高，浮动文本框按锚点绝对定位；填充/描边画矩形，`bodyPr`/`inset` 内边距生效，超出下边界截断并记告警 |
| 脚注/尾注 | `footnotes.xml`/`endnotes.xml` 按 `w:id` 建注字典，`settings.xml` 的 `footnotePr`/`endnotePr` 读取 `numFmt`/`numStart`/`numRestart`；`w:footnoteReference`/`w:endnoteReference` 产出 `NoteReferenceNode`，布局前文档序预扫描分配连续编号并渲染为上标（65% 字号、基线抬高），注内 `w:footnoteRef`/`w:endnoteRef` 由 `NoteMarkerNode` 输出同编号上标；脚注登记到所在页，脚注区高度参与正文与表格行的分页扣减，页底画短分隔线并按引用顺序堆叠注文；尾注在文末另起新页并补页眉页脚；`separator`/`continuationSeparator` 特殊注不渲染 |
| 分栏 | `w:cols` 读取栏数（`num`）、栏间距（`space`，默认 36pt）、`sep` 竖向分隔线与 `w:col` 显式栏宽；布局层按 `(内容宽 - 间距 × (n-1)) / n` 均分栏宽（栏宽下限 36pt，超出按有效栏数自动减少并告警）；块级流从上到下填满一栏后切到同页下一栏，末栏排满才新建页面回到首栏；表格行溢出同样先换栏并在新栏重复表头；`w:br type="column"` 分栏符（独占段落或段内均可）强制切栏；`w:sep` 在栏间距中线画贯通正文高度的竖线；浮动对象 `relativeFrom="column"` 指向所在栏；页眉页脚与文末尾注页固定按整页满宽排布；不等宽声明暂按等宽排布并告警 |
| 文档网格 | `w:sectPr/w:docGrid` 读取 `type`（default/lines/linesAndChars/snapToChars）、`linePitch`（twips→pt，行网格间距）与 `charSpace`；仅 `type` 为 `lines`/`linesAndChars` 且 `linePitch>0` 时启用行网格（`default`/缺省为无网格，`snapToChars` 仅字符网格）；段落 `w:snapToGrid`（缺省 true，可经样式链继承）关闭时跳过吸附。网格下 `auto` 行距的单倍自然行高 = **行内主导文字片段实际字号 × 该字体自然行高比例**（`FontResolver.GetLineHeightRatio`：`(hhea ascender − descender + lineGap) / unitsPerEm`，宋体/黑体/仿宋/楷体 1.141、微软雅黑 1.320、等线 1.042、华文仿宋 1.301，缺失时按请求家族名查 `KnownFamilyLineRatios`），向上吸附为 `linePitch` 的整数倍；空段落/无文字行不乘字体比例，按 `line.Height`（段落默认字号 × 1.2）× 倍数回落；多倍行距取 `max(倍数 × linePitch, 吸附后的单倍行高)`。`exact` 固定磅值、`atLeast` 向上吸附、含图片的行按「图片高 + 字体降部」吸附、内联文本框行保持自然行高。正文表格单元格与正文同一规则（用实际 run 字号，不能用段落默认字号），文本框、页眉页脚与注区内部不吸附。`snapToChars` 与 `charSpace>0` 暂未实现并告警 |
| 字形收集 | 每次 `DrawText` 把实际 glyph ID 累加到对应 `(fontFace, style)` 的集合中，供写入器统一子集化 |

## 5. 阶段 1 对象范围

**必做**：段落与字符样式、样式继承、编号列表、表格（合并/边框底纹/跨页表头/行不拆页）、节与页面、页眉页脚与页码、分页控制、超链接与书签、内嵌 JPEG/PNG 图片、域缓存与目录缓存、`mc:AlternateContent` 去重。

**已实现（1.3–1.4 范围）**：
- JPEG 原字节透传为 `/DCTDecode` Image XObject（1/3/4 通道分别 `/DeviceGray`/`/DeviceRGB`/`/DeviceCMYK`）。
- PNG 解析 IHDR/PLTE/tRNS/IDAT，还原全部 5 种行过滤器后重建 None 行，按 `/FlateDecode` + `/Predictor 15` 写入；RGBA/Gray+Alpha 及 `tRNS` 透明色拆出 `/SMask` 灰度蒙版；索引色写 `/Indexed` 调色板。仅支持 8-bit 非交错 PNG。
- 同一 `PdfImageSource` 按字节 SHA256 key 去重，多页复用同一 XObject。
- BMP/GIF/TIFF/WEBP/EMF/WMF 以及 16-bit/交错 PNG：`PdfImageSource.TryCreate` 返回 null，按 `ConversionOptions.ImageFallback` 走占位框 / 跳过 / 抛 `ConversionException`。
- 超链接与书签：外部链接写 `/A << /S /URI /URI (...) >>`，协议白名单 http/https/mailto（解析层与写入层双重校验，非法协议只保留文字）；内部链接写 `/Dest [page 0 R /XYZ x y null]`，同名书签以首次出现为准；跨行超链接按行拆成多个矩形；PDF 页面字典增加 `/Annots`。
- `a:srcRect` 与 VML `cropleft/croptop/cropright/cropbottom` 裁剪：不改源图字节，内容流中放大完整图像并以目标矩形裁剪（`q x y w h re W n ... Q`）。
- `mc:AlternateContent` 取 `mc:Choice` 优先：run 级（DrawingML vs VML）与段落级均有专项测试，Fallback 不重复渲染文字与图片。
- 视觉回归：S1–S5、S7–S11 在 `tests/baselines/` 保存 150 DPI 基线 PNG 并逐页像素比对；S6 为 109 页长文档稳定性与全页光栅化用例。
- 文本框与浮动对象（1.5）：DrawingML `wps:txbx` 与 VML `v:textbox` 递归布局内部段落/表格；`wp:anchor` 浮动文本框与浮动图片按页面/页边距/栏/字符/段落基准绝对定位，不占正文流；内联文本框按行内原子对象参与换行与行高；VML 长度单位（`72pt` 等）修正为正确换算；S7 为文本框与浮动对象视觉回归样本。
- 脚注与尾注（1.6）：编号格式由 `NoteFormatter` 覆盖 decimal/decimalZero/lowerRoman/upperRoman/lowerLetter/upperLetter/chineseCounting/none；`numStart` 起始值生效，`numRestart` ≠ continuous 时记告警并按全文连续编号；页底脚注区按多条注累计高度预留，尾注另起一页；S8 为脚注尾注视觉回归样本。顺带修复表格单元格末行因严格浮点边界比较被误截断（分页判断加 0.01pt 容差）。
- 分栏（1.7）：`SectionModel` 增 `ColumnCount`/`ColumnSpacing`/`ColumnSeparator`/`EqualColumns`/`ExplicitColumnWidths`，解析 `w:sectPr/w:cols`；`LayoutEngine` 用 `_columns`/`_columnIndex` 跟踪当前栏几何，`AdvanceFlow` 在溢出时先换同页下一栏、末栏排满再新建页面回到首栏，`ForceNewPage` 处理硬分页；段落、表格、浮动对象按当前栏排布，`w:sep` 每页画栏目竖线；`w:br type="column"` 新增 `BreakNode.ColumnBreak` 分支；同时修复「独占一段的分页符/段尾分页符不生效」的问题（带分隔符的行尾现在必然换页/换栏，段后间距不再叠加）。S9 为两栏 + 竖向分隔线 + 分栏符视觉回归样本。
- 文字环绕与层序（1.8）：`AnchorPosition` 增 `WrapMode`/`WrapDistance*`/`BehindDoc`/`RelativeHeight`，`ContentParser.ParseAnchor` 解析 `wp:wrapNone`/`wrapSquare`/`wrapTight`/`wrapThrough`/`wrapTopAndBottom`、`wp:anchor@dist*`/`behindDoc`/`relativeHeight`，VML 解析 `mso-wrap-style`/`mso-wrap-distance-*`/`z-index`；`LayoutEngine.SplitLines` 的整段切分改为增量 `ParagraphLineBreaker`（`Next(availableWidth)` 逐行切分，规则与原实现一致），`LayoutParagraph` 每行先经 `ResolveWrapBand` 按已登记的页面避让区求可用水平区间（取最宽空档，整栏宽遮挡则下推行），被推至页底外时自然触发换栏/换页；`DrawLine` 将浮动对象改为 `QueueAnchoredPiece` 登记 `PendingFloat` 与 `WrapZone`，`FlushFloatingObjects` 在页面排完后按 `behindDoc` 置底、其余按 `relativeHeight` 升序合入指令流；文本框/页眉页脚/注区通过 `_suppressWrap` 与 `_renderingNotes` 屏蔽避让。S10 为文字环绕与层序视觉回归样本。
- 文档网格（1.9）：`SectionModel` 增 `DocGridType`/`DocGridLinePitch`/`DocGridCharSpace` 与计算属性 `HasLineGrid`，`DocxParser.ApplySection` 解析 `w:sectPr/w:docGrid`；`ParagraphProperties` 增可空 `bool? SnapToGrid`（`w:pPr/w:snapToGrid`，`val=0/false/off` 为关闭），`StyleResolver.MergeParagraph` 沿样式链继承并在 `ResolvedParagraph` 缺省为 true。`LayoutEngine` 新增 `DocGridActive`（仅正文主流程且非文本框/页眉页脚/注区、节启用行网格、段落未关闭吸附）、`SnapAutoLineHeight`（向上取整为 `linePitch` 整数倍，含图片/文本框的行保持自然高度）、`ResolveLineHeight`/`EstimateLineHeight`（统一 exact/atLeast/auto 与网格规则，并提供给 `KeepLines` 整段高度估算与环绕纵向带估算）；`ReportDocGridLimitations` 对 `snapToChars` 与 `charSpace>0` 记告警。S11 为文档网格行距视觉回归样本。

- CFF/OTF 子集化（1.10）：`Core/CffFont` 只读解析 CFF 1.x（Name/Top DICT/String/CharStrings INDEX、`ROS` 判断 CID-keyed、charset 格式 0/1/2 得到 GID→CID，CFF2 抛 `ConversionException`）；`TrueTypeFont` 对 `OTTO` 识别为 CFF 并提供 `TryGetTableRange`/`GetTableData`；`HarfBuzzNative.SubsetCompact` 走紧凑子集（不设 `RETAIN_GIDS`）并取 `old→new` GID 映射；`PdfWriter.WriteCffFontObjects` 以 `/Subtype /CIDFontType0`（无 `/CIDToGIDMap`）+ `/FontFile3 /Subtype /CIDFontType0C` + `/Length1` + `/W` + `/ToUnicode` 输出，`FontGroup.CodeByGlyph` 把旧 GID 映射到新编码（CID），内容流、`/W`、`/ToUnicode` 全部按新编码重写。测试夹具为裁剪后的 name-keyed（`Inter-Regular.otf`）与 CID-keyed（`NotoSansCJKsc-Regular.otf`）OTF，见 `src/Transtopdf.Tests/Fonts/` 与 `CffFontTests`（8 项）。

- 表格行跨页拆分（1.11）：`TableLayout.LayoutTable` 在行高超过当前区域剩余高度时，若 `!row.CantSplit && !row.HeightExact` 则进入 `LayoutSplittableRow`：`BuildCellFlows` 将各单元格内容切成 `SplitSlice`（段落逐行 + 嵌套表格整体，行高/段前段后按单元格上下文计算），循环按剩余高度贪心装入并 `DrawRowFragment` 逐片段绘制；`DrawCellLine` 复用 `DrawLine` 并保持 `LayoutParagraph(allowPageBreak:false)` 的缩进/对齐/首行缩进规则；片段跨栏/页时调用 `AdvanceTableArea` 并重复表头；`MeasureRemainingRowAddedNoteHeight` 只预留剩余片段中的脚注引用。单行高度的行不会拆出空续段，固定行高 `trHeight exact` 与 `cantSplit` 保持整体移至下一栏/页。新增 `TableRowSplitTests`（8 项）。

- 真实样本 `手工测试文档_03.docx` 版式对齐 WPS（2026-12-30）：① `ContentParser.ParseTableCell` 解析 `w:tcPr/w:vAlign` → `TableCellNode.VerticalAlign`（Top/Center/Bottom），`TableLayout.DrawTableRow` 按 `MeasureCellContentHeight` 算出内容高后以 `verticalOffset = free/2`（center）或 `free`（bottom）在行高内定位，vMerge restart 格用 `MeasureVMergeAreaHeight` 取合并区行高总和定位；② `DocxParser.ApplyParagraphXml` 对 `w:spacing@before/@after` 置 `SpaceBeforeSet`/`SpaceAfterSet`，`StyleResolver.MergeParagraph` 让显式 0 覆盖样式继承段距；③ `TrueTypeFont.LineGap` + `FontResolver.GetLineHeightRatio` 取字体 hhea 自然行高比例（华文仿宋缺失时按 `KnownFamilyLineRatios` 取 1.301），`LayoutEngine.ResolveLineHeight` 以「行内主导片段实际字号 × 该字体比例」计算网格单倍行高、多倍取 `max(倍数 × linePitch, 单倍)`，空段落/无文字行按默认字号 × 1.2 回落（修复封面空段、表格 10.5pt 单元格行高由 31.2 回到 23.4，样本 9 页与 WPS 逐行误差 ≤1pt）；测试见 `DocxLayoutRefinementTests`（12 项）。

- 段落边框、符号字符与合成粗体（真实样本 `手工测试文档_02.docx` 修复）：页眉段落 `w:pBdr/w:bottom` 画出横线；`w:sym` 的 Wingdings 2 复选框渲染为 ☑/⬜；无粗体变体的字体以 `2 Tr` 合成粗体且不再被 run 合并吞掉。实现细节见第 3 节；测试见 `DocxParagraphBorderTests`（3 项）与 `FontResolutionTests` 新增 5 项；合成粗体属预期视觉变化，含粗体的视觉基线已全部重生成。

**二期（2026-12-28 起转入未来扩展）**：基础形状（非矩形几何与旋转）、不等宽分栏与分栏末页等高分栏（balance）、批注与修订策略、OMML 公式、目录重算、脚注/尾注编号重启规则与尾注定位（`w:endnotePr@pos`）；文字环绕补强：`tight`/`through` 精确轮廓、表格单元格避让、锚点之前的上文回绕；文档网格补强：字符网格（`snapToChars`/`charSpace`）与网格原点（节上边距/段前间距）整体对齐。按 D15，以上二期项与 1.11 遗留边界统一列入 `PROGRESS.md`「未来扩展（DOCX）」E1–E12，不再阻塞阶段 2/3 启动。

**降级/占位**：OLE、图表、SmartArt、复杂渐变阴影、东亚禁则与标点压缩。

**不做**：ActiveX、宏、外部数据连接。

## 6. 公开 API 契约（草案）

```csharp
namespace Transtopdf;

public static class DocxConverter
{
    public static void Convert(Stream docx, Stream pdf, ConversionOptions? options = null);
    public static Task ConvertAsync(Stream docx, Stream pdf,
        ConversionOptions? options = null, CancellationToken cancellationToken = default);
    public static void Convert(string docxPath, string pdfPath, ConversionOptions? options = null);
}

public sealed class ConversionOptions
{
    public IReadOnlyList<string>? FontDirectories { get; set; }
    public IReadOnlyList<string>? FontFallbacks { get; set; }
    public int MaxZipEntries { get; set; } = 4096;
    public long MaxUncompressedEntryBytes { get; set; } = 256 * 1024 * 1024;
    public long MaxTotalUncompressedBytes { get; set; } = 1024L * 1024 * 1024;
    public bool AcceptRevisions { get; set; } = true;
    public ImageFallbackPolicy ImageFallback { get; set; } = ImageFallbackPolicy.PlaceholderWithWarning;
}

public sealed class ConversionException : Exception { /* 公开、稳定的异常信息 */ }
```

约定：可重入、线程安全、无跨调用共享状态；不暴露内部 IR 类型；不泄露宿主绝对路径。

## 7. 项目职责（`src/`）

| 项目 | 职责 | 进 NuGet 主包 |
|---|---|---|
| `Transtopdf.Core` | 文档 IR、公共模型、异常、选项、字体注册表 | 是 |
| `Transtopdf.Docx` | OOXML 解析、样式解析、布局引擎、HarfBuzz 整形 | 是 |
| `Transtopdf.Pdf` | `IPdfWriter`、自研 PDF 写入器、`FontSubsetter`、图像嵌入 | 是 |
| `Transtopdf` | NuGet 主包门面，聚合上述三者，导出 `DocxConverter` | 是（唯一主包） |
| `Transtopdf.Tests` | 单元测试、端到端样本、PDFiumCore 视觉回归 | 否 |
| `Transtopdf.Samples` | CLI 演示，便于手工验证 | 否 |

## 8. 安全约束

- `XmlReaderSettings.DtdProcessing = Prohibit`、`XmlResolver = null`；不自动下载外部关系。
- ZIP 条目数、单条目解压大小、总解压倍率按 `ConversionOptions` 上限校验；条目路径做穿越检查。
- 缺失 part、损坏图片、未知 `r:id`、子集化失败：抛公开异常或按明确策略降级，不静默忽略。
- 外部超链接协议白名单（http/https/mailto）在解析层与 PDF 写入层双重校验；`file:`、`javascript:`、`data:` 等协议一律不写链接注释。

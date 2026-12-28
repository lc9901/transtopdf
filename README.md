# transtopdf

C# 实现的 `docx` / `pptx` / `xlsx` / `txt` / 图片（`jpg`、`png`）/ `markdown` → PDF 转换库，最终产物为可打包 NuGet 的 DLL。

**核心约束**：全进程内解析与生成，不依赖 Microsoft Office、WPS、OnlyOffice、LibreOffice、COM 自动化或任何外部转换进程；PDF 必须做字体子集裁剪，不整份嵌入字体。

## 当前状态

- 阶段 0（规则与工程底座）：已完成。
- 阶段 1（DOCX → PDF）：**功能封版**（1.1–1.11），普通文档主链路可用（文本/样式/表格与行拆分/页眉页脚/编号/插图/超链接与书签注释/图片裁剪/`mc:AlternateContent` 去重/文本框递归与 `wp:anchor` 浮动定位/脚注尾注/等宽分栏与分栏符/文字环绕与 `behindDoc`、`relativeHeight` 层序/`w:docGrid` 行网格吸附/CFF、OTF 字体紧凑子集嵌入 + S1–S11 视觉回归基线）；真实样本基线与增强项列入 `PROGRESS.md`「未来扩展（DOCX）」。
- 阶段 2（PPTX → PDF）：**常见内容已完成**（D16）：`Transtopdf.Pptx` + `PptxConverter` 覆盖页面尺寸/顺序/隐藏页、基础形状与文本/图片/连接符、主题色与主题字体、母版/版式占位符继承、项目符号、自动调整、超链接注释、表格与组合；P1–P3 视觉基线，146/146 测试通过；低频装饰/复杂对象见 `PROGRESS.md`「未来扩展（PPTX）」。
- 阶段 3（XLSX → PDF）：**常见内容已完成**（D17）：`Transtopdf.Xlsx` + `XlsxConverter` 覆盖工作簿/样式/共享字符串/工作表解析、列宽行高网格、自动分页与缩放、填充/边框/字体/对齐/换行、合并单元格、打印网格线与完整数字格式（日期/时间/货币/科学计数/四段式）、打印标题行列、手动分页符、页眉页脚、行列标题与居中、`shrinkToFit`/`###`/缩进/旋转、单元格图片（三种锚点与裁剪）、条件格式基础规则（`cellIs`/`colorScale`）；X1–X3 视觉基线，176/176 测试通过；低频项见 `PROGRESS.md`「未来扩展（XLSX）」。
- 阶段 4（纯文本 TXT → PDF）：**已完成**（D18）：`Transtopdf.PlainText` + `TxtConverter` 覆盖编码探测（UTF-8/UTF-16/UTF-32/GB18030）、换行与换页符、控制字符清理、A4 固定版式（1 英寸边距/10.5pt/1.5 倍行距/4 空格制表位）、中英字体回退、按词/按字折行与超长 token 强拆、自动分页；T1 三页视觉基线，188/188 测试通过。
- 阶段 5（图片 JPEG/PNG → PDF）：**已完成**（D19）：`Transtopdf.Image` + `ImageConverter` 覆盖一张图一页（按图片方向取 A4 横向/纵向、等比缩放居中、无页边距）、多张图片按顺序合并为一本 PDF、JPEG `/DCTDecode` 与 PNG FlateDecode 透传、非 JPEG/PNG 按 `ImageFallbackPolicy` 回退、500 页 / 100 MB 上限；I1 两页视觉基线，216/216 测试通过。
- 阶段 6（Markdown → PDF）：**已完成**（D20）：`Transtopdf.Markdown` + `MarkdownConverter` 覆盖 GFM 常见子集（ATX/Setext 标题、段落、粗体/斜体/删除线/行内代码/链接与协议白名单、围栏代码块、有序/无序/嵌套/任务列表、引用、GFM 管道表格跨页重复表头、分隔线、独占段落本地图片）、A4 纵向版式与中英字体分段折行、编码探测复用纯文本模块；M1 两页视觉基线，216/216 测试通过。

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
- 主包运行时依赖：`DocumentFormat.OpenXml`（MIT）+ `HarfBuzzSharp`（MIT）+ `System.Text.Encoding.CodePages`（MIT，仅用于 TXT 的 GBK/GB18030 解码）
- PDFiumCore（Apache-2.0）：仅测试项目使用，负责渲染页图与文本抽取校验
- SkiaSharp（MIT）：可选依赖，仅用于非 JPEG/PNG 位图解码与复杂图形降级；不参与 PDF 生成
- 字体来源：默认使用宿主系统字体，可通过 `ConversionOptions.FontDirectories` 扩展；是否提供开源 CJK 字体附属包待定

## 目录结构

```
transtopdf/
├── README.md                  # 项目入口（本文件）
├── PROGRESS.md                # 进度唯一源
├── doc/                       # 全部文档（doc/README.md 为索引）
├── .ai/                       # AI 协作规则唯一源
├── scripts/                   # 辅助脚本（含 .ai 规则同步脚本）
└── src/                       # 全部代码与构建产物
```

## 规则同步

改完 `.ai/` 后运行一次：

```bash
node scripts/link-ai-rules.mjs          # 同步到各 AI 工具
node scripts/link-ai-rules.mjs --check  # 检查是否漂移
```

Windows 可用 `scripts\link-ai-rules.bat`，Linux/Git Bash 可用 `sh scripts/link-ai-rules.sh`。

## 文档索引

详见 [`doc/README.md`](doc/README.md)。关键决策见 [`doc/01-总体方案与选型.md`](doc/01-总体方案与选型.md)，DOCX 设计见 [`doc/02-DOCX转换设计.md`](doc/02-DOCX转换设计.md)，纯文本设计见 [`doc/06-纯文本转换设计.md`](doc/06-纯文本转换设计.md)，图片设计见 [`doc/07-图片转换设计.md`](doc/07-图片转换设计.md)，Markdown 设计见 [`doc/08-Markdown转换设计.md`](doc/08-Markdown转换设计.md)，验收基线见 [`doc/03-验收样本与基线.md`](doc/03-验收样本与基线.md)。

## 许可

项目代码拟采用 MIT；所有运行时依赖均为 MIT / Apache-2.0，可随 NuGet 自由分发。禁止引入 AGPL、商业许可或限制通用 PDF 生成库分发的依赖（详见 `doc/01` 许可矩阵）。

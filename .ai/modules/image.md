# 子规则：图片（JPEG / PNG）转 PDF 约定

**读取时机**：任务涉及 `Transtopdf.Image`、`ImageConverter`、多图合一、图片页尺寸/缩放/居中、受限图片格式回退时，动手前先读完本文件。

本文件只记"会直接导致写错代码"的硬事实与阶段边界。方案取舍见 `doc/07-图片转换设计.md`。

---

## 1. 模块与入口

| 文件 | 职责 |
|---|---|
| `src/Transtopdf.Image/Model.cs` | `WarningSink`、`ImageInput`（`MaxImageBytes = 100 MB`，`Read` / `ReadFile` 超限抛 `ConversionException`） |
| `src/Transtopdf.Image/ImageLayoutEngine.cs` | 唯一几何来源：页尺寸选择、等比缩放居中、格式回退、`MaxPages = 500` |
| `src/Transtopdf/ImageConverter.cs` | 公开门面（流/字节列表/单文件/文件列表 + 异步） |

命名空间 `Transtopdf.Image`；`Transtopdf.Image` **不引用字体相关内部 API**（纯图片 PDF 无字体对象），只有 `Transtopdf.Markdown` 与测试通过 `InternalsVisibleTo` 访问内部类型。

## 2. 硬事实

1. 格式识别只用 `PdfImageSource.TryCreate(byte[])`（Core internal，JPEG/PNG 魔数 + 头校验），返回 `null` 即不支持；**不要**自行再判魔数。
2. PNG 仅支持 8-bit 非隔行（`PngImageReader` 限制），不支持的 PNG 变体 `TryCreate` 返回 `null` 走回退策略，不抛异常。
3. 方向判定看 `PixelWidth > PixelHeight`（正方形按纵向）；横向页 841.89 × 595.28、纵向页 595.28 × 841.89。
4. 缩放 `scale = min(pageW / pixelW, pageH / pixelH)`；**无页边距**，不要误加 Margin（图片页布局只有 `MarginX` 概念不存在）。
5. `DrawImageCommand(x, y, width, height, source)` 坐标为 PDF point、原点左下；居中公式 `x = (pageW − w) / 2`、`y = (pageH − h) / 2` 对纵轴同样成立。
6. 页数上限判断必须 `if (pages.Count >= MaxPages)`（`pages.Count` 是已完成页数，用 `+1` 会少一页，与 TXT 同坑）。
7. 回退策略：`ImageFallbackPolicy.Throw` 抛 `ConversionException`；其它策略告警并跳过。**全部图片均不可用必须抛 `ConversionException`**，不输出空白 PDF。
8. 纯图片 PDF 不含字体（I1 实测字体流 0 B），不要为「统一」而走 `FontResolver`。

## 3. 阶段分级（D19）

- **阶段 5（已实现并完成）**：JPEG/PNG 一图一页、A4 方向选择、等比居中、多图按序合并、500 页/100 MB 上限、回退策略；`ImageConverterTests` 8 项与 I1 两页视觉基线。
- **未来扩展**：更多位图格式（SkiaSharp 可选解码）、多图排版（N-up / 拼接 / 封面目录）、DPI/页边距/纸张选项、EXIF 方向与旋转、隔行 PNG（见 `PROGRESS.md`「未来扩展（图片）」）。
- **不做**：图片重采样、透明背景合成、动画 GIF 展开、远程下载。

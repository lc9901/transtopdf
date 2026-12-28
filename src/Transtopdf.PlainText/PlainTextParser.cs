using System.Text;
using Transtopdf.Core;

namespace Transtopdf.PlainText;

/// <summary>
/// 纯文本解析：读入字节（带上限）→ 编码探测解码 → 统一换行并处理换页符 → 移除不可打印控制字符 → 按行产出模型。
/// 空文本产出空模型（布局层输出 1 页空白页）；行数超过上限时截断并告警，字节数超限直接抛 <see cref="ConversionException"/>。
/// </summary>
internal static class PlainTextParser
{
    /// <summary>输入字节上限（50 MB），防止超大文件占满内存。</summary>
    public const int MaxInputBytes = 50 * 1024 * 1024;

    /// <summary>逻辑行上限（含空行），超出截断并告警；布局层另有 500 页上限二次约束。</summary>
    public const int MaxLines = 200_000;

    public static PlainTextModel Parse(Stream input, WarningSink warnings)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        byte[] data = ReadAllLimited(input);
        var model = new PlainTextModel();
        if (data.Length == 0) return model;

        var (raw, encodingName) = PlainTextEncoding.Decode(data, warnings);
        model.EncodingName = encodingName;

        // 统一换行（CRLF、裸 CR 均视为 LF）；\r\n 必须先替换，避免变成两个换行
        raw = raw.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');

        var sb = new StringBuilder();
        bool pendingNewPage = false;
        bool truncated = false;
        int stripped = 0;

        for (int index = 0; index < raw.Length; index++)
        {
            char c = raw[index];
            if (c == '\n')
            {
                if (model.Lines.Count >= MaxLines)
                {
                    truncated = true;
                    break;
                }
                model.Lines.Add(new PlainTextLine(sb.ToString(), pendingNewPage));
                sb.Clear();
                pendingNewPage = false;
                continue;
            }
            if (c == '\f')
            {
                // 换页符：只结束非空当前行并标记下一行另起一页；行首/文首的 \f 不产生空行
                if (sb.Length > 0)
                {
                    if (model.Lines.Count >= MaxLines)
                    {
                        truncated = true;
                        break;
                    }
                    model.Lines.Add(new PlainTextLine(sb.ToString(), pendingNewPage));
                    sb.Clear();
                }
                pendingNewPage = true;
                continue;
            }
            if (c == '\t')
            {
                sb.Append(c);
            }
            else if (c < ' ' || c == '\u007F')
            {
                // 除 \t / \n / \f 外的控制字符（含 NUL）无法排版，移除并计数
                stripped++;
            }
            else
            {
                sb.Append(c);
            }
        }

        // 文末无换行时补最后一行；以换行（或换页符）结尾则不再额外产生空行
        if (!truncated && sb.Length > 0)
            model.Lines.Add(new PlainTextLine(sb.ToString(), pendingNewPage));

        if (truncated)
            warnings.Add($"纯文本行数超过安全上限 {MaxLines} 行，已截断后续内容。");
        if (stripped > 0)
            warnings.Add($"纯文本中已移除 {stripped} 个不可打印控制字符。");
        return model;
    }

    private static byte[] ReadAllLimited(Stream input)
    {
        using var bufferStream = new MemoryStream();
        byte[] buffer = new byte[81920];
        int read;
        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
        {
            if (bufferStream.Length + read > MaxInputBytes)
                throw new ConversionException(
                    $"纯文本输入超过 {MaxInputBytes / (1024 * 1024)} MB 上限，已拒绝转换。");
            bufferStream.Write(buffer, 0, read);
        }
        return bufferStream.ToArray();
    }
}

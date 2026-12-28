using System.Text;
using System.Text.RegularExpressions;
using Transtopdf.Core;
using Transtopdf.PlainText;

namespace Transtopdf.Markdown;

/// <summary>
/// Markdown 解析器：读入字节（限 50 MB）→ 编码探测（复用纯文本的 PlainTextEncoding）→ 统一换行 →
/// 行扫描解析为块级树（GFM 常见子集：标题、段落、围栏代码块、引用、列表/任务列表、表格、分隔线、
/// 独占段落图片、HTML 块跳过）→ 行内解析（粗体/斜体/删除线/行内代码/链接/自动链接/转义）。
/// 未支持的能力统一告警降级，不静默丢弃正文。
/// </summary>
internal static class MarkdownParser
{
    /// <summary>输入字节上限（50 MB）。</summary>
    public const int MaxInputBytes = 50 * 1024 * 1024;

    /// <summary>块级元素上限，超出截断并告警。</summary>
    public const int MaxBlocks = 100_000;

    /// <summary>块级/行内递归嵌套深度上限，超出按纯文本降级，防止恶意嵌套导致栈溢出。</summary>
    public const int MaxNesting = 8;

    private static readonly Regex FenceRegex =
        new(@"^( {0,3})(`{3,}|~{3,})(.*)$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex AtxRegex =
        new(@"^ {0,3}(#{1,6})(?:[ \t]+(.*?))?[ \t]*$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex ThematicRegex =
        new(@"^ {0,3}(?:(?:\*[ \t]*){3,}|(?:-[ \t]*){3,}|(?:_[ \t]*){3,})$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex QuoteRegex =
        new(@"^ {0,3}> ?(.*)$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex ListMarkerRegex =
        new(@"^( *)([-+*]|\d{1,9}[.)])(?:([ \t]+)(.*))?$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex SetextRegex =
        new(@"^ {0,3}(=+|-+)[ \t]*$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex TaskMarkerRegex =
        new(@"^\[([ xX])\](?:[ \t]+(.*))?$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex HtmlBlockRegex =
        new(@"^ {0,3}<(?:/?)(?:div|p|table|thead|tbody|tr|td|th|ul|ol|li|h[1-6]|blockquote|pre|code|script|style|html|head|body|section|article|aside|nav|header|footer|hr|img|details|summary|iframe|form|input|svg)\b",
            RegexOptions.Compiled | RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

    private static readonly Regex ClosingHashesRegex =
        new(@"[ \t]+#+[ \t]*$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly HashSet<char> Escapable = new("\\`*_{}[]()#+-.!|~><");

    public static MarkdownDocument Parse(Stream input, WarningSink warnings)
    {
        if (input is null) throw new ArgumentNullException(nameof(input));
        byte[] data = ReadAllLimited(input);
        if (data.Length == 0) return new MarkdownDocument();

        var (raw, encodingName) = PlainTextEncoding.Decode(data, warnings);
        var document = ParseText(raw, warnings);
        document.EncodingName = encodingName;
        return document;
    }

    /// <summary>直接解析已解码的 Markdown 文本（供测试与门面复用）。</summary>
    public static MarkdownDocument ParseText(string raw, WarningSink warnings)
    {
        if (raw is null) throw new ArgumentNullException(nameof(raw));
        var document = new MarkdownDocument();
        if (raw.Length == 0) return document;

        // 统一换行并剔除控制字符（保留 \t 与 \n）
        raw = raw.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        var cleaned = new StringBuilder(raw.Length);
        int stripped = 0;
        foreach (char c in raw)
        {
            if (c == '\t' || c == '\n') cleaned.Append(c);
            else if (c < ' ' || c == '\u007F') stripped++;
            else cleaned.Append(c);
        }
        if (stripped > 0) warnings.Add($"Markdown 中已移除 {stripped} 个不可打印控制字符。");

        string[] lines = cleaned.ToString().Split('\n');
        for (int i = 0; i < lines.Length; i++)
            lines[i] = ExpandLeadingTabs(lines[i]);

        ParseBlocks(lines, 0, lines.Length, warnings, 0, document.Blocks);
        return document;
    }

    // ---------------- 块级解析 ----------------

    private static void ParseBlocks(string[] lines, int start, int end, WarningSink warnings, int depth,
        List<MdBlock> output)
    {
        int i = start;
        while (i < end)
        {
            if (output.Count >= MaxBlocks)
            {
                warnings.Add($"Markdown 块数超过安全上限 {MaxBlocks}，已截断后续内容。");
                return;
            }

            string line = lines[i];
            if (IsBlank(line)) { i++; continue; }

            // 1. 围栏代码块（``` / ~~~），未闭合则到文末
            Match fm = FenceRegex.Match(line);
            if (fm.Success)
            {
                char fenceChar = fm.Groups[2].Value[0];
                int fenceLen = fm.Groups[2].Length;
                string info = fm.Groups[3].Value.Trim();
                string? language = info.Length == 0
                    ? null
                    : info.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)[0];
                var codeLines = new List<string>();
                int j = i + 1;
                while (j < end)
                {
                    if (IsFenceClose(lines[j], fenceChar, fenceLen)) { j++; break; }
                    codeLines.Add(lines[j]);
                    j++;
                }
                output.Add(new MdCodeBlock(language, string.Join("\n", codeLines)));
                i = j;
                continue;
            }

            // 2. ATX 标题
            Match hm = AtxRegex.Match(line);
            if (hm.Success)
            {
                int level = hm.Groups[1].Length;
                string text = hm.Groups[2].Success ? hm.Groups[2].Value.Trim() : string.Empty;
                text = ClosingHashesRegex.Replace(text, string.Empty).Trim();
                output.Add(new MdHeading(level, ParseInlines(text, warnings, 0)));
                i++;
                continue;
            }

            // 3. 分隔线
            if (ThematicRegex.IsMatch(line))
            {
                output.Add(new MdThematicBreak());
                i++;
                continue;
            }

            // 4. 引用块（连续 > 行；中间空行后仍为 > 行时合并）
            Match qm = QuoteRegex.Match(line);
            if (qm.Success)
            {
                var quoteLines = new List<string>();
                int j = i;
                while (j < end)
                {
                    Match m = QuoteRegex.Match(lines[j]);
                    if (m.Success) { quoteLines.Add(m.Groups[1].Value); j++; continue; }
                    if (IsBlank(lines[j]) && j + 1 < end && QuoteRegex.IsMatch(lines[j + 1]))
                    {
                        quoteLines.Add(string.Empty);
                        j++;
                        continue;
                    }
                    break;
                }
                var children = new List<MdBlock>();
                if (depth < MaxNesting)
                    ParseBlocks(quoteLines.ToArray(), 0, quoteLines.Count, warnings, depth + 1, children);
                else
                    children.Add(new MdParagraph(ParseInlines(string.Join(" ", quoteLines), warnings, 0)));
                output.Add(new MdQuote(children));
                i = j;
                continue;
            }

            // 5. 列表
            if (MatchListMarker(line, out int markerIndent, out bool ordered, out _, out _, out _) &&
                !ThematicRegex.IsMatch(line))
            {
                i = ParseList(lines, i, end, warnings, depth, output, markerIndent, ordered);
                continue;
            }

            // 6. GFM 表格：当前行含 | 且下一行为分隔行
            if (i + 1 < end && line.Contains('|') && TryParseTableSeparator(lines[i + 1], out List<string> aligns))
            {
                i = ParseTable(lines, i, end, warnings, output, aligns);
                continue;
            }

            // 7. 独占一行的图片
            if (TryParseStandaloneImage(line, out string source, out string? title, out string alt))
            {
                output.Add(new MdImageBlock(source, title, alt));
                i++;
                continue;
            }

            // 8. HTML 块跳过（仅支持常见标签行；`<br>` 等行内用法不在此列）
            if (HtmlBlockRegex.IsMatch(line))
            {
                warnings.Add("已跳过 Markdown 中的 HTML 块（不支持 HTML 渲染）。");
                while (i < end && !IsBlank(lines[i])) i++;
                continue;
            }

            // 9. 段落（含 Setext 标题）
            i = ParseParagraph(lines, i, end, warnings, output);
        }
    }

    private static int ParseParagraph(string[] lines, int index, int end, WarningSink warnings, List<MdBlock> output)
    {
        var paraLines = new List<string>();
        int j = index;
        while (j < end)
        {
            string line = lines[j];
            if (IsBlank(line)) break;
            if (paraLines.Count > 0 && StartsNewBlock(lines, j, end)) break;
            paraLines.Add(line);
            j++;

            // Setext 标题：单行段落 + 紧随其后的 === / ---
            if (paraLines.Count == 1 && j < end && TrySetextLevel(lines[j], out int level))
            {
                string headingText = paraLines[0].Trim();
                output.Add(new MdHeading(level, ParseInlines(headingText, warnings, 0)));
                return j + 1;
            }
        }

        var runs = BuildParagraphRuns(paraLines, warnings);
        if (runs.Count > 0) output.Add(new MdParagraph(runs));
        return j;
    }

    private static List<MdRun> BuildParagraphRuns(List<string> paraLines, WarningSink warnings)
    {
        var runs = new List<MdRun>();
        for (int k = 0; k < paraLines.Count; k++)
        {
            string rawLine = paraLines[k];
            string trimmedEnd = rawLine.TrimEnd();
            bool hardBreak = rawLine.EndsWith("  ", StringComparison.Ordinal);
            string content = rawLine.Trim();
            if (trimmedEnd.EndsWith("\\", StringComparison.Ordinal))
            {
                hardBreak = true;
                content = content.Length > 0 ? content[..^1].TrimEnd() : content;
            }
            if (content.Length > 0) AppendRuns(runs, ParseInlines(content, warnings, 0));
            if (k >= paraLines.Count - 1) continue;

            if (hardBreak)
            {
                runs.Add(new MdRun("\n"));
            }
            else
            {
                // 软换行：两侧都是 CJK 时直接连接（避免中文中出现多余空格），否则补一个空格
                char prev = LastChar(runs);
                char next = FirstChar(paraLines[k + 1].Trim());
                if (!(IsCjk(prev) && IsCjk(next)))
                    runs.Add(new MdRun(" "));
            }
        }
        return runs;
    }

    private static int ParseList(string[] lines, int start, int end, WarningSink warnings, int depth,
        List<MdBlock> output, int baseIndent, bool ordered)
    {
        var items = new List<MdListItem>();
        int i = start;
        int startNumber = 1;
        if (ordered && MatchListMarker(lines[start], out _, out _, out string firstMarker, out _, out _))
        {
            int dot = firstMarker.IndexOfAny(new[] { '.', ')' });
            if (dot > 0 && int.TryParse(firstMarker[..dot], out int parsed) && parsed > 0)
                startNumber = parsed;
        }

        while (i < end)
        {
            if (items.Count >= MaxBlocks)
            {
                warnings.Add($"Markdown 块数超过安全上限 {MaxBlocks}，已截断后续内容。");
                break;
            }
            string line = lines[i];
            if (IsBlank(line))
            {
                int k = i;
                while (k < end && IsBlank(lines[k])) k++;
                if (k >= end) { i = k; break; }
                if (!IsSameListMarker(lines[k], baseIndent, ordered)) { i = k; break; }
                i = k;
                continue;
            }
            if (!IsSameListMarker(line, baseIndent, ordered)) break;

            MatchListMarker(line, out _, out _, out _, out int contentIndent, out string rest);
            int? checkState = null;
            if (TryStripTaskMarker(ref rest, out int state)) checkState = state;

            int itemNumber = ordered ? startNumber + items.Count : 0;
            var itemLines = new List<string>();
            if (rest.Length > 0) itemLines.Add(rest);

            int j = i + 1;
            while (j < end)
            {
                string l = lines[j];
                if (IsBlank(l))
                {
                    int k = j;
                    while (k < end && IsBlank(lines[k])) k++;
                    if (k >= end) { j = k; break; }
                    if (IsSameListMarker(lines[k], baseIndent, ordered)) { j = k; break; }
                    if (GetIndent(lines[k]) >= contentIndent)
                    {
                        itemLines.Add(string.Empty);
                        j++;
                        continue;
                    }
                    break;
                }
                if (IsSameListMarker(l, baseIndent, ordered) && GetIndent(l) <= baseIndent + 1)
                {
                    // 同级新列表项：交由外层循环处理
                    break;
                }
                int indent = GetIndent(l);
                if (indent >= contentIndent)
                {
                    itemLines.Add(l.Substring(contentIndent));
                    j++;
                    continue;
                }
                // 缩进不足：若为新的块级起始则结束列表，否则按懒续行并入当前项
                if (StartsNewBlock(lines, j, end)) break;
                itemLines.Add(l.TrimStart());
                j++;
            }

            var children = new List<MdBlock>();
            if (itemLines.Count > 0)
            {
                if (depth < MaxNesting)
                    ParseBlocks(itemLines.ToArray(), 0, itemLines.Count, warnings, depth + 1, children);
                else
                    children.Add(new MdParagraph(ParseInlines(string.Join(" ", itemLines), warnings, 0)));
            }
            items.Add(new MdListItem(checkState, itemNumber, children));
            i = j;
        }

        if (items.Count > 0)
            output.Add(new MdListBlock(ordered, ordered ? items[0].Number : 0, items));
        return i;
    }

    private static int ParseTable(string[] lines, int start, int end, WarningSink warnings,
        List<MdBlock> output, List<string> aligns)
    {
        List<string> headerCells = SplitTableRow(lines[start]);
        int columns = headerCells.Count;
        var resolvedAligns = new string[columns];
        for (int c = 0; c < columns; c++)
            resolvedAligns[c] = c < aligns.Count ? aligns[c] : "left";

        var header = new List<MdTableCell>(columns);
        for (int c = 0; c < columns; c++)
            header.Add(new MdTableCell(ParseInlines(headerCells[c], warnings, 0)));

        var rows = new List<IReadOnlyList<MdTableCell>>();
        int j = start + 2;
        while (j < end && !IsBlank(lines[j]) && lines[j].Contains('|'))
        {
            if (StartsNewBlock(lines, j, end, ignoreTable: true)) break;
            List<string> cells = SplitTableRow(lines[j]);
            if (cells.Count > columns)
                warnings.Add("表格数据行的列数多于表头，多余列已忽略。");
            var row = new MdTableCell[columns];
            for (int c = 0; c < columns; c++)
            {
                string text = c < cells.Count ? cells[c] : string.Empty;
                row[c] = new MdTableCell(ParseInlines(text, warnings, 0));
            }
            rows.Add(row);
            j++;
        }

        output.Add(new MdTable(resolvedAligns, header, rows));
        return j;
    }

    // ---------------- 行内解析 ----------------

    private static List<MdRun> ParseInlines(string text, WarningSink warnings, int depth)
    {
        var output = new List<MdRun>();
        if (string.IsNullOrEmpty(text)) return output;
        ParseInlineRange(text, 0, text.Length, MdRunFlags.None, null, output, warnings, depth);
        return output;
    }

    private static void ParseInlineRange(string text, int start, int end, MdRunFlags flags, string? link,
        List<MdRun> output, WarningSink warnings, int depth)
    {
        var sb = new StringBuilder();
        void Flush()
        {
            if (sb.Length == 0) return;
            AppendRuns(output, new[] { new MdRun(sb.ToString(), flags, link) });
            sb.Clear();
        }

        int i = start;
        while (i < end)
        {
            char c = text[i];

            // 反斜杠转义
            if (c == '\\' && i + 1 < end && Escapable.Contains(text[i + 1]))
            {
                sb.Append(text[i + 1]);
                i += 2;
                continue;
            }

            // 行内代码：等长反引号串闭合
            if (c == '`')
            {
                int tickLen = CountRun(text, i, end, '`');
                int close = FindClosingBackticks(text, i + tickLen, end, tickLen);
                if (close >= 0)
                {
                    Flush();
                    string code = text.Substring(i + tickLen, close - (i + tickLen));
                    if (code.Length >= 2 && code[0] == ' ' && code[^1] == ' ' && code.Trim().Length > 0)
                        code = code[1..^1];
                    output.Add(new MdRun(code.Replace('\n', ' '), flags | MdRunFlags.Code, link));
                    i = close + tickLen;
                    continue;
                }
            }

            // 行内图片：按替代文本输出（独立段落的图片已由块级解析为图片块）
            if (c == '!' && i + 1 < end && text[i + 1] == '[' &&
                TryParseLink(text, i + 1, end, out int imgLabelEnd, out string _, out string? _, out int imgAfter))
            {
                Flush();
                string alt = Unescape(text.Substring(i + 2, imgLabelEnd - (i + 2)));
                output.Add(new MdRun(alt.Length > 0 ? alt : "图片", flags | MdRunFlags.Italic, link));
                warnings.Add("行内图片未嵌入（仅支持独占段落的图片），已按替代文本输出。");
                i = imgAfter;
                continue;
            }

            // 链接 [text](url "title")
            if (c == '[' && TryParseLink(text, i, end, out int labelEnd, out string url, out string? _, out int after))
            {
                Flush();
                string label = text.Substring(i + 1, labelEnd - (i + 1));
                string? target = null;
                if (url.Length > 0)
                {
                    if (LinkUriPolicy.TryNormalize(url, out string normalized)) target = normalized;
                    else warnings.Add($"链接地址不在协议白名单（http/https/mailto）内，已仅保留链接文字：{Truncate(url)}。");
                }
                if (depth < MaxNesting)
                    ParseInlineRange(label, 0, label.Length, flags, target ?? link, output, warnings, depth + 1);
                else
                    output.Add(new MdRun(label, flags, target ?? link));
                i = after;
                continue;
            }

            // 自动链接 <https://...> 与行内 <br>
            if (c == '<')
            {
                int close = text.IndexOf('>', i + 1);
                if (close > i + 1 && close - i < 512)
                {
                    string inner = text.Substring(i + 1, close - (i + 1));
                    if (inner is "br" or "br/" or "br /")
                    {
                        Flush();
                        output.Add(new MdRun("\n"));
                        i = close + 1;
                        continue;
                    }
                    if (LinkUriPolicy.TryNormalize(inner, out string normalized))
                    {
                        Flush();
                        output.Add(new MdRun(inner, flags, normalized));
                        i = close + 1;
                        continue;
                    }
                }
            }

            // 强调：**bold** / __bold__ / *italic* / _italic_ / ~~strike~~
            if (c == '*' || c == '_' || c == '~')
            {
                if (c == '~' && !(i + 1 < end && text[i + 1] == '~'))
                {
                    sb.Append(c);
                    i++;
                    continue;
                }
                int runLen = c == '~' ? 2 : Math.Min(2, CountRun(text, i, end, c));
                int useLen = c == '~' ? 2 : runLen;
                if (CanOpenEmphasis(text, i, end, useLen, c))
                {
                    int close = FindClosingEmphasis(text, i + useLen, end, useLen, c);
                    if (close > i + useLen)
                    {
                        Flush();
                        MdRunFlags inner = flags | (c == '~'
                            ? MdRunFlags.Strike
                            : useLen == 2 ? MdRunFlags.Bold : MdRunFlags.Italic);
                        if (depth < MaxNesting)
                            ParseInlineRange(text, i + useLen, close, inner, link, output, warnings, depth + 1);
                        else
                            output.Add(new MdRun(text[(i + useLen)..close], inner, link));
                        i = close + useLen;
                        continue;
                    }
                }
            }

            sb.Append(c);
            i++;
        }
        Flush();
    }

    private static int CountRun(string text, int index, int end, char c)
    {
        int n = 0;
        while (index + n < end && text[index + n] == c) n++;
        return n;
    }

    private static int FindClosingBackticks(string text, int start, int end, int len)
    {
        int i = start;
        while (i + len <= end)
        {
            if (text[i] != '`') { i++; continue; }
            int run = CountRun(text, i, end, '`');
            if (run == len) return i;
            i += run;
        }
        return -1;
    }

    private static bool CanOpenEmphasis(string text, int pos, int end, int len, char c)
    {
        if (pos + len >= end) return false;
        if (char.IsWhiteSpace(text[pos + len])) return false;
        // 下划线强调要求位于词边界，避免把 snake_case 当成斜体
        if (c == '_' && pos > 0 && char.IsLetterOrDigit(text[pos - 1])) return false;
        return true;
    }

    private static int FindClosingEmphasis(string text, int start, int end, int len, char c)
    {
        for (int i = start; i + len <= end; i++)
        {
            if (text[i] != c) continue;
            if (i + len > end) break;
            bool sameRun = true;
            for (int k = 0; k < len; k++)
            {
                if (text[i + k] != c) { sameRun = false; break; }
            }
            if (!sameRun) continue;
            // `***` 的尾部优先取后两个标记；`*` 不能匹配 `**`
            if (c != '~' && len == 1 && i + 1 < end && text[i + 1] == c && i - 1 >= start && text[i - 1] != c)
            {
                // 跳过双标记（作为内层内容的粗体），继续向后找单标记
                continue;
            }
            if (c == '_' && i + len < end && char.IsLetterOrDigit(text[i + len])) continue;
            if (char.IsWhiteSpace(text[i - 1])) continue;
            if (i == start) continue;
            return i;
        }
        return -1;
    }

    private static bool TryParseLink(string text, int openBracket, int end,
        out int closeBracket, out string url, out string? title, out int after)
    {
        closeBracket = -1;
        url = string.Empty;
        title = null;
        after = openBracket;
        if (openBracket >= end || text[openBracket] != '[') return false;

        int depth = 0;
        int i = openBracket;
        for (; i < end; i++)
        {
            char ch = text[i];
            if (ch == '\\') { i++; continue; }
            if (ch == '[') depth++;
            else if (ch == ']')
            {
                depth--;
                if (depth == 0) break;
            }
        }
        if (i >= end) return false;
        closeBracket = i;

        int p = i + 1;
        if (p >= end || text[p] != '(') return false;
        int paren = 0;
        int j = p;
        for (; j < end; j++)
        {
            char ch = text[j];
            if (ch == '\\') { j++; continue; }
            if (ch == '\n') return false;
            if (ch == '(') paren++;
            else if (ch == ')')
            {
                paren--;
                if (paren == 0) break;
            }
        }
        if (j >= end) return false;

        string inner = text.Substring(p + 1, j - (p + 1)).Trim();
        after = j + 1;

        if (inner.StartsWith('<'))
        {
            int gt = inner.IndexOf('>');
            if (gt < 0)
            {
                url = inner[1..].Trim();
                return true;
            }
            url = inner[1..gt].Trim();
            title = Unquote(inner[(gt + 1)..].Trim());
        }
        else
        {
            int sp = IndexOfWhitespace(inner);
            if (sp < 0)
            {
                url = inner;
            }
            else
            {
                url = inner[..sp];
                title = Unquote(inner[sp..].Trim());
            }
        }
        return true;
    }

    private static int IndexOfWhitespace(string s)
    {
        for (int i = 0; i < s.Length; i++)
            if (char.IsWhiteSpace(s[i])) return i;
        return -1;
    }

    private static string? Unquote(string s)
    {
        s = s.Trim();
        if (s.Length >= 2 && ((s[0] == '"' && s[^1] == '"') || (s[0] == '\'' && s[^1] == '\'') ||
                              (s[0] == '(' && s[^1] == ')')))
            return s[1..^1];
        return s.Length == 0 ? null : s;
    }

    private static string Unescape(string s)
        => s.Replace("\\", string.Empty, StringComparison.Ordinal);

    private static List<string> SplitTableRow(string line)
    {
        string s = line.Trim();
        if (s.StartsWith('|')) s = s[1..];
        if (s.EndsWith('|') && !s.EndsWith("\\|", StringComparison.Ordinal)) s = s[..^1];

        var cells = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] == '\\' && i + 1 < s.Length && s[i + 1] == '|')
            {
                // 保留转义序列，交给行内解析还原成字面量 |
                sb.Append("\\|");
                i++;
                continue;
            }
            if (s[i] == '|')
            {
                cells.Add(sb.ToString().Trim());
                sb.Clear();
                continue;
            }
            sb.Append(s[i]);
        }
        cells.Add(sb.ToString().Trim());
        return cells;
    }

    private static bool TryParseTableSeparator(string line, out List<string> aligns)
    {
        aligns = new List<string>();
        string s = line.Trim();
        if (!s.Contains('-') || !s.Contains('|')) return false;
        if (s.StartsWith('|')) s = s[1..];
        if (s.EndsWith('|')) s = s[..^1];

        foreach (string part in s.Split('|'))
        {
            string t = part.Trim();
            if (t.Length == 0) return false;
            bool left = t.StartsWith(':');
            bool right = t.EndsWith(':');
            string dash = t.Trim(':');
            if (dash.Length == 0) return false;
            foreach (char ch in dash)
                if (ch != '-') return false;
            aligns.Add(left && right ? "center" : right ? "right" : "left");
        }
        return aligns.Count > 0;
    }

    // ---------------- 行/块判定辅助 ----------------

    private static bool IsBlank(string line) => line.Trim().Length == 0;

    private static int GetIndent(string line)
    {
        int n = 0;
        while (n < line.Length && line[n] == ' ') n++;
        return n;
    }

    private static string ExpandLeadingTabs(string line)
    {
        if (!line.Contains('\t')) return line;
        var sb = new StringBuilder(line.Length + 8);
        bool leading = true;
        foreach (char c in line)
        {
            if (leading && c == '\t')
            {
                sb.Append("    ");
                continue;
            }
            if (leading && c != ' ') leading = false;
            sb.Append(c);
        }
        return sb.ToString();
    }

    private static bool IsFenceClose(string line, char fenceChar, int fenceLen)
    {
        string trimmed = line.TrimStart(' ');
        if (line.Length - trimmed.Length > 3) return false;
        int n = 0;
        while (n < trimmed.Length && trimmed[n] == fenceChar) n++;
        if (n < fenceLen) return false;
        for (int i = n; i < trimmed.Length; i++)
            if (trimmed[i] != ' ' && trimmed[i] != '\t') return false;
        return true;
    }

    private static bool TrySetextLevel(string line, out int level)
    {
        level = 0;
        Match m = SetextRegex.Match(line);
        if (!m.Success) return false;
        level = m.Groups[1].Value[0] == '=' ? 1 : 2;
        return true;
    }

    private static bool MatchListMarker(string line, out int indent, out bool ordered, out string marker,
        out int contentIndent, out string rest)
    {
        indent = 0;
        ordered = false;
        marker = string.Empty;
        contentIndent = 0;
        rest = string.Empty;
        if (IsBlank(line)) return false;
        Match m = ListMarkerRegex.Match(line);
        if (!m.Success) return false;
        indent = m.Groups[1].Length;
        marker = m.Groups[2].Value;
        ordered = char.IsDigit(marker[0]);
        if (m.Groups[4].Success)
        {
            rest = m.Groups[4].Value;
            contentIndent = m.Groups[4].Index;
        }
        else
        {
            rest = string.Empty;
            contentIndent = indent + marker.Length + 1;
        }
        return true;
    }

    private static bool IsSameListMarker(string line, int baseIndent, bool ordered)
    {
        if (ThematicRegex.IsMatch(line)) return false;
        if (!MatchListMarker(line, out int indent, out bool isOrdered, out _, out _, out _)) return false;
        return isOrdered == ordered && indent <= baseIndent + 1;
    }

    private static bool TryStripTaskMarker(ref string rest, out int state)
    {
        state = 0;
        Match m = TaskMarkerRegex.Match(rest);
        if (!m.Success) return false;
        state = m.Groups[1].Value == " " ? 0 : 1;
        rest = m.Groups[2].Success ? m.Groups[2].Value : string.Empty;
        return true;
    }

    private static bool TryParseStandaloneImage(string line, out string source, out string? title, out string alt)
    {
        source = string.Empty;
        title = null;
        alt = string.Empty;
        string s = line.Trim();
        if (!s.StartsWith("![", StringComparison.Ordinal)) return false;
        if (!TryParseLink(s, 1, s.Length, out int labelEnd, out string url, out string? t, out int after))
            return false;
        if (after != s.Length || url.Length == 0) return false;
        source = url;
        title = t;
        alt = Unescape(s.Substring(2, labelEnd - 2));
        return true;
    }

    private static bool StartsNewBlock(string[] lines, int j, int end, bool ignoreTable = false)
    {
        string line = lines[j];
        if (FenceRegex.IsMatch(line) || AtxRegex.IsMatch(line) || ThematicRegex.IsMatch(line) ||
            QuoteRegex.IsMatch(line))
            return true;
        if (!ThematicRegex.IsMatch(line) && MatchListMarker(line, out _, out _, out _, out _, out _))
            return true;
        if (HtmlBlockRegex.IsMatch(line)) return true;
        if (!ignoreTable && line.Contains('|') && j + 1 < end && TryParseTableSeparator(lines[j + 1], out _))
            return true;
        return false;
    }

    private static void AppendRuns(List<MdRun> target, IReadOnlyList<MdRun> source)
    {
        foreach (MdRun run in source)
        {
            if (run.Text.Length == 0) continue;
            if (run.Text != "\n" && target.Count > 0 &&
                target[^1].Flags == run.Flags && target[^1].LinkUri == run.LinkUri &&
                target[^1].Text != "\n")
            {
                target[^1] = target[^1] with { Text = target[^1].Text + run.Text };
            }
            else
            {
                target.Add(run);
            }
        }
    }

    private static char LastChar(List<MdRun> runs)
    {
        for (int i = runs.Count - 1; i >= 0; i--)
            if (runs[i].Text.Length > 0) return runs[i].Text[^1];
        return '\0';
    }

    private static char FirstChar(string s) => s.Length > 0 ? s[0] : '\0';

    internal static bool IsCjk(char c)
        => (c >= 0x2E80 && c <= 0x9FFF)
        || (c >= 0xF900 && c <= 0xFAFF)
        || (c >= 0xFE30 && c <= 0xFE4F)
        || (c >= 0xFF00 && c <= 0xFFEF);

    private static string Truncate(string s) => s.Length <= 60 ? s : s[..60] + "…";

    private static byte[] ReadAllLimited(Stream input)
    {
        using var buffer = new MemoryStream();
        byte[] chunk = new byte[81920];
        int read;
        while ((read = input.Read(chunk, 0, chunk.Length)) > 0)
        {
            if (buffer.Length + read > MaxInputBytes)
                throw new ConversionException(
                    $"Markdown 输入超过 {MaxInputBytes / (1024 * 1024)} MB 上限，已拒绝转换。");
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }
}

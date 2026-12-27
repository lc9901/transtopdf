using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Transtopdf.Core;

namespace Transtopdf.Docx;

internal static partial class DocxParser
{
    internal static List<BlockNode> ParseBlocks(XElement container, double defaultTabStop = 36)
    {
        var blocks = new List<BlockNode>();
        foreach (var child in container.Elements())
        {
            if (child.Name == W + "p")
                blocks.Add(ParseParagraph(child, defaultTabStop));
            else if (child.Name == W + "tbl")
                blocks.Add(ParseTable(child, defaultTabStop));
            else if (child.Name == W + "sdt")
            {
                var content = child.Element(W + "sdtContent");
                if (content is not null)
                    blocks.AddRange(ParseBlocks(content, defaultTabStop));
            }
            else if (child.Name == MC + "AlternateContent")
            {
                var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
                if (chosen is not null)
                    blocks.AddRange(ParseBlocks(chosen, defaultTabStop));
            }
            else if (child.Name == W + "customXml")
            {
                blocks.AddRange(ParseBlocks(child, defaultTabStop));
            }
        }
        return blocks;
    }

    private static ParagraphNode ParseParagraph(XElement p, double defaultTabStop)
    {
        var props = new ParagraphProperties { DefaultTabStop = defaultTabStop };
        var pPr = p.Element(W + "pPr");
        if (pPr is not null) ApplyParagraphXml(props, pPr);

        var inlines = new List<InlineNode>();
        var fieldStack = new Stack<FieldState>();
        ReadInlineChildren(p, props, inlines, fieldStack, defaultTabStop);
        return new ParagraphNode(props, inlines);
    }

    private sealed class FieldState
    {
        public StringBuilder Instruction { get; } = new();
        public List<InlineNode> Cached { get; } = new();
        public bool InResult { get; set; }
    }

    private static void ReadInlineChildren(
        XElement container,
        ParagraphProperties paragraphProperties,
        List<InlineNode> output,
        Stack<FieldState> fieldStack,
        double defaultTabStop)
    {
        foreach (var child in container.Elements())
        {
            if (child.Name == W + "pPr" || child.Name == W + "sectPr" ||
                child.Name == W + "bookmarkStart" || child.Name == W + "bookmarkEnd" ||
                child.Name == W + "proofErr" || child.Name == W + "permStart" || child.Name == W + "permEnd")
                continue;

            // 修订：接受插入，忽略删除
            if (child.Name == W + "del" || child.Name == W + "moveFrom") continue;
            if (child.Name == W + "ins" || child.Name == W + "moveTo")
            {
                ReadInlineChildren(child, paragraphProperties, output, fieldStack, defaultTabStop);
                continue;
            }

            if (child.Name == W + "fldChar")
            {
                string type = Attr(child, "fldCharType") ?? "";
                if (type == "begin")
                    fieldStack.Push(new FieldState());
                else if (type == "separate" && fieldStack.Count > 0)
                    fieldStack.Peek().InResult = true;
                else if (type == "end" && fieldStack.Count > 0)
                {
                    var state = fieldStack.Pop();
                    var node = new FieldNode(state.Instruction.ToString().Trim(), state.Cached);
                    AppendInline(output, fieldStack, node);
                }
                continue;
            }

            if (child.Name == W + "instrText")
            {
                if (fieldStack.Count > 0 && !fieldStack.Peek().InResult)
                    fieldStack.Peek().Instruction.Append(child.Value);
                continue;
            }

            if (child.Name == W + "fldSimple")
            {
                string instr = Attr(child, "instr") ?? "";
                var cached = new List<InlineNode>();
                var nested = new Stack<FieldState>();
                ReadInlineChildren(child, paragraphProperties, cached, nested, defaultTabStop);
                AppendInline(output, fieldStack, new FieldNode(instr.Trim(), cached));
                continue;
            }

            if (child.Name == W + "sdt")
            {
                var content = child.Element(W + "sdtContent");
                if (content is not null)
                    ReadInlineChildren(content, paragraphProperties, output, fieldStack, defaultTabStop);
                continue;
            }

            if (child.Name == MC + "AlternateContent")
            {
                // 硬事实：只能取一份，优先 mc:Choice
                var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
                if (chosen is not null)
                    ReadInlineChildren(chosen, paragraphProperties, output, fieldStack, defaultTabStop);
                continue;
            }

            if (child.Name == W + "hyperlink" || child.Name == W + "smartTag" || child.Name == W + "customXml")
            {
                ReadInlineChildren(child, paragraphProperties, output, fieldStack, defaultTabStop);
                continue;
            }

            if (child.Name == W + "r")
            {
                foreach (var inline in ParseRun(child))
                    AppendInline(output, fieldStack, inline);
                continue;
            }

            // 其余未知元素（如 m:oMath、w:object 等）按占位处理，确保不静默丢失
            AppendInline(output, fieldStack, new UnsupportedObjectNode(child.Name.LocalName));
        }
    }

    private static void AppendInline(List<InlineNode> output, Stack<FieldState> fieldStack, InlineNode node)
    {
        if (fieldStack.Count == 0)
            output.Add(node);
        else if (fieldStack.Peek().InResult)
            fieldStack.Peek().Cached.Add(node);
    }

    private static List<InlineNode> ParseRun(XElement r)
    {
        var props = new RunProperties();
        var rPr = r.Element(W + "rPr");
        if (rPr is not null) ApplyRunXml(props, rPr);

        var result = new List<InlineNode>();
        foreach (var child in r.Elements())
        {
            if (child.Name == W + "rPr" || child.Name == W + "rPrChange") continue;
            if (child.Name == W + "t")
                result.Add(new RunNode(props, child.Value));
            else if (child.Name == W + "tab")
                result.Add(new TabNode(props));
            else if (child.Name == W + "br")
                result.Add(new BreakNode(props, Attr(child, "type") == "page"));
            else if (child.Name == W + "cr")
                result.Add(new BreakNode(props, false));
            else if (child.Name == W + "noBreakHyphen")
                result.Add(new RunNode(props, "-"));
            else if (child.Name == W + "softHyphen")
                result.Add(new RunNode(props, "\u00AD"));
            else if (child.Name == W + "sym" || child.Name == W + "footnoteReference" || child.Name == W + "endnoteReference")
                continue; // 二期：符号与脚注尾注
            else if (child.Name == W + "drawing" || child.Name == W + "pict" || child.Name == W + "object")
                result.Add(new UnsupportedObjectNode(child.Name.LocalName));
            else if (child.Name == MC + "AlternateContent")
            {
                var chosen = child.Element(MC + "Choice") ?? child.Element(MC + "Fallback");
                if (chosen is not null)
                    result.AddRange(ParseRun(chosen));
            }
        }
        return result;
    }

    private static TableNode ParseTable(XElement tbl, double defaultTabStop)
    {
        var props = new TableProperties();
        var tblPr = tbl.Element(W + "tblPr");
        if (tblPr is not null)
        {
            props.StyleId = Attr(tblPr.Element(W + "tblStyle"), "val");
            props.Width = TwipsToPt(Attr(tblPr.Element(W + "tblW"), "w"));
            props.LeftIndent = TwipsToPt(Attr(tblPr.Element(W + "tblInd"), "w"));
            if (tblPr.Element(W + "tblBorders") is { } borders)
                ApplyBorders(props.Borders, borders);
            if (tblPr.Element(W + "tblCellMar") is { } mar)
            {
                if (Attr(mar.Element(W + "left"), "w") is { } l) props.CellMarginLeft = TwipsToPt(l);
                if (Attr(mar.Element(W + "right"), "w") is { } rr) props.CellMarginRight = TwipsToPt(rr);
                if (Attr(mar.Element(W + "top"), "w") is { } t) props.CellMarginTop = TwipsToPt(t);
                if (Attr(mar.Element(W + "bottom"), "w") is { } b) props.CellMarginBottom = TwipsToPt(b);
            }
        }

        var grid = tbl.Element(W + "tblGrid");
        if (grid is not null)
            props.ColumnWidths = grid.Elements(W + "gridCol")
                .Select(c => TwipsToPt(Attr(c, "w")))
                .ToArray();

        var rows = new List<TableRowNode>();
        foreach (var tr in tbl.Elements(W + "tr"))
        {
            var row = new TableRowNode();
            if (tr.Element(W + "trPr") is { } trPr)
            {
                row.IsHeader = trPr.Element(W + "tblHeader") is not null;
                row.CantSplit = trPr.Element(W + "cantSplit") is not null;
                if (trPr.Element(W + "trHeight") is { } h)
                {
                    row.Height = TwipsToPt(Attr(h, "val"));
                    row.HeightExact = Attr(h, "hRule") == "exact";
                }
            }
            foreach (var tc in tr.Elements(W + "tc"))
                row.Cells.Add(ParseTableCell(tc, defaultTabStop));
            rows.Add(row);
        }
        return new TableNode(props, rows);
    }

    private static TableCellNode ParseTableCell(XElement tc, double defaultTabStop)
    {
        var cell = new TableCellNode();
        var tcPr = tc.Element(W + "tcPr");
        if (tcPr is not null)
        {
            if (Attr(tcPr.Element(W + "gridSpan"), "val") is { } span &&
                int.TryParse(span, NumberStyles.Integer, Inv, out int s) && s > 0)
                cell.GridSpan = s;
            var vMerge = tcPr.Element(W + "vMerge");
            if (vMerge is not null && Attr(vMerge, "val") != "restart")
                cell.IsVMergeContinue = true;
            if (tcPr.Element(W + "tcW") is { } tcW &&
                double.TryParse(Attr(tcW, "w"), NumberStyles.Float, Inv, out double w))
                cell.Width = w / 20.0;
            if (tcPr.Element(W + "shd") is { } shd)
                cell.Shading = ParseHexColor(Attr(shd, "fill"));
            if (tcPr.Element(W + "tcBorders") is { } borders)
            {
                cell.Borders = new TableBorders();
                ApplyBorders(cell.Borders, borders);
            }
            if (tcPr.Element(W + "tcMar") is { } mar)
            {
                if (Attr(mar.Element(W + "left"), "w") is { } l) cell.MarginLeft = TwipsToPt(l);
                if (Attr(mar.Element(W + "right"), "w") is { } rr) cell.MarginRight = TwipsToPt(rr);
                if (Attr(mar.Element(W + "top"), "w") is { } t) cell.MarginTop = TwipsToPt(t);
                if (Attr(mar.Element(W + "bottom"), "w") is { } b) cell.MarginBottom = TwipsToPt(b);
            }
        }
        cell.Blocks = ParseBlocks(tc, defaultTabStop);
        return cell;
    }

    private static void ApplyBorders(TableBorders target, XElement borders)
    {
        target.Top = ParseBorder(borders.Element(W + "top"));
        target.Bottom = ParseBorder(borders.Element(W + "bottom"));
        target.Left = ParseBorder(borders.Element(W + "left"));
        target.Right = ParseBorder(borders.Element(W + "right"));
        target.InsideH = ParseBorder(borders.Element(W + "insideH"));
        target.InsideV = ParseBorder(borders.Element(W + "insideV"));
    }

    private static BorderInfo ParseBorder(XElement? element)
    {
        if (element is null) return new BorderInfo(false, PdfColor.Black, 0.5);
        string val = Attr(element, "val") ?? "single";
        if (val == "none" || val == "nil") return new BorderInfo(false, PdfColor.Black, 0.5);
        double width = double.TryParse(Attr(element, "sz"), NumberStyles.Float, Inv, out double sz)
            ? Math.Max(0.25, sz / 8.0) : 0.5;
        var color = ParseHexColor(Attr(element, "color")) ?? PdfColor.Black;
        return new BorderInfo(true, color, width);
    }
}

using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly HashSet<XName> PropertyOrRunElements = [W + "pPr", W + "rPr", W + "r"];
    private static readonly HashSet<XName> PropertyElements = [W + "pPr", W + "rPr"];

    private readonly record struct GridSlot(int Span, int Group);

    private readonly record struct OpenCell(XElement Cell, int Span, int Group);

    /// <summary>The row being written and the vertically merged cells it can extend.</summary>
    private sealed class RowContext(int index, int group, int column, Dictionary<int, OpenCell> above)
    {
        public int Index { get; } = index;
        public bool Header => Group == 0;
        public int Group { get; } = group;
        public int Column { get; set; } = column;
        public string? RowHeaderId { get; set; }
        public XElement Element { get; } = new("tr");
        public Dictionary<int, OpenCell> Above { get; } = above;
        public Dictionary<int, OpenCell> Next { get; } = [];
    }

    private static MergeKind MergeKindOf(XElement? merge)
    {
        if (merge is null) return MergeKind.None;
        return Val(merge) switch
        {
            null or "continue" => MergeKind.Continue,
            "restart" => MergeKind.Restart,
            _ => MergeKind.Invalid
        };
    }

    private List<List<XElement>> LogicalCells(TableState state, XElement row)
    {
        var groups = new List<List<XElement>>();
        bool merging = false;
        foreach (var cell in Cells(row))
        {
            var merge = MergeKindOf(cell.Element(W + "tcPr")?.Element(W + "hMerge"));
            if (merge == MergeKind.Continue && merging)
            {
                groups[^1].Add(cell);
                continue;
            }
            ReportHorizontalMergeProblem(state, cell, merge);
            groups.Add([cell]);
            merging = merge == MergeKind.Restart;
        }
        return groups;
    }

    private void ReportHorizontalMergeProblem(TableState state, XElement cell, MergeKind merge)
    {
        if (merge == MergeKind.Continue) Warn("TABLE_MERGE_INVALID", "Horizontal merge has no matching preceding cell.", cell);
        else if (merge == MergeKind.Invalid) Warn("TABLE_MERGE_INVALID", "Invalid horizontal merge value was ignored.", cell);
        else return;
        state.Rectangular = false;
    }

    private void ResolveVerticalMerges(TableState state)
    {
        var previous = new Dictionary<int, GridSlot>();
        for (int rowIndex = 0; rowIndex < state.Rows.Count; rowIndex++)
            previous = ResolveRowMerges(state, rowIndex, previous);
    }

    private Dictionary<int, GridSlot> ResolveRowMerges(TableState state, int rowIndex, Dictionary<int, GridSlot> previous)
    {
        var row = state.Rows[rowIndex];
        int group = state.GroupOf(rowIndex);
        int column = state.Before[row];
        var next = new Dictionary<int, GridSlot>();
        foreach (var logicalCell in state.LogicalRows[row])
        {
            var slot = new GridSlot(state.SpanOf(logicalCell), group);
            var merge = LogicalMergeState(state, logicalCell);
            state.MergeStates[logicalCell] = merge;
            if (merge == MergeKind.Continue && previous.GetValueOrDefault(column, new(-1, -1)) != slot) state.Rectangular = false;
            if (merge != MergeKind.None) next[column] = slot;
            column += slot.Span;
        }
        return next;
    }

    private MergeKind LogicalMergeState(TableState state, List<XElement> logicalCell)
    {
        var states = logicalCell.Select(cell => VerticalMergeState(state, cell)).Distinct().ToList();
        if (states.Count == 1) return states[0];
        Warn("TABLE_MERGE_COMPLEX", "Inconsistent vertical merges in a horizontal span require manual review.", logicalCell[0]);
        state.Rectangular = false;
        return MergeKind.None;
    }

    private MergeKind VerticalMergeState(TableState state, XElement cell)
    {
        var merge = MergeKindOf(cell.Element(W + "tcPr")?.Element(W + "vMerge"));
        if (merge != MergeKind.Invalid) return merge;
        Warn("TABLE_MERGE_INVALID", "Invalid vertical merge value was ignored.", cell);
        state.Rectangular = false;
        return MergeKind.None;
    }

    private XElement[] RenderTableRows(TableState state)
    {
        XElement[] sections = [new("thead"), new("tbody"), new("tfoot")];
        var above = new Dictionary<int, OpenCell>();
        for (int rowIndex = 0; rowIndex < state.Rows.Count; rowIndex++)
        {
            var row = new RowContext(rowIndex, state.GroupOf(rowIndex), state.Before[state.Rows[rowIndex]], above);
            RenderTableRow(state, row);
            sections[row.Group].Add(row.Element);
            above = row.Next;
        }
        return sections;
    }

    private void RenderTableRow(TableState state, RowContext row)
    {
        if (row.Column > 0)
            row.Element.Add(new XElement("td", new XAttribute("colspan", row.Column), new XAttribute("aria-hidden", "true")));
        foreach (var logicalCell in state.LogicalRows[state.Rows[row.Index]])
        {
            int span = state.SpanOf(logicalCell);
            if (!TryExtendVerticalMerge(state, row, logicalCell, span)) RenderTableCell(state, row, logicalCell, span);
            row.Column += span;
        }
    }

    private bool TryExtendVerticalMerge(TableState state, RowContext row, List<XElement> logicalCell, int span)
    {
        if (state.MergeStates[logicalCell] != MergeKind.Continue) return false;
        if (!row.Above.TryGetValue(row.Column, out var above) || (above.Span, above.Group) != (span, row.Group))
        {
            Warn("TABLE_MERGE_INVALID", "Vertical merge has no matching preceding cell.", logicalCell[0]);
            return false;
        }
        above.Cell.SetAttributeValue("rowspan", Int((string?)above.Cell.Attribute("rowspan"), 1) + 1);
        foreach (var part in logicalCell) PreserveContinuation(above.Cell, part);
        if (IsRowHeaderCell(state, row)) row.RowHeaderId = (string?)above.Cell.Attribute("id");
        row.Next[row.Column] = above;
        return true;
    }

    private static bool IsRowHeaderCell(TableState state, RowContext row) => !row.Header && state.RowHeaders && row.Column == 0;

    private void RenderTableCell(TableState state, RowContext row, List<XElement> logicalCell, int span)
    {
        bool headerCell = row.Header || IsRowHeaderCell(state, row);
        var td = new XElement(headerCell ? "th" : "td");
        if (headerCell) ConfigureHeaderCell(state, row, td, span);
        else if (state.Rectangular) AssociateHeaders(state, row, td, span);
        if (span > 1) td.SetAttributeValue("colspan", span);
        if (state.MergeStates[logicalCell] != MergeKind.None) row.Next[row.Column] = new OpenCell(td, span, row.Group);
        RenderBlocks(td, CellBlocks(logicalCell[0]));
        foreach (var part in logicalCell.Skip(1)) PreserveContinuation(td, part);
        row.Element.Add(td);
    }

    private void ConfigureHeaderCell(TableState state, RowContext row, XElement th, int span)
    {
        if (!row.Header || span == 1) th.SetAttributeValue("scope", row.Header ? "col" : "row");
        if (!state.Rectangular) return;
        string id = ReserveId($"docx-t{state.Number}-h{++state.HeaderNumber}");
        th.SetAttributeValue("id", id);
        if (row.Header) state.ColumnHeaders.Add((row.Column, row.Column + span, id));
        else row.RowHeaderId = id;
    }

    private static void AssociateHeaders(TableState state, RowContext row, XElement td, int span)
    {
        var headers = state.ColumnHeaders.Where(h => h.Start < row.Column + span && h.End > row.Column).Select(h => h.Id).ToList();
        if (row.RowHeaderId is not null) headers.Add(row.RowHeaderId);
        if (headers.Count > 0) td.SetAttributeValue("headers", string.Join(" ", headers));
    }

    private static List<XElement> CellBlocks(XElement cell) => cell.Elements().Where(e => e.Name != W + "tcPr").ToList();

    private void PreserveContinuation(XElement target, XElement cell)
    {
        if (!HasCellContent(cell)) return;
        Warn("TABLE_MERGE_CONTENT", "Content in a continuation cell was preserved in the merged cell.", cell);
        RenderBlocks(target, CellBlocks(cell));
    }

    private static bool HasCellContent(XElement cell) =>
        cell.Elements().Any(block => block.Name != W + "tcPr" && (block.Name != W + "p" || HasParagraphContent(block)));

    private static bool HasParagraphContent(XElement paragraph) => paragraph.Descendants().Any(e => IsContentElement(e, paragraph));

    private static bool IsContentElement(XElement element, XElement paragraph) =>
        !element.Ancestors().TakeWhile(a => a != paragraph).Any(a => PropertyElements.Contains(a.Name)) &&
        !PropertyOrRunElements.Contains(element.Name) &&
        (element.Name != W + "t" || element.Value.Length > 0);
}

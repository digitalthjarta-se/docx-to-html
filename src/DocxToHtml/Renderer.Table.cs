using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly Regex TotalLabel = new(@"^(total|sum|subtotal)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private enum MergeKind { None, Restart, Continue, Invalid }

    /// <summary>Per-table analysis shared by the grid, section and row rendering steps.</summary>
    private sealed class TableState(XElement element, int number)
    {
        public XElement Element { get; } = element;
        public int Number { get; } = number;
        public List<XElement> Rows { get; } = element.Elements(W + "tr").ToList();
        public Dictionary<XElement, int> CellSpans { get; set; } = [];
        public Dictionary<XElement, int> Before { get; set; } = [];
        public bool ValidGrid { get; set; } = true;
        public bool Rectangular { get; set; }
        public int HeaderRows { get; set; }
        public int FooterRows { get; set; }
        public bool RowHeaders { get; set; }
        public Dictionary<XElement, List<List<XElement>>> LogicalRows { get; set; } = [];
        public Dictionary<List<XElement>, MergeKind> MergeStates { get; } = [];
        public List<(int Start, int End, string Id)> ColumnHeaders { get; } = [];
        public int HeaderNumber { get; set; }

        public int GroupOf(int rowIndex) => rowIndex < HeaderRows ? 0 : rowIndex >= Rows.Count - FooterRows ? 2 : 1;

        public int SpanOf(List<XElement> logicalCell) => logicalCell.Sum(cell => CellSpans[cell]);
    }

    private XElement Table(XElement table)
    {
        var result = new XElement("table");
        var caption = Val(table.Element(W + "tblPr")?.Element(W + "tblCaption"));
        if (!string.IsNullOrWhiteSpace(caption)) result.Add(new XElement("caption", caption));
        ReportTableStyle(table);
        AddStyleClass(result, Val(table.Element(W + "tblPr")?.Element(W + "tblStyle")));
        var state = new TableState(table, ++tableCount);
        MeasureGrid(state);
        ResolveTableSections(state);
        state.LogicalRows = state.Rows.ToDictionary(row => row, row => LogicalCells(state, row));
        ResolveVerticalMerges(state);
        var sections = RenderTableRows(state);
        if (HasUnreliableHeaders(state, sections[0]))
            Warn("TABLE_COMPLEX_HEADERS", "Irregular table grid prevents reliable header associations.", table);
        result.Add(sections.Where(section => section.HasElements));
        return result;
    }

    private static bool HasUnreliableHeaders(TableState state, XElement head) => !state.Rectangular && (head.HasElements || state.RowHeaders);

    private void ReportTableStyle(XElement table)
    {
        var properties = table.Element(W + "tblPr");
        var styleId = Val(properties?.Element(W + "tblStyle"));
        if (styleId is null) return;
        if (!styles.ContainsKey(styleId))
        {
            Warn("STYLE_MISSING", "Referenced table style is missing.", table);
            return;
        }
        var look = new TableLook(properties?.Element(W + "tblLook"));
        var types = StyleChain(styleId, table).SelectMany(style => style.Elements(W + "tblStylePr")).Select(s => (string?)s.Attribute(W + "type"));
        if (!types.All(look.CanResolve))
            Warn("TABLE_STYLE_PARTIAL", "Some conditional table style formatting could not be resolved.", table);
    }

    private void MeasureGrid(TableState state)
    {
        var rows = state.Rows;
        state.CellSpans = rows.SelectMany(Cells).ToDictionary(cell => cell, cell => GridValue(state, cell.Element(W + "tcPr")?.Element(W + "gridSpan"), 1, 1));
        state.Before = rows.ToDictionary(row => row, row => GridValue(state, row.Element(W + "trPr")?.Element(W + "gridBefore"), 0, 0));
        var widths = rows.Select(row => RowWidth(state, row)).ToList();
        state.Rectangular = state.ValidGrid && widths.Count > 0 && widths.Distinct().Count() == 1;
    }

    private int RowWidth(TableState state, XElement row)
    {
        long width = state.Before[row] + (long)GridValue(state, row.Element(W + "trPr")?.Element(W + "gridAfter"), 0, 0);
        width += Cells(row).Sum(cell => (long)state.CellSpans[cell]);
        if (width > options.MaxTableColumns) throw new InvalidDataException("Table column limit exceeded.");
        return (int)width;
    }

    private int GridValue(TableState state, XElement? element, int fallback, int minimum)
    {
        if (element is null) return fallback;
        if (!int.TryParse(Val(element), NumberStyles.None, CultureInfo.InvariantCulture, out int value) || value < minimum)
        {
            Warn("TABLE_GRID_INVALID", "Invalid table grid value was replaced with a safe default.", element);
            state.ValidGrid = false;
            return fallback;
        }
        if (value > options.MaxTableColumns) throw new InvalidDataException("Table column limit exceeded.");
        return value;
    }

    private void ResolveTableSections(TableState state)
    {
        var mapping = TableMappingFor(state);
        state.HeaderRows = HeaderRowCount(state.Rows, mapping);
        state.FooterRows = FooterRowCount(state.Rows, mapping);
        if (state.HeaderRows + state.FooterRows > state.Rows.Count) throw new ArgumentException("Mapped table headers and footers overlap.");
        state.RowHeaders = UsesRowHeaders(state, mapping);
    }

    private TableMapping? TableMappingFor(TableState state)
    {
        TableMapping? mapping = null;
        options.TableMappings?.TryGetValue(state.Number, out mapping);
        if (mapping is not null && !FitsTable(mapping, state.Rows.Count))
            throw new ArgumentOutOfRangeException(nameof(options), "Table mapping row counts must be within the table.");
        return mapping;
    }

    private static bool FitsTable(TableMapping mapping, int rowCount) =>
        IsRowCountWithin(mapping.HeaderRows, rowCount) && IsRowCountWithin(mapping.FooterRows, rowCount);

    private static bool IsRowCountWithin(int? count, int rowCount) => count is null || (count >= 0 && count <= rowCount);

    private int HeaderRowCount(List<XElement> rows, TableMapping? mapping)
    {
        int explicitHeaders = rows.TakeWhile(row => IsOn(row.Element(W + "trPr")?.Element(W + "tblHeader"))).Count();
        bool inferred = mapping?.HeaderRows is null && InfersHeaderRow(rows);
        if (inferred) Warn("TABLE_HEADER_INFERRED", "A uniformly bold, short first row distinct from data rows was treated as column headers.", rows[0]);
        return Math.Max(explicitHeaders, mapping?.HeaderRows ?? (inferred ? 1 : 0));
    }

    private bool InfersHeaderRow(List<XElement> rows)
    {
        if (!options.InferTableSemantics || rows.Count < 2) return false;
        if (rows[0].Element(W + "trPr")?.Element(W + "tblHeader") is not null) return false;
        var first = Cells(rows[0]);
        return first.Count >= 2 && first.All(BoldCell) && rows.Skip(1).SelectMany(Cells).Any(cell => !BoldCell(cell)) &&
            first.All(cell => PlainText(cell).Trim().Length is > 0 and <= 80);
    }

    private int FooterRowCount(List<XElement> rows, TableMapping? mapping)
    {
        if (mapping?.FooterRows is { } mapped) return mapped;
        if (!InfersFooterRow(rows)) return 0;
        Warn("TABLE_FOOTER_INFERRED", "A visually distinct total row was treated as a footer.", rows[^1]);
        return 1;
    }

    private bool InfersFooterRow(List<XElement> rows)
    {
        if (!options.InferTableSemantics || rows.Count < 3) return false;
        var last = Cells(rows[^1]);
        return last.Any(cell => TotalLabel.IsMatch(PlainText(cell).Trim())) && last.Any(BoldCell) &&
            rows.Skip(1).SkipLast(1).SelectMany(Cells).Any(cell => !BoldCell(cell));
    }

    private bool UsesRowHeaders(TableState state, TableMapping? mapping)
    {
        if (mapping?.FirstColumnHeaders is { } mapped) return mapped;
        if (!InfersRowHeaders(state.Rows, state.HeaderRows)) return false;
        Warn("TABLE_ROW_HEADER_INFERRED", "Bold first-column cells distinct from data cells were treated as row headers.", state.Element);
        return true;
    }

    private bool InfersRowHeaders(List<XElement> rows, int headerRows)
    {
        if (!options.InferTableSemantics || rows.Count < 2) return false;
        if (!rows.All(row => Cells(row).Count >= 2)) return false;
        var body = rows.Skip(headerRows).ToList();
        return body.All(row => BoldCell(Cells(row)[0])) && body.SelectMany(row => Cells(row).Skip(1)).Any(cell => !BoldCell(cell));
    }

    private bool BoldCell(XElement cell)
    {
        var runs = cell.Descendants(W + "r").Where(HasVisibleText).ToList();
        return runs.Count > 0 && runs.All(IsBoldRun);
    }

    private static bool HasVisibleText(XElement run) => run.Descendants(W + "t").Any(t => !string.IsNullOrWhiteSpace(t.Value));

    private bool IsBoldRun(XElement run) => run.Ancestors(W + "p").FirstOrDefault() is { } p && IsOn(RunProperty(run, p, "b"));
}

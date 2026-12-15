using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class TableMergeTests
{
    [Fact]
    public void TableSpansPreserveContinuationTextAndUncertainCellsRemainData()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("A") + "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/></w:tcPr>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(table.Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\">"));
        var doc = Html(result.Html);
        Assert.Empty(doc.QuerySelectorAll("th"));
        Assert.Equal("2", doc.QuerySelector("td")?.GetAttribute("colspan"));
        Assert.Equal("2", doc.QuerySelector("td")?.GetAttribute("rowspan"));
        Assert.Equal("AB", doc.QuerySelector("td")?.TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void InvalidTableSpansAreReportedAndGridLimitsAreEnforced()
    {
        var invalid = "<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"0\"/></w:tcPr>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var converter = new Converter();
        var result = converter.ConvertXml(Wrap(invalid));
        AssertDiagnostics(result, "TABLE_GRID_INVALID");
        Assert.Equal(2, Html(result.Html).QuerySelectorAll("td").Length);
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(Wrap(invalid), options: new() { MaxTableColumns = 1 }));
    }

    [Fact]
    public void InvalidVerticalMergeRetainsTextAndIsDiagnosed()
    {
        var xml = Wrap("<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + P("kept") + "</w:tc></w:tr></w:tbl>");
        var result = new Converter().ConvertXml(xml);
        Assert.Equal("kept", Html(result.Html).QuerySelector("td")?.TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_INVALID");
    }

    [Fact]
    public void LegacyHorizontalMergesPreserveCellContentAndHeaderAssociations()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/></w:tcPr>" + P("Group") + "</w:tc><w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("Name") + "</w:tc></w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")));
        var doc = Html(result.Html);
        Assert.Single(doc.QuerySelectorAll("thead th"));
        var header = doc.QuerySelector("thead th")!;
        Assert.Equal("2", header.GetAttribute("colspan"));
        Assert.Equal("GroupName", header.TextContent);
        Assert.All(doc.QuerySelectorAll("tbody td"), td => Assert.Equal(header.Id, td.GetAttribute("headers")));
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void CombinedHorizontalAndVerticalMergesUseOneLogicalCell(Context context)
    {
        string Cell(string horizontal, string vertical, string text) => $"<w:tc><w:tcPr><w:hMerge{(horizontal == "restart" ? " w:val=\"restart\"" : "")}/><w:vMerge{(vertical == "restart" ? " w:val=\"restart\"" : "")}/></w:tcPr>{P(text)}</w:tc>";
        var table = "<w:tbl><w:tr>" + Cell("restart", "restart", "A") + Cell("continue", "restart", "") + "</w:tr><w:tr>" + Cell("restart", "continue", "") + Cell("continue", "continue", "B") + "</w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, table)));
        var cells = Html(result.Html).QuerySelectorAll("td");
        Assert.Single(cells);
        Assert.Equal("2", cells[0].GetAttribute("colspan"));
        Assert.Equal("2", cells[0].GetAttribute("rowspan"));
        Assert.Equal("AB", cells[0].TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void InconsistentCombinedMergesAreReportedWithoutLosingContent()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("A") + "</w:tc>" +
            "<w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("B") + "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge/></w:tcPr>" + P("C") +
            "</w:tc><w:tc><w:tcPr><w:hMerge/><w:vMerge/></w:tcPr>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var cells = Html(result.Html).QuerySelectorAll("td");
        Assert.Equal(2, cells.Length);
        Assert.Equal("AB", cells[0].TextContent);
        Assert.Equal("CD", cells[1].TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_COMPLEX", "TABLE_MERGE_INVALID");
    }

    [Fact]
    public void NestedTableInMergeContinuationIsPreserved()
    {
        var nested = "<w:tbl><w:tr><w:tc>" + P("nested") + "</w:tc></w:tr></w:tbl>";
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("outer") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + nested + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = Html(result.Html);
        Assert.Equal("nested", doc.QuerySelector("td > table td")?.TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void NonTextContentInMergeContinuationIsPreserved()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("start") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:br w:type=\"page\"/></w:r></w:p></w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = Html(result.Html);
        Assert.NotNull(doc.QuerySelector("td [data-docx-break=page]"));
        AssertDiagnostics(result, "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void CombinedMergedHeadersAssociateWithEveryCoveredDataColumn()
    {
        string Header(string horizontal, string vertical) => $"<w:tc><w:tcPr><w:hMerge w:val=\"{horizontal}\"/><w:vMerge w:val=\"{vertical}\"/></w:tcPr>{P(horizontal == "restart" && vertical == "restart" ? "Group" : "")}</w:tc>";
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr>" + Header("restart", "restart") + Header("continue", "restart") +
            "</w:tr><w:tr><w:trPr><w:tblHeader/></w:trPr>" + Header("restart", "continue") + Header("continue", "continue") +
            "</w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = Html(result.Html);
        var header = Assert.Single(doc.QuerySelectorAll("thead th"));
        Assert.Equal("2", header.GetAttribute("colspan"));
        Assert.Equal("2", header.GetAttribute("rowspan"));
        Assert.All(doc.QuerySelectorAll("tbody td"), cell => Assert.Equal(header.Id, cell.GetAttribute("headers")));
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void InconsistentMergedHeadersDoNotInventHeaderAssociations(Context context)
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("Header") +
            "</w:tc><w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("More") + "</w:tc></w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, table)));
        var doc = Html(result.Html);
        Assert.All(doc.QuerySelectorAll("tbody td"), cell => Assert.Null(cell.GetAttribute("headers")));
        AssertDiagnostics(result, "TABLE_MERGE_COMPLEX", "TABLE_COMPLEX_HEADERS");
    }

    [Fact]
    public void VerticalMergeDoesNotCrossTableRowGroups()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("header") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + P("body") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = Html(result.Html);
        Assert.Null(doc.QuerySelector("thead th")?.GetAttribute("rowspan"));
        Assert.Equal("body", doc.QuerySelector("tbody td")?.TextContent);
        AssertDiagnostics(result, "TABLE_MERGE_INVALID");
    }
}

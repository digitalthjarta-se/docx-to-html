using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class TableHeaderTests
{
    [Fact]
    public void ExplicitTableHeaderIsNotInferredFromPosition()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("Header") + "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>";
        var doc = Html(new Converter().ConvertXml(Wrap(P("before") + table + P("after"))).Html);
        Assert.Equal("Header", doc.QuerySelector("thead th")?.TextContent);
        Assert.Equal("col", doc.QuerySelector("thead th")?.GetAttribute("scope"));
        Assert.Equal("Data", doc.QuerySelector("tbody td")?.TextContent);
    }

    [Fact]
    public void IrregularTableHeadersAreReportedWithoutInventingAssociations()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") +
            "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")));
        var doc = Html(result.Html);
        Assert.Null(doc.QuerySelector("tbody td")?.GetAttribute("headers"));
        AssertDiagnostics(result, "TABLE_COMPLEX_HEADERS");
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void ContextualTableHeaderInferenceRequiresDistinctEvidence(Context context)
    {
        string Cell(string text, bool bold) => $"<w:tc><w:p><w:r>{(bold ? "<w:rPr><w:b/></w:rPr>" : "")}<w:t>{text}</w:t></w:r></w:p></w:tc>";
        string Table(bool bold) => $"<w:tbl><w:tr>{Cell("Name", bold)}{Cell("Count", bold)}</w:tr><w:tr>{Cell("Items", false)}{Cell("4", false)}</w:tr></w:tbl>";
        var converter = new Converter();
        var inferred = converter.ConvertXml(Wrap(Surround(context, Table(true))));
        Assert.Equal(2, Html(inferred.Html).QuerySelectorAll("thead th").Length);
        AssertDiagnostics(inferred, "TABLE_HEADER_INFERRED");
        Assert.Empty(Html(converter.ConvertXml(Wrap(Table(false))).Html).QuerySelectorAll("th"));
        Assert.Empty(Html(converter.ConvertXml(Wrap(Table(true)), options: new() { InferTableSemantics = false }).Html).QuerySelectorAll("th"));
        var singleRow = $"<w:tbl><w:tr>{Cell("Emphasized", true)}{Cell("Data", true)}</w:tr></w:tbl>";
        Assert.Empty(Html(converter.ConvertXml(Wrap(singleRow)).Html).QuerySelectorAll("th"));
    }

    [Theory]
    [InlineData("1", true)]
    [InlineData("0", false)]
    public void ConditionalTableStyleFormattingFollowsTableLook(string enabled, bool inferredHeader)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"table\" w:styleId=\"Table\"><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>";
        var table = $"<w:tbl><w:tblPr><w:tblStyle w:val=\"Table\"/><w:tblLook w:firstRow=\"{enabled}\"/></w:tblPr><w:tr><w:tc>{P("Name")}</w:tc><w:tc>{P("Count")}</w:tc></w:tr><w:tr><w:tc>{P("Value")}</w:tc><w:tc>{P("1")}</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")), [Part("word/styles.xml", styles)]);
        var doc = Html(result.Html);
        Assert.Equal(inferredHeader, doc.QuerySelector("thead") is not null);
    }

    [Fact]
    public void UnsupportedConditionalTableStyleIsReported()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"table\" w:styleId=\"Table\"><w:tblStylePr w:type=\"band1Horz\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>";
        var xml = Wrap("<w:tbl><w:tblPr><w:tblStyle w:val=\"Table\"/></w:tblPr><w:tr><w:tc>" + P("Text") + "</w:tc></w:tr></w:tbl>");
        var result = new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]);
        AssertDiagnostics(result, "TABLE_STYLE_PARTIAL");
    }

    [Fact]
    public void MappedComplexHeadersAndFooterHaveAssociations()
    {
        string Cell(string text, int span = 1) => $"<w:tc><w:tcPr><w:gridSpan w:val=\"{span}\"/></w:tcPr>{P(text)}</w:tc>";
        var table = $"<w:tbl><w:tr>{Cell("Group", 2)}</w:tr><w:tr>{Cell("A")}{Cell("B")}</w:tr><w:tr>{Cell("one")}{Cell("two")}</w:tr><w:tr>{Cell("sum")}{Cell("3")}</w:tr></w:tbl>";
        var options = new ConversionOptions { InferTableSemantics = false, TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 2, FooterRows: 1) } };
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")), options: options);
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("thead tr").Length);
        Assert.Equal(1, doc.QuerySelectorAll("tfoot tr").Length);
        var group = doc.QuerySelector("thead tr:first-child th")!;
        var leaf = doc.QuerySelector("thead tr:nth-child(2) th")!;
        var headers = doc.QuerySelector("tbody td")!.GetAttribute("headers")!.Split(' ');
        Assert.Contains(group.Id, headers);
        Assert.Contains(leaf.Id, headers);
    }

    [Fact]
    public void ExplicitHeaderWinsOverMappingAndInvalidMappingsFail()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("H") + "</w:tc></w:tr><w:tr><w:tc>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var converter = new Converter();
        var html = converter.ConvertXml(Wrap(table), options: new() { InferTableSemantics = false, TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 0) } }).Html;
        Assert.NotNull(Html(html).QuerySelector("thead th"));
        Assert.Throws<ArgumentException>(() => converter.ConvertXml(Wrap(table), options: new() { TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 2, FooterRows: 1) } }));
        Assert.Throws<ArgumentException>(() => converter.ConvertXml(Wrap(table), options: new() { TableMappings = new Dictionary<int, TableMapping> { [2] = new(HeaderRows: 1) } }));
    }

    [Fact]
    public void ExplicitTableCaptionIsPreservedWithoutInventingOne()
    {
        var body = "<w:tr><w:tc>" + P("D") + "</w:tc></w:tr>";
        var doc = Html(new Converter().ConvertXml(Wrap("<w:tbl><w:tblPr><w:tblCaption w:val=\"Inventory\"/></w:tblPr>" + body + "</w:tbl><w:tbl>" + body + "</w:tbl>")).Html);
        Assert.Equal("Inventory", doc.QuerySelector("table:first-child caption")?.TextContent);
        Assert.Null(doc.QuerySelector("table:last-child caption"));
    }

    [Fact]
    public void GeneratedHeaderIdsDoNotCollideWithBookmarks()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("H") + "</w:tc></w:tr><w:tr><w:tc>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var bookmark = "<w:p><w:bookmarkStart w:name=\"docx-t1-h1\" w:id=\"1\"/><w:r><w:t>Target</w:t></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(table + bookmark)).Html);
        Assert.NotEqual(doc.QuerySelector("th")!.Id, doc.QuerySelector("span[id]")!.Id);
        Assert.Equal(doc.QuerySelector("th")!.Id, doc.QuerySelector("td")!.GetAttribute("headers"));
    }

    [Fact]
    public void TableRowHeadersAndCorroboratedFooterAreRecognized()
    {
        string Cell(string text, bool bold = false) => $"<w:tc><w:p><w:r>{(bold ? "<w:rPr><w:b/></w:rPr>" : "")}<w:t>{text}</w:t></w:r></w:p></w:tc>";
        var header = "<w:tr><w:trPr><w:tblHeader/></w:trPr>" + Cell("Label") + Cell("Amount") + "</w:tr>";
        var row = "<w:tr>" + Cell("Widgets", true) + Cell("2") + "</w:tr>";
        var footer = "<w:tr>" + Cell("Total", true) + Cell("2") + "</w:tr>";
        var result = new Converter().ConvertXml(Wrap(P("before") + "<w:tbl>" + header + row + footer + "</w:tbl>" + P("after")));
        var doc = Html(result.Html);
        Assert.Equal("Widgets", doc.QuerySelector("tbody th[scope=row]")?.TextContent);
        Assert.Equal("Total", doc.QuerySelector("tfoot th")?.TextContent);
        var rowHead = doc.QuerySelector("tbody th")!.Id;
        Assert.Contains(rowHead!, doc.QuerySelector("tbody td")!.GetAttribute("headers")!.Split(' '));
        AssertDiagnostics(result, "TABLE_FOOTER_INFERRED");
        var withoutTotal = new Converter().ConvertXml(Wrap("<w:tbl>" + header + row + footer.Replace("Total", "Emphasis") + "</w:tbl>"));
        Assert.Empty(Html(withoutTotal.Html).QuerySelectorAll("tfoot"));
    }

    [Fact]
    public void NestedTablesRemainInsideTheirCells()
    {
        var nested = "<w:tbl><w:tr><w:tc>" + P("inner") + "</w:tc></w:tr></w:tbl>";
        var outer = "<w:tbl><w:tr><w:tc>" + P("outer") + nested + "</w:tc></w:tr></w:tbl>";
        var doc = Html(new Converter().ConvertXml(Wrap(P("before") + outer + P("after"))).Html);
        Assert.Equal("inner", doc.QuerySelector("table td table td")?.TextContent);
        Assert.Equal("after", doc.QuerySelector("body > p:last-child")?.TextContent);
    }
}

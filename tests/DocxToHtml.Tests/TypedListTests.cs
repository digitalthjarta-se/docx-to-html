using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class TypedListTests
{
    [Fact]
    public void TypedListsRequireASequence()
    {
        var result = new Converter().ConvertXml(Wrap(P("1. One") + P("2. Two") + P("3.14 is pi")));
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ol > li").Length);
        Assert.Contains("3.14 is pi", doc.QuerySelector("body > p")!.TextContent);
        AssertDiagnostics(result, "LIST_INFERRED");
    }

    [Fact]
    public void TypedMarkerMismatchAndIsolatedNumberRemainParagraphs()
    {
        var html = new Converter().ConvertXml(Wrap(P("1. One") + P("2) Two") + P("3.14 is pi"))).Html;
        var doc = Html(html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.Equal(3, doc.QuerySelectorAll("p").Length);
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void ConsecutiveDatesAreNotInferredAsNumberedLists(Context context)
    {
        var dates = P("1. January 2026") + P("2. January 2026") + P("3. 2. 2026") + P("4. 2. 2026");
        var result = new Converter().ConvertXml(Wrap(Surround(context, dates)));
        var doc = Html(result.Html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "LIST_INFERRED");
    }

    [Fact]
    public void ExplicitHeadingsAreNotReclassifiedAsTypedLists()
    {
        string Heading(string text) => $"<w:p><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(Heading("1. First") + Heading("2. Second"))).Html);
        Assert.Equal(2, doc.QuerySelectorAll("h2").Length);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
    }

    [Fact]
    public void TypedHyphensNeedACoherentRun()
    {
        var result = new Converter().ConvertXml(Wrap(P("- First") + P("- Second") + P("Normal") + P("- incidental")));
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ul > li").Length);
        Assert.Equal("- incidental", doc.QuerySelectorAll("body > p")[1].TextContent);
    }

    [Fact]
    public void IndentedContinuationParagraphAndTableStayInListItem()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var continuation = "<w:p><w:pPr><w:ind w:left=\"720\"/></w:pPr><w:r><w:t>Continuation</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tblPr><w:tblInd w:w=\"720\" w:type=\"dxa\"/></w:tblPr><w:tr><w:tc>" + P("Cell") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + item + continuation + table + P("after")), [Part("word/numbering.xml", numbers)]);
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ul > li > p").Length);
        Assert.Equal("Cell", doc.QuerySelector("ul > li > table td")?.TextContent);
        Assert.Equal("after", doc.QuerySelector("body > p:last-child")?.TextContent);
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == "LIST_CONTINUATION_INFERRED"));
        var noInference = new Converter().ConvertXml(Wrap(item + continuation + table), [Part("word/numbering.xml", numbers)], new() { InferListContinuations = false });
        Assert.Null(Html(noInference.Html).QuerySelector("li table"));
    }

    [Fact]
    public void UnindentedFollowingTableIsNotAbsorbedByList()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tr><w:tc>" + P("Cell") + "</w:tc></w:tr></w:tbl>";
        var doc = Html(new Converter().ConvertXml(Wrap(item + table), [Part("word/numbering.xml", numbers)]).Html);
        Assert.NotNull(doc.QuerySelector("body > table"));
        Assert.Null(doc.QuerySelector("li table"));
    }
}

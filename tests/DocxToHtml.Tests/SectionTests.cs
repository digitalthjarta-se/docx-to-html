using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class SectionTests
{
    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void ExplicitHeadingsSectionsAndBreaksSurviveContext(Context context)
    {
        var xml = Wrap((context == Context.Surrounded ? P("before") : "") + "<w:p><w:pPr><w:outlineLvl w:val=\"1\"/><w:sectPr><w:type w:val=\"continuous\"/></w:sectPr></w:pPr><w:r><w:t>Heading</w:t><w:br w:type=\"page\"/></w:r></w:p>" + P("after") + "<w:sectPr/>");
        var result = new Converter().ConvertXml(xml);
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal("Heading", doc.QuerySelector("h2")?.TextContent);
        Assert.NotNull(doc.QuerySelector("h2 [data-docx-break=page]"));
        Assert.Equal("after", doc.QuerySelectorAll("section")[1].TextContent);
    }

    [Fact]
    public void BreaksRemainValidInsideListsAndTableCells()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t><w:br w:type=\"page\"/><w:t>after</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t><w:br w:type=\"page\"/><w:t>after</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        var doc = Html(new Converter().ConvertXml(Wrap(item + table), [Part("word/numbering.xml", numbers)]).Html);
        Assert.NotNull(doc.QuerySelector("li p [data-docx-break=page]"));
        Assert.NotNull(doc.QuerySelector("td p [data-docx-break=page]"));
        Assert.Equal("Itemafter", doc.QuerySelector("li")?.TextContent);
        Assert.Equal("Cellafter", doc.QuerySelector("td")?.TextContent);
    }

    [Theory]
    [InlineData("continuous")]
    [InlineData("nextPage")]
    [InlineData("oddPage")]
    [InlineData("evenPage")]
    public void SectionTypesAndExplicitBreaksDoNotInventPages(string type)
    {
        var first = $"<w:p><w:pPr><w:pageBreakBefore/><w:sectPr><w:type w:val=\"{type}\"/></w:sectPr></w:pPr><w:r><w:t>First</w:t><w:lastRenderedPageBreak/></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(first + P("Second") + "<w:sectPr/>"));
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal(type, doc.QuerySelector("section")?.GetAttribute("data-docx-section-break"));
        Assert.Equal("true", doc.QuerySelector("p")?.GetAttribute("data-docx-page-break-before"));
        Assert.Empty(doc.QuerySelectorAll("[data-docx-break]"));
    }

    [Fact]
    public void TerminalSectionPropertiesDoNotCreateEmptySection()
    {
        var paragraph = "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Last</w:t></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(paragraph + "<w:sectPr/>")).Html);
        Assert.Single(doc.QuerySelectorAll("section"));
        Assert.Equal("Last", doc.QuerySelector("section")?.TextContent);
    }

    [Fact]
    public void SingleSectionBreakKindIsNotDiscarded()
    {
        var doc = Html(new Converter().ConvertXml(Wrap(P("Content") + "<w:sectPr><w:type w:val=\"oddPage\"/></w:sectPr>")).Html);
        Assert.Equal("oddPage", doc.QuerySelector("section")?.GetAttribute("data-docx-section-break"));
        Assert.Equal("Content", doc.QuerySelector("section")?.TextContent);
    }
}

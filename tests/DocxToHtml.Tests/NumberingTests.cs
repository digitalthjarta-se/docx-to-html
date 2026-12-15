using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class NumberingTests
{
    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void NumberingDefinitionsControlNestedOrderedAndBulletLists(Context context)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, NestedListItem("Parent", 0) + NestedListItem("Child", 1))), [Part("word/numbering.xml", numbers)]);
        var doc = Html(result.Html);
        Assert.Equal("3", doc.QuerySelector("ol")?.GetAttribute("start"));
        Assert.Equal("Child", doc.QuerySelector("ol > li > ul > li")?.TextContent);
    }

    [Theory]
    [InlineData("upperRoman", "I")]
    [InlineData("lowerRoman", "i")]
    [InlineData("upperLetter", "A")]
    [InlineData("lowerLetter", "a")]
    public void CommonOrderedNumberingFormatsUseSemanticHtmlTypes(string format, string type)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"{format}\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var xml = Wrap("<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, [Part("word/numbering.xml", numbers)]);
        Assert.Equal(type, Html(result.Html).QuerySelector("ol")?.GetAttribute("type"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "NUMBERING_FORMAT");
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void UnsupportedNumberingPatternsPreserveTextAndAreDiagnosed(Context context)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"chicago\"/><w:lvlText w:val=\"[%1]\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, item)),
            [Part("word/numbering.xml", numbers)]);
        Assert.Equal("Item", Html(result.Html).QuerySelector("li")?.TextContent);
        AssertDiagnostics(result, "NUMBERING_FORMAT", "NUMBERING_PATTERN");
    }

    [Fact]
    public void NumberedExplicitHeadingKeepsNumberAsText()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var xml = Wrap("<w:p><w:pPr><w:outlineLvl w:val=\"1\"/><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/numbering.xml", numbers)]).Html);
        Assert.Empty(doc.QuerySelectorAll("ol"));
        Assert.Equal("1. Heading", doc.QuerySelector("h2")?.TextContent);
    }

    [Fact]
    public void ExplicitNumberingContinuesAfterAnInterruptedList()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var result = new Converter().ConvertXml(Wrap(ListItem("First") + P("interruption") + ListItem("Next")), [Part("word/numbering.xml", numbers)]);
        var lists = Html(result.Html).QuerySelectorAll("ol");
        Assert.Equal("3", lists[0].GetAttribute("start"));
        Assert.Equal("4", lists[1].GetAttribute("start"));
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void NumberingInstanceStartOverrideIsPreserved(Context context)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride></w:num></w:numbering>";
        var xml = Wrap(Surround(context, "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>"));
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/numbering.xml", numbers)]).Html);
        Assert.Equal("7", doc.QuerySelector("ol")?.GetAttribute("start"));
    }

    [Fact]
    public void NumberingPropertiesMergeWithParagraphStyle()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"List\"><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"List\"/><w:numPr><w:ilvl w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/styles.xml", styles), Part("word/numbering.xml", numbers)]).Html);
        Assert.Equal("Item", doc.QuerySelector("ul li")?.TextContent);
    }

    [Theory]
    [InlineData("0", "2")]
    [InlineData("1", null)]
    public void NumberingRestartOverridesControlNestedContinuity(string restart, string? expectedStart)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"decimal\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"decimal\"/><w:lvlRestart w:val=\"{restart}\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var html = new Converter().ConvertXml(Wrap(NestedListItem("parent 1", 0) + NestedListItem("child 1", 1) + NestedListItem("parent 2", 0) + NestedListItem("child 2", 1)), [Part("word/numbering.xml", numbers)]).Html;
        var nested = Html(html).QuerySelectorAll("ol > li > ol");
        Assert.Equal(2, nested.Length);
        Assert.Equal(expectedStart, nested[1].GetAttribute("start"));
    }

    [Fact]
    public void MissingNumberingIsDiagnosedWithoutInventingAList()
    {
        var xml = Wrap("<w:p><w:pPr><w:numPr><w:numId w:val=\"7\"/></w:numPr></w:pPr><w:r><w:t>Readable</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml);
        AssertDiagnostics(result, "NUMBERING_MISSING");
        var doc = Html(result.Html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.Equal("Readable", doc.Body!.TextContent);
    }
}

using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class StyleClassTests
{
    private static readonly string Styles = $"<w:styles xmlns:w=\"{W}\">" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Rubrik1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Faktaruta\"><w:name w:val=\"Fakta ruta\"/></w:style>" +
        "<w:style w:type=\"character\" w:styleId=\"Viktigt\"><w:name w:val=\"Viktigt ord\"/></w:style>" +
        "<w:style w:type=\"table\" w:styleId=\"Prislista\"><w:name w:val=\"Prislista\"/></w:style></w:styles>";

    private static ConversionResult Convert(string body, IReadOnlyDictionary<string, string> map) =>
        new Converter().ConvertXml(Wrap(body), [Part("word/styles.xml", Styles)], new ConversionOptions { StyleClassMappings = map });

    [Fact]
    public void MapsParagraphCharacterAndTableStylesByNameOrId()
    {
        var body = "<w:p><w:pPr><w:pStyle w:val=\"Rubrik1\"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Faktaruta\"/></w:pPr><w:r><w:t>Fact</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>Plain </w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"Viktigt\"/></w:rPr><w:t>key</w:t></w:r></w:p>" +
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"Prislista\"/></w:tblPr><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        var map = new Dictionary<string, string>
        {
            ["Heading 1"] = "title",
            ["faktaruta"] = "fact  box",
            ["Viktigt ord"] = "key-term",
            ["Prislista"] = "prices",
        };
        var doc = Html(Convert(body, map));
        Assert.Equal("title", doc.QuerySelector("h1")?.ClassName);
        Assert.Equal("Fact", doc.QuerySelector("p.fact.box")?.TextContent);
        Assert.Equal("key", doc.QuerySelector("span.key-term")?.TextContent);
        Assert.NotNull(doc.QuerySelector("table.prices"));
        Assert.Equal("Rubrik1", doc.QuerySelector("h1")?.GetAttribute("data-docx-style"));
    }

    [Fact]
    public void DefaultParagraphStyleCanBeMappedAndUnmatchedNamesAreReported()
    {
        var result = Convert(P("Body"), new Dictionary<string, string> { ["Normal"] = "body", ["Rubrik 2"] = "sub" });
        Assert.Equal("body", Html(result).QuerySelector("p")?.ClassName);
        var diagnostic = Assert.Single(result.Diagnostics, d => d.Code == "STYLE_CLASS_UNMATCHED");
        Assert.Equal(DiagnosticSeverity.Info, diagnostic.Severity);
        Assert.Contains("Rubrik 2", diagnostic.Message);
    }

    [Fact]
    public void UnmappedStylesGetNoClass()
    {
        var doc = Html(Convert("<w:p><w:pPr><w:pStyle w:val=\"Faktaruta\"/></w:pPr><w:r><w:t>Fact</w:t></w:r></w:p>", new Dictionary<string, string> { ["Normal"] = "body" }));
        Assert.Null(doc.QuerySelector("p")?.GetAttribute("class"));
    }

    [Fact]
    public void StyleIdsWithoutDefinitionsAreMatchedDirectly()
    {
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"Quote\"/></w:pPr><w:r><w:t>Q</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, options: new() { StyleClassMappings = new Dictionary<string, string> { ["Quote"] = "quote" } });
        Assert.Equal("quote", Html(result).QuerySelector("p")?.ClassName);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "STYLE_CLASS_UNMATCHED");
    }

    [Fact]
    public void ParsesJsonAndRejectsInvalidMaps()
    {
        var map = StyleClassMap.Parse("{\"Heading 1\": \"title\", \"Quote\": \"pull-quote\"}");
        Assert.Equal("title", map["Heading 1"]);
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("[\"title\"]"));
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("{\"Heading 1\": 1}"));
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("null"));
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("{\"Heading 1\": \"\"}"));
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("{\"Heading 1\": \"a\\\"b\"}"));
        Assert.Throws<ArgumentException>(() => StyleClassMap.Parse("{\"Heading 1\": \"a\", \"heading1\": \"b\"}"));
        Assert.Throws<ArgumentException>(() => new Converter().ConvertXml(Wrap(P("x")),
            options: new() { StyleClassMappings = new Dictionary<string, string> { [" "] = "a" } }));
    }
}

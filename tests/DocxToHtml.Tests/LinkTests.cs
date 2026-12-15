using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class LinkTests
{
    [Fact]
    public void UnsafeHyperlinksRetainTextAndReport()
    {
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"bad\" Target=\"javascript:alert(1)\" TargetMode=\"External\"/></Relationships>";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:hyperlink r:id=\"bad\"><w:r><w:t>Click</w:t></w:r></w:hyperlink></w:p>";
        var result = new Converter().ConvertXml(xml, [Part("word/_rels/document.xml.rels", rels)]);
        var doc = Html(result.Html);
        Assert.Equal("Click", doc.Body!.TextContent);
        Assert.Null(doc.QuerySelector("a"));
        AssertDiagnostics(result, "LINK_BLOCKED");
    }

    [Theory]
    [InlineData("https://example.test/a", true)]
    [InlineData("mailto:team@example.test", true)]
    [InlineData("docs/help.html", true)]
    [InlineData("javascript:alert(1)", false)]
    [InlineData("file:///etc/passwd", false)]
    public void HyperlinkFieldsOnlyEmitSafeDestinations(string target, bool linked)
    {
        var xml = Wrap($"<w:p><w:fldSimple w:instr=\"HYPERLINK &quot;{target}&quot;\"><w:r><w:t>Link text</w:t></w:r></w:fldSimple></w:p>");
        var result = new Converter().ConvertXml(xml);
        var doc = Html(result.Html);
        Assert.Equal(linked, doc.QuerySelector("a") is not null);
        Assert.Equal("Link text", doc.Body!.TextContent);
    }

    [Fact]
    public void ComplexHyperlinkFieldPreservesDisplayedResultInContext()
    {
        var field = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> HYPERLINK </w:instrText></w:r><w:r><w:instrText>\"https://example.test/\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Link</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(P("before") + field + P("after")));
        var doc = Html(result.Html);
        Assert.Equal("https://example.test/", doc.QuerySelector("a")?.GetAttribute("href"));
        Assert.Equal("Link", doc.QuerySelector("a")?.TextContent);
        Assert.DoesNotContain("HYPERLINK", doc.Body!.TextContent);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "FIELD_RESULT_ONLY");
    }

    [Fact]
    public void HyperlinkFieldRetainsAnExternalFragment()
    {
        var xml = Wrap("<w:p><w:fldSimple w:instr=\"HYPERLINK &quot;https://example.test/page&quot; \\l &quot;part 1&quot;\"><w:r><w:t>Link</w:t></w:r></w:fldSimple></w:p>");
        var link = Html(new Converter().ConvertXml(xml).Html).QuerySelector("a");
        Assert.Equal("https://example.test/page#part%201", link?.GetAttribute("href"));
    }

    [Fact]
    public void InternalLinksResolveWordGeneratedBookmarkNames()
    {
        var xml = Wrap("<w:p><w:hyperlink w:anchor=\"_Toc 1\"><w:r><w:t>Jump</w:t></w:r></w:hyperlink></w:p><w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Toc 1\"/><w:r><w:t>Target</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml).Html);
        var id = doc.QuerySelector("span[id]")!.Id;
        Assert.NotNull(id);
        Assert.DoesNotContain(" ", id);
        Assert.Equal("#" + Uri.EscapeDataString(id), doc.QuerySelector("a")?.GetAttribute("href"));
    }
}

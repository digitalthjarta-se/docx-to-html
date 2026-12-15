using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class TextAndRevisionTests
{
    [Fact]
    public void TextRevisionsAndUnsafeLinksAreHandledWithoutStyles()
    {
        var xml = Wrap(P("before") + "<w:p><w:ins><w:r><w:t>added</w:t></w:r></w:ins><w:del><w:r><w:delText>removed</w:delText></w:r></w:del><w:hyperlink w:anchor=\"target\"><w:r><w:t>go</w:t></w:r></w:hyperlink></w:p>" + P("after"));
        var result = new Converter().ConvertXml(xml);
        var doc = Html(result.Html);
        Assert.Contains("added", doc.Body!.TextContent);
        Assert.DoesNotContain("removed", doc.Body.TextContent);
        Assert.Equal("#target", doc.QuerySelector("a")?.GetAttribute("href"));
        Assert.Empty(doc.QuerySelectorAll("[style]"));
    }

    [Theory]
    [InlineData("ins", true)]
    [InlineData("moveTo", true)]
    [InlineData("del", false)]
    [InlineData("moveFrom", false)]
    public void BlockRevisionsFollowFinalTextPolicy(string revision, bool visible)
    {
        var result = new Converter().ConvertXml(Wrap(P("before") + $"<w:{revision}>{P("changed")}</w:{revision}>" + P("after")));
        Assert.Equal(visible, result.Html.Contains("changed", StringComparison.Ordinal));
        Assert.Contains("before", result.Html);
        Assert.Contains("after", result.Html);
    }

    [Fact]
    public void CommentsAreRemovedAndFinalRevisionsRetainVisibleText()
    {
        var xml = Wrap("<w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:t>Start</w:t><w:commentReference w:id=\"1\"/></w:r><w:commentRangeEnd w:id=\"1\"/><w:moveFrom><w:r><w:t>gone</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>kept</w:t></w:r></w:moveTo></w:p>");
        var doc = Html(new Converter().ConvertXml(xml).Html);
        Assert.Equal("Startkept", doc.Body!.TextContent);
    }

    [Fact]
    public void SemanticFormattingIsOptInAndTextIsEscaped()
    {
        var xml = Wrap("<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t xml:space=\"preserve\"> &amp; &lt; å </w:t></w:r></w:p>");
        var converter = new Converter();
        var normal = converter.ConvertXml(xml);
        var semantic = converter.ConvertXml(xml, options: new() { SemanticBoldItalic = true });
        var first = Html(normal.Html);
        var second = Html(semantic.Html);
        Assert.Null(first.QuerySelector("strong, em"));
        Assert.NotNull(second.QuerySelector("strong em"));
        Assert.Equal(" & < å ", second.Body!.TextContent);
        Assert.DoesNotContain("< å", semantic.Html);
        Assert.Empty(second.QuerySelectorAll("[style]"));
    }

    [Fact]
    public void LanguageDirectionAndSubscriptSurviveFormatting()
    {
        var xml = Wrap("<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/><w:lang w:val=\"ar\"/><w:vertAlign w:val=\"subscript\"/></w:rPr><w:t>س</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml).Html);
        Assert.Equal("rtl", doc.QuerySelector("p")?.GetAttribute("dir"));
        Assert.Equal("ar", doc.QuerySelector("span")?.GetAttribute("lang"));
        Assert.Equal("rtl", doc.QuerySelector("span")?.GetAttribute("dir"));
        Assert.Equal("س", doc.QuerySelector("sub")?.TextContent);
    }

    [Fact]
    public void SplittingAnEquivalentFormattedRunDoesNotChangeHtml()
    {
        string Run(string text) => $"<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>{text}</w:t></w:r>";
        var converter = new Converter();
        var whole = converter.ConvertXml(Wrap(P("before") + "<w:p>" + Run("Hello") + "</w:p>" + P("after")), options: new() { SemanticBoldItalic = true });
        var split = converter.ConvertXml(Wrap(P("before") + "<w:p>" + Run("Hel") + Run("lo") + "</w:p>" + P("after")), options: new() { SemanticBoldItalic = true });
        Assert.Equal(whole.Html, split.Html);
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void UnsupportedInlineWrappersRetainNestedBreaksAndReportLostLeaves(Context context)
    {
        var paragraph = "<w:p><w:customWrapper><w:r><w:br w:type=\"page\"/></w:r></w:customWrapper><w:r><w:sym w:font=\"Symbol\" w:char=\"F020\"/></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, paragraph)));
        var doc = Html(result.Html);
        Assert.NotNull(doc.QuerySelector("p [data-docx-break=page]"));
        AssertDiagnostics(result, "INLINE_WRAPPER_UNSUPPORTED", "INLINE_OMITTED");
    }

    [Fact]
    public void MissingNotesEquationsAndHeadersAreReportedWithoutLeakingContent()
    {
        const string math = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:m=\"{math}\"><w:body>{P("before")}<w:p><w:r><w:footnoteReference w:id=\"1\"/><w:endnoteReference w:id=\"2\"/></w:r><m:oMath><m:r><m:t>equation</m:t></m:r></m:oMath></w:p>{P("after")}<w:sectPr><w:headerReference/></w:sectPr></w:body></w:document>";
        var result = new Converter().ConvertXml(xml);
        Assert.Equal(1, result.Diagnostics.Count(d => d.Code == "CONTENT_OMITTED"));
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == "NOTE_MISSING"));
        AssertDiagnostics(result, "HEADER_FOOTER_OMITTED");
        Assert.DoesNotContain("<sup", result.Html);
        Assert.DoesNotContain("equation", result.Html);
        Assert.Contains("before", result.Html);
        Assert.Contains("after", result.Html);
    }

    [Fact]
    public void IdenticalInputsProduceIdenticalResultsAndDiagnostics()
    {
        var xml = Wrap(P("- One") + P("- Two"));
        var converter = new Converter();
        var first = converter.ConvertXml(xml);
        var second = converter.ConvertXml(xml);
        Assert.Equal(first.Html, second.Html);
        Assert.Equal(first.Diagnostics.ToArray(), second.Diagnostics.ToArray());
        Assert.Equal(Exporter.Zip(first), Exporter.Zip(second));
    }

    [Fact]
    public void ExplicitSemanticsSurviveAddedSurroundingParagraphs()
    {
        const string heading = "<w:p><w:pPr><w:outlineLvl w:val=\"3\"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>";
        var converter = new Converter();
        var standalone = Html(converter.ConvertXml(Wrap(heading)).Html);
        var context = Html(converter.ConvertXml(Wrap(P("before") + heading + P("after"))).Html);
        Assert.Equal(standalone.QuerySelector("h4")?.OuterHtml, context.QuerySelector("h4")?.OuterHtml);
    }

    public static IEnumerable<object[]> StructureCases()
    {
        yield return ["<w:p><w:pPr><w:outlineLvl w:val=\"7\"/></w:pPr><w:r><w:t>Deep</w:t></w:r></w:p>", "[role=heading][aria-level='8']", "Deep"];
        yield return [P("- One") + P("- Two"), "ul li", "One"];
        yield return ["<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("Header") + "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>", "thead th", "Header"];
        yield return ["<w:p><w:r><w:t>Before</w:t><w:br w:type=\"page\"/><w:t>After</w:t></w:r></w:p>", "[data-docx-break=page]", ""];
        yield return ["<w:p><w:pPr><w:pStyle w:val=\"Revision\"/></w:pPr><w:ins><w:r><w:t>Inserted</w:t></w:r></w:ins><w:del><w:r><w:delText>Deleted</w:delText></w:r></w:del></w:p>", "[data-docx-style=Revision]", "Inserted"];
        yield return ["<w:p><w:fldSimple w:instr=\"HYPERLINK &quot;https://example.test/&quot;\"><w:r><w:t>Link</w:t></w:r></w:fldSimple></w:p>", "a", "Link"];
        yield return ["<w:p><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:t>2</w:t></w:r></w:p>", "sup", "2"];
        yield return ["<w:p><w:r><w:rPr><w:vertAlign w:val=\"subscript\"/></w:rPr><w:t>2</w:t></w:r></w:p>", "sub", "2"];
        yield return ["<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r></w:p>", "[data-docx-bold=true]", "Bold"];
        yield return ["<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:r><w:t>Anchor</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>", "#target", ""];
        yield return ["<w:tbl><w:tblPr><w:tblCaption w:val=\"Caption\"/></w:tblPr><w:tr><w:tc>" + P("Cell") + "</w:tc></w:tr></w:tbl>", "caption", "Caption"];
    }

    [Theory]
    [MemberData(nameof(StructureCases))]
    public void StructuresSurviveBothIsolatedAndSurroundedForms(string structure, string selector, string text)
    {
        var converter = new Converter();
        foreach (bool surrounded in new[] { false, true })
        {
            var xml = Wrap((surrounded ? P("before context") : "") + structure + (surrounded ? P("after context") : ""));
            var doc = Html(converter.ConvertXml(xml).Html);
            Assert.Equal(text, doc.QuerySelector(selector)?.TextContent);
            if (surrounded)
            {
                Assert.Contains("before context", doc.Body!.TextContent);
                Assert.Contains("after context", doc.Body.TextContent);
            }
        }
    }
}

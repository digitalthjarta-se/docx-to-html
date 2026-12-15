using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class HeadingTests
{
    [Fact]
    public void ContextualHeadingInferenceCanBeDisabled()
    {
        var xml = Wrap(Styled("Before", 20, false) + Styled("Title", 32, true) + Styled("After", 20, false));
        var result = new Converter().ConvertXml(xml);
        Assert.Equal("Title", Html(result.Html).QuerySelector("h1")?.TextContent);
        AssertDiagnostics(result, "HEADING_INFERRED");
        Assert.Empty(Html(new Converter().ConvertXml(xml, options: new() { InferHeadings = false }).Html).QuerySelectorAll("h1, h2"));
    }

    [Theory]
    [InlineData(Context.Isolated, false)]
    [InlineData(Context.Surrounded, false)]
    [InlineData(Context.Surrounded, true)]
    public void UnanchoredVisualHeadingSizesDetermineRanks(Context context, bool sections)
    {
        var sectionBody = Styled("Body", 20);
        if (sections) sectionBody = sectionBody.Replace("<w:p>", "<w:p><w:pPr><w:sectPr/></w:pPr>");
        var source = Styled("Body", 20) + Styled("Major", 40, true) + sectionBody +
            Styled("Minor", 30, true) + Styled("Body", 20) + Styled("Large nonheading", 60) + Styled("Body", 20);
        if (context == Context.Surrounded) source = Styled("Earlier", 20) + source + Styled("Later", 20);
        var result = new Converter().ConvertXml(Wrap(source));
        var doc = Html(result.Html);
        Assert.Equal("Major", doc.QuerySelector("h1")?.TextContent);
        Assert.Equal("Minor", doc.QuerySelector("h2")?.TextContent);
        Assert.Contains(doc.QuerySelectorAll("p"), p => p.TextContent == "Large nonheading");
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == "HEADING_INFERRED"));
    }

    [Fact]
    public void SimilarUnanchoredHeadingSizesShareARank()
    {
        var xml = Wrap(Styled("body", 20, false) + Styled("First", 40, true) + Styled("body", 20, false) +
            Styled("Second", 38, true) + Styled("body", 20, false) + Styled("Lower", 30, true) + Styled("body", 20, false));
        var doc = Html(new Converter().ConvertXml(xml).Html);
        Assert.Equal(new[] { "First", "Second" }, doc.QuerySelectorAll("h1").Select(e => e.TextContent));
        Assert.Equal("Lower", doc.QuerySelector("h2")?.TextContent);
    }

    [Fact]
    public void TableFormattingDoesNotAffectBodyHeadingRanks()
    {
        var cell = "<w:tc>" + string.Concat(Enumerable.Repeat(Styled("Table", 100, true), 8)) + "</w:tc>";
        var table = "<w:tbl><w:tr>" + cell + "</w:tr></w:tbl>";
        var xml = Wrap(Styled("body", 20, false) + Styled("Major", 40, true) + Styled("body", 20, false) +
            Styled("Minor", 30, true) + Styled("body", 20, false) + table);
        var doc = Html(new Converter().ConvertXml(xml).Html);
        Assert.Equal("Major", doc.QuerySelector("body > h1")?.TextContent);
        Assert.Equal("Minor", doc.QuerySelector("body > h2")?.TextContent);
    }

    [Fact]
    public void InferredHeadingUsesComparableExplicitAnchorRank()
    {
        string Normal(string text) => $"<w:p><w:r><w:rPr><w:sz w:val=\"20\"/></w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var anchor = "<w:p><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"28\"/></w:rPr><w:t>Explicit</w:t></w:r></w:p>";
        var candidate = "<w:p><w:r><w:rPr><w:b/><w:sz w:val=\"28\"/></w:rPr><w:t>Visual</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Normal("before") + anchor + Normal("body") + candidate + Normal("after")));
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("h3").Length);
    }

    [Fact]
    public void DeepAndSkippedHeadingsRetainRanksAndDiagnostics()
    {
        var xml = Wrap("<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>One</w:t></w:r></w:p>" +
                       "<w:p><w:pPr><w:outlineLvl w:val=\"7\"/></w:pPr><w:r><w:t>Eight</w:t></w:r></w:p>" +
                       "<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>Again</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml);
        var doc = Html(result.Html);
        Assert.Equal("Eight", doc.QuerySelector("[role=heading][aria-level='8']")?.TextContent);
        AssertDiagnostics(result, "HEADING_GAP");
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADING_REPEATED_H1");
    }

    [Fact]
    public void LargeOrBoldTextAloneIsNotInferredAsHeading()
    {
        string Styled(string text, int size, bool bold, bool bodyOutline = false) => $"<w:p><w:pPr>{(bodyOutline ? "<w:outlineLvl w:val=\"9\"/>" : "")}</w:pPr><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var converter = new Converter();
        var isolated = converter.ConvertXml(Wrap(Styled("Large", 32, true)));
        var contextual = converter.ConvertXml(Wrap(Styled("before", 20, false) + Styled("large", 32, false) + Styled("body", 20, false) + Styled("explicit body", 32, true, true) + Styled("after", 20, false)));
        Assert.Empty(Html(isolated.Html).QuerySelectorAll("h1,h2,h3,h4,h5,h6,[role=heading]"));
        Assert.Empty(Html(contextual.Html).QuerySelectorAll("h1,h2,h3,h4,h5,h6,[role=heading]"));
    }

    [Fact]
    public void InferredTypedListsAreNotReportedAsInferredHeadings()
    {
        var result = new Converter().ConvertXml(Wrap(Styled("before", 20, false) + Styled("1. One", 40, true) +
            Styled("2. Two", 40, true) + Styled("after", 20, false) + Styled("end", 20, false)));
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ol > li").Length);
        Assert.Empty(doc.QuerySelectorAll("h1, h2, h3, h4, h5, h6, [role=heading]"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "HEADING_INFERRED");
    }
}

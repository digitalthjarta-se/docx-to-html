using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

/// <summary>
/// Structures taken from a real government report (numbered headings, Word spacing
/// paragraphs and hidden bookmarks). The text is invented.
/// </summary>
public class ComplexReportTests
{
    private const string HeadingNumbering =
        $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\">" +
        "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1\"/></w:lvl>" +
        "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.%2\"/></w:lvl>" +
        "<w:lvl w:ilvl=\"2\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%1.%2%3)\"/></w:lvl>" +
        "</w:abstractNum><w:num w:numId=\"12\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";

    /// <summary>Custom heading styles based on Heading 1–3 that carry the numbering, as in many agency templates.</summary>
    private const string HeadingStyles =
        $"<w:styles xmlns:w=\"{W}\">" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading3\"><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"NumberedHeading1\"><w:basedOn w:val=\"Heading1\"/><w:pPr><w:numPr><w:numId w:val=\"12\"/></w:numPr></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"NumberedHeading2\"><w:basedOn w:val=\"Heading2\"/><w:pPr><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"12\"/></w:numPr></w:pPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"NumberedHeading3\"><w:basedOn w:val=\"Heading3\"/><w:pPr><w:numPr><w:ilvl w:val=\"2\"/><w:numId w:val=\"12\"/></w:numPr></w:pPr></w:style>" +
        "</w:styles>";

    private static string Heading(int level, string text) =>
        $"<w:p><w:pPr><w:pStyle w:val=\"NumberedHeading{level}\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    [Fact]
    public void NumberedHeadingsCarryTheirWordNumberAsTextOutsideLists()
    {
        var body = Heading(1, "Uppdraget") + Heading(2, "Bakgrund") + P("Brödtext.") + Heading(2, "Syfte") + P("Mer text.") +
            Heading(3, "Delmål") + Heading(3, "Avgränsning") + Heading(1, "Analys") + P("Inledning.") + Heading(2, "Resultat");
        var result = new Converter().ConvertXml(Wrap(body), [Part("word/styles.xml", HeadingStyles), Part("word/numbering.xml", HeadingNumbering)]);
        var doc = Html(result);

        Assert.Empty(doc.QuerySelectorAll("ol, ul, li"));
        Assert.Equal(["1 Uppdraget", "2 Analys"], doc.QuerySelectorAll("h1").Select(h => h.TextContent));
        Assert.Equal(["1.1 Bakgrund", "1.2 Syfte", "2.1 Resultat"], doc.QuerySelectorAll("h2").Select(h => h.TextContent));
        Assert.Equal(["1.2a) Delmål", "1.2b) Avgränsning"], doc.QuerySelectorAll("h3").Select(h => h.TextContent));
        Assert.Equal("1.1", doc.QuerySelector("h2 > span[data-docx-list-label]")?.TextContent);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code is "NUMBERING_PATTERN" or "LIST_LEVEL_GAP");
    }

    [Fact]
    public void NumberedListParagraphsThatAreNotHeadingsRemainLists()
    {
        var item = "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"12\"/></w:numPr></w:pPr><w:r><w:t>Punkt</w:t></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(item + item), [Part("word/numbering.xml", HeadingNumbering)]));
        Assert.Equal(2, doc.QuerySelectorAll("ol li").Length);
    }

    [Fact]
    public void SpacingParagraphsAndEmptyFormattingAreDropped()
    {
        var emptyRun = "<w:r><w:rPr><w:sz w:val=\"16\"/></w:rPr></w:r>";
        var body = P("Före") + "<w:p><w:pPr><w:pStyle w:val=\"BodyText\"/></w:pPr></w:p>" + $"<w:p>{emptyRun}{emptyRun}</w:p>" +
            "<w:p><w:r><w:t xml:space=\"preserve\">   </w:t></w:r></w:p>" +
            $"<w:p><w:r><w:rPr><w:sz w:val=\"20\"/></w:rPr><w:t>Efter</w:t></w:r>{emptyRun}</w:p>" +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>" +
            "<w:p><w:r><w:br w:type=\"column\"/></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(body)));
        var paragraphs = doc.QuerySelectorAll("p");
        Assert.Equal(["Före", "Efter", "", ""], paragraphs.Select(p => p.TextContent));
        Assert.Equal("true", paragraphs[2].GetAttribute("data-docx-page-break-before"));
        Assert.NotNull(paragraphs[3].QuerySelector("[data-docx-break=column]"));
        Assert.Empty(doc.QuerySelectorAll("span:not([id]):not([data-docx-break]):empty"));
    }

    [Fact]
    public void SectionsLeftEmptyByCleanupAreDropped()
    {
        var sectionBreak = "<w:p><w:pPr><w:sectPr><w:type w:val=\"nextPage\"/></w:sectPr></w:pPr></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(P("Omslag") + sectionBreak + sectionBreak + P("Innehåll"))));
        Assert.Equal(["Omslag", "Innehåll"], doc.QuerySelectorAll("section").Select(s => s.TextContent));
    }

    [Fact]
    public void HiddenWordBookmarksAreDroppedUnlessSomethingLinksToThem()
    {
        var body =
            "<w:p><w:hyperlink w:anchor=\"_Toc100\"><w:r><w:t>Kapitel</w:t></w:r></w:hyperlink></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Toc100\"/><w:bookmarkStart w:id=\"2\" w:name=\"_Toc200\"/><w:r><w:t>Kapitel</w:t></w:r></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"3\" w:name=\"_Hlk123456\"/><w:bookmarkStart w:id=\"4\" w:name=\"_GoBack\"/><w:r><w:t>Text</w:t></w:r></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"5\" w:name=\"_Ref300\"/><w:r><w:t>Tabell</w:t></w:r></w:p>" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF _Ref300 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Tabell</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"6\" w:name=\"Bilaga\"/><w:r><w:t>Bilaga</w:t></w:r></w:p>";
        var doc = Html(new Converter().ConvertXml(Wrap(body)));
        Assert.Equal(["_Toc100", "_Ref300", "Bilaga"], doc.QuerySelectorAll("[id]").Select(e => e.Id));
    }
}

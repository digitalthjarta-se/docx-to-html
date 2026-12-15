using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

/// <summary>
/// Structures taken from a real government report (footnotes, numbered headings, Word spacing
/// paragraphs and hidden bookmarks). The text is invented.
/// </summary>
public class ComplexReportTests
{
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static string Footnotes(string notes) =>
        $"<w:footnotes xmlns:w=\"{W}\" xmlns:r=\"{R}\">" +
        "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
        "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
        notes + "</w:footnotes>";

    /// <summary>Word's footnote body: a superscript mark, a space, then the text.</summary>
    private static string Footnote(int id, string body) =>
        $"<w:footnote w:id=\"{id}\"><w:p><w:pPr><w:pStyle w:val=\"FootnoteText\"/></w:pPr>" +
        "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteRef/></w:r>" +
        $"<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>{body}</w:p></w:footnote>";

    /// <summary>A body reference as Word writes it: a run with a superscript character style.</summary>
    private static string Reference(int id, string kind = "footnote") =>
        $"<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:{kind}Reference w:id=\"{id}\"/></w:r>";

    private static string Sentence(string text, string reference) => $"<w:p><w:r><w:t>{text}</w:t></w:r>{reference}</w:p>";

    [Fact]
    public void FootnotesBecomeNumberedLinksWithNoteTextAfterTheBody()
    {
        var notes = Footnotes(Footnote(1, "<w:r><w:t>Lorem ipsum, s. 12.</w:t></w:r>") +
            Footnote(2, "<w:r><w:rPr><w:i/></w:rPr><w:t>Dolor sit amet</w:t></w:r><w:r><w:t>, kap. 3.</w:t></w:r>"));
        var xml = Wrap(Sentence("Första påståendet.", Reference(1)) + Sentence("Andra påståendet.", Reference(2)));
        var result = new Converter().ConvertXml(xml, [Part("word/footnotes.xml", notes)]);
        var doc = Html(result);

        var references = doc.QuerySelectorAll("p sup a[role=doc-noteref]");
        Assert.Equal(["1", "2"], references.Select(a => a.TextContent));
        Assert.Equal("#docx-fn-1", references[0].GetAttribute("href"));
        Assert.Empty(doc.QuerySelectorAll("sup sup"));

        var items = doc.QuerySelectorAll("section[data-docx-notes=footnotes] > ol > li");
        Assert.Equal(2, items.Length);
        Assert.Equal("docx-fn-1", items[0].Id);
        Assert.Equal("Lorem ipsum, s. 12. ↩", items[0].TextContent);
        Assert.Equal("#" + references[0].Id, items[0].QuerySelector("a[role=doc-backlink]")?.GetAttribute("href"));
        Assert.Equal("Dolor sit amet, kap. 3. ↩", items[1].TextContent);
        Assert.Empty(doc.QuerySelectorAll("sup:empty"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code is "CONTENT_OMITTED" or "INLINE_OMITTED");
    }

    [Fact]
    public void FootnotesAreNumberedByReferenceOrderAndRepeatedReferencesShareANote()
    {
        var notes = Footnotes(Footnote(7, "<w:r><w:t>Sjunde</w:t></w:r>") + Footnote(3, "<w:r><w:t>Tredje</w:t></w:r>"));
        var xml = Wrap(Sentence("Ett.", Reference(7)) + Sentence("Två.", Reference(3)) + Sentence("Tre.", Reference(7)));
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/footnotes.xml", notes)]));

        Assert.Equal(["1", "2", "1"], doc.QuerySelectorAll("a[role=doc-noteref]").Select(a => a.TextContent));
        Assert.Equal(["Sjunde ↩", "Tredje ↩"], doc.QuerySelectorAll("section[data-docx-notes] li").Select(li => li.TextContent));
        var ids = doc.QuerySelectorAll("[id]").Select(e => e.Id).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void FootnoteHyperlinksResolveAgainstTheFootnotePartRelationships()
    {
        var notes = Footnotes(Footnote(1, $"<w:hyperlink r:id=\"rId1\"><w:r><w:t>exempel.test</w:t></w:r></w:hyperlink>"));
        var rels = Relationships("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://exempel.test/rapport\" TargetMode=\"External\"/>");
        var xml = Wrap(Sentence("Källa.", Reference(1)));
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/footnotes.xml", notes), Part("word/_rels/footnotes.xml.rels", rels)]));
        Assert.Equal("https://exempel.test/rapport", doc.QuerySelector("section[data-docx-notes] li a:not([role])")?.GetAttribute("href"));
    }

    [Fact]
    public void EndnotesAreCollectedSeparatelyFromFootnotes()
    {
        var notes = Footnotes(Footnote(1, "<w:r><w:t>Fot</w:t></w:r>"));
        var endnotes = $"<w:endnotes xmlns:w=\"{W}\"><w:endnote w:id=\"1\"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>Slut</w:t></w:r></w:p></w:endnote></w:endnotes>";
        var xml = Wrap(Sentence("Text.", Reference(1) + Reference(1, "endnote")));
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/footnotes.xml", notes), Part("word/endnotes.xml", endnotes)]));
        Assert.Equal("Fot ↩", doc.QuerySelector("section[data-docx-notes=footnotes] li")?.TextContent);
        Assert.Equal("Slut ↩", doc.QuerySelector("section[data-docx-notes=endnotes] li")?.TextContent);
        Assert.Equal("docx-en-1", doc.QuerySelector("section[data-docx-notes=endnotes] li")?.Id);
    }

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

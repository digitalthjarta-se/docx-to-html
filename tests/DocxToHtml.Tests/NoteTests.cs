using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class NoteTests
{
    private const string Rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static string Notes(string kind, params (string Id, string Text)[] notes) =>
        $"<w:{kind}s xmlns:w=\"{W}\" xmlns:r=\"{Rels}\">" +
        $"<w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>" +
        string.Concat(notes.Select(n => $"<w:{kind} w:id=\"{n.Id}\"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t xml:space=\"preserve\"> {n.Text}</w:t></w:r></w:p></w:{kind}>")) +
        $"</w:{kind}s>";

    private static string Reference(string kind, string id) => $"<w:r><w:{kind}Reference w:id=\"{id}\"/></w:r>";

    private static ConversionResult Convert(string body, params SupportingPart[] parts) =>
        new Converter().ConvertXml(Wrap(body), parts);

    [Fact]
    public void FootnotesAreListedLastAndLinkedBothWays()
    {
        var body = $"<w:p><w:r><w:t>First</w:t></w:r>{Reference("footnote", "2")}</w:p><w:p><w:r><w:t>Second</w:t></w:r>{Reference("footnote", "1")}</w:p>";
        var result = Convert(body, Part("word/footnotes.xml", Notes("footnote", ("1", "Note one"), ("2", "Note two"))));
        var doc = Html(result);

        var refs = doc.QuerySelectorAll("a[role=doc-noteref]");
        Assert.Equal(["1", "2"], refs.Select(a => a.TextContent));
        Assert.Equal("#docx-fn-1", refs[0].GetAttribute("href"));
        Assert.Equal("docx-fnref-1", refs[0].Id);

        var section = doc.Body!.LastElementChild!;
        Assert.Equal("footnotes", section.GetAttribute("data-docx-notes"));
        var items = section.QuerySelectorAll("ol > li");
        Assert.Equal(["docx-fn-1", "docx-fn-2"], items.Select(li => li.Id));
        Assert.StartsWith("Note two", items[0].TextContent);
        Assert.Equal("#docx-fnref-1", items[0].QuerySelector("p > a[role=doc-backlink]")?.GetAttribute("href"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code is "CONTENT_OMITTED" or "NOTE_MISSING");
    }

    [Fact]
    public void EndnotesUseLowerRomanByDefaultAndFollowFootnotes()
    {
        var body = $"<w:p>{Reference("endnote", "1")}{Reference("footnote", "1")}{Reference("endnote", "2")}</w:p>";
        var doc = Html(Convert(body,
            Part("word/footnotes.xml", Notes("footnote", ("1", "Foot"))),
            Part("word/endnotes.xml", Notes("endnote", ("1", "End one"), ("2", "End two")))));

        Assert.Equal(["i", "1", "ii"], doc.QuerySelectorAll("a[role=doc-noteref]").Select(a => a.TextContent));
        var sections = doc.QuerySelectorAll("section[data-docx-notes]");
        Assert.Equal(["footnotes", "endnotes"], sections.Select(s => s.GetAttribute("data-docx-notes")));
        Assert.Equal("i", sections[1].QuerySelector("ol")?.GetAttribute("type"));
        Assert.Equal("#docx-en-2", doc.QuerySelectorAll("a[role=doc-noteref]")[2].GetAttribute("href"));
    }

    [Fact]
    public void SectionNoteFormatAndStartAreHonoured()
    {
        var body = $"<w:p>{Reference("endnote", "1")}</w:p><w:sectPr><w:endnotePr><w:numFmt w:val=\"decimal\"/><w:numStart w:val=\"5\"/></w:endnotePr></w:sectPr>";
        var doc = Html(Convert(body, Part("word/endnotes.xml", Notes("endnote", ("1", "End")))));
        Assert.Equal("5", doc.QuerySelector("a[role=doc-noteref]")?.TextContent);
        Assert.Equal("5", doc.QuerySelector("li")?.GetAttribute("value"));
        Assert.Null(doc.QuerySelector("ol")?.GetAttribute("type"));
    }

    [Fact]
    public void CustomNoteMarksAreLinkedWithoutConsumingANumber()
    {
        var body = $"<w:p><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"1\"/><w:t>*</w:t></w:r>{Reference("footnote", "2")}</w:p>";
        var doc = Html(Convert(body, Part("word/footnotes.xml", Notes("footnote", ("1", "Star"), ("2", "Numbered")))));
        Assert.Equal(["*", "1"], doc.QuerySelectorAll("a[role=doc-noteref]").Select(a => a.TextContent));
        Assert.Equal("*1", doc.QuerySelector("p")?.TextContent);
        Assert.Equal("*", doc.QuerySelector("li")?.GetAttribute("data-docx-note-mark"));
    }

    [Fact]
    public void NoteContentUsesTheNotePartsRelationships()
    {
        var notes = $"<w:footnotes xmlns:w=\"{W}\" xmlns:r=\"{Rels}\"><w:footnote w:id=\"1\"><w:p><w:hyperlink r:id=\"rId1\"><w:r><w:t>Source</w:t></w:r></w:hyperlink></w:p></w:footnote></w:footnotes>";
        var rels = $"<Relationships xmlns=\"{RelationshipsNs}\"><Relationship Id=\"rId1\" Type=\"{Rels}/hyperlink\" Target=\"https://example.test/source\" TargetMode=\"External\"/></Relationships>";
        var doc = Html(Convert($"<w:p>{Reference("footnote", "1")}</w:p>",
            Part("word/footnotes.xml", notes), Part("word/_rels/footnotes.xml.rels", rels)));
        Assert.Equal("https://example.test/source", doc.QuerySelector("li a:not([role])")?.GetAttribute("href"));
    }

    [Fact]
    public void ReferenceFieldsLinkToTheirBookmark()
    {
        var body = "<w:p><w:bookmarkStart w:id=\"7\" w:name=\"_Ref100\"/><w:r><w:t>Table 1</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p>" +
            "<w:p><w:r><w:t xml:space=\"preserve\">See </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF _Ref100 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Table 1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p><w:fldSimple w:instr=\" PAGEREF _Ref100 \\h \"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>";
        var result = Convert(body);
        var links = Html(result).QuerySelectorAll("a");
        Assert.Equal(["#_Ref100", "#_Ref100"], links.Select(a => a.GetAttribute("href")));
        Assert.Equal("Table 1", links[0].TextContent);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "FIELD_RESULT_ONLY");
    }

    [Fact]
    public void NoteReferenceFieldsLinkStraightToTheNote()
    {
        var body = $"<w:p><w:r><w:t>Claim</w:t></w:r><w:bookmarkStart w:id=\"3\" w:name=\"_Ref200\"/>{Reference("footnote", "1")}<w:bookmarkEnd w:id=\"3\"/></w:p>" +
            "<w:p><w:r><w:t xml:space=\"preserve\">See note </w:t></w:r><w:fldSimple w:instr=\" NOTEREF _Ref200 \\h \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>";
        var doc = Html(Convert(body, Part("word/footnotes.xml", Notes("footnote", ("1", "Evidence")))));
        Assert.Equal("#docx-fn-1", doc.QuerySelectorAll("p")[1].QuerySelector("a")?.GetAttribute("href"));
    }

    [Fact]
    public void FieldsInsideLinksDoNotNestLinks()
    {
        var body = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Toc1\"/><w:r><w:t>Heading</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            "<w:p><w:hyperlink w:anchor=\"_Toc1\"><w:r><w:t xml:space=\"preserve\">Heading </w:t></w:r><w:fldSimple w:instr=\" PAGEREF _Toc1 \\h \"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:hyperlink></w:p>";
        var doc = Html(Convert(body));
        Assert.Empty(doc.QuerySelectorAll("a a"));
        Assert.Equal("Heading 2", doc.QuerySelector("a")?.TextContent);
    }

    [Fact]
    public void MissingNotesAreReported()
    {
        var result = Convert($"<w:p><w:r><w:t>Text</w:t></w:r>{Reference("footnote", "9")}</w:p>");
        AssertDiagnostics(result, "NOTE_MISSING");
        Assert.Null(Html(result).QuerySelector("section"));
    }
}

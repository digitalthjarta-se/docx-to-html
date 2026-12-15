using AngleSharp.Html.Parser;
using DocxToHtml;
using System.IO.Compression;
using System.Text;
using System.Diagnostics;

namespace DocxToHtml.Tests;

public class ConversionTests
{
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static string Wrap(string body) => $"<w:document xmlns:w=\"{W}\"><w:body>{body}</w:body></w:document>";
    static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    [Fact]
    public void TextRevisionsAndUnsafeLinksAreHandledWithoutStyles()
    {
        var xml = Wrap(P("before") + "<w:p><w:ins><w:r><w:t>added</w:t></w:r></w:ins><w:del><w:r><w:delText>removed</w:delText></w:r></w:del><w:hyperlink w:anchor=\"target\"><w:r><w:t>go</w:t></w:r></w:hyperlink></w:p>" + P("after"));
        var result = new Converter().ConvertXml(xml);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Contains("added", doc.Body!.TextContent);
        Assert.DoesNotContain("removed", doc.Body.TextContent);
        Assert.Equal("#target", doc.QuerySelector("a")?.GetAttribute("href"));
        Assert.Empty(doc.QuerySelectorAll("[style]"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitHeadingsSectionsAndBreaksSurviveContext(bool surrounding)
    {
        var xml = Wrap((surrounding ? P("before") : "") + "<w:p><w:pPr><w:outlineLvl w:val=\"1\"/><w:sectPr><w:type w:val=\"continuous\"/></w:sectPr></w:pPr><w:r><w:t>Heading</w:t><w:br w:type=\"page\"/></w:r></w:p>" + P("after") + "<w:sectPr/>");
        var result = new Converter().ConvertXml(xml);
        var doc = new HtmlParser().ParseDocument(result.Html);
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
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(item + table), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html);
        Assert.NotNull(doc.QuerySelector("li p [data-docx-break=page]"));
        Assert.NotNull(doc.QuerySelector("td p [data-docx-break=page]"));
        Assert.Equal("Itemafter", doc.QuerySelector("li")?.TextContent);
        Assert.Equal("Cellafter", doc.QuerySelector("td")?.TextContent);
    }

    [Fact]
    public void TypedListsRequireASequence()
    {
        var result = new Converter().ConvertXml(Wrap(P("1. One") + P("2. Two") + P("3.14 is pi")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ol > li").Length);
        Assert.Contains("3.14 is pi", doc.QuerySelector("body > p")!.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "LIST_INFERRED");
    }

    [Fact]
    public void InferredTypedListsAreNotReportedAsInferredHeadings()
    {
        string Styled(string text, int size, bool bold) => $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Styled("before", 20, false) + Styled("1. One", 40, true) +
            Styled("2. Two", 40, true) + Styled("after", 20, false) + Styled("end", 20, false)));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ol > li").Length);
        Assert.Empty(doc.QuerySelectorAll("h1, h2, h3, h4, h5, h6, [role=heading]"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "HEADING_INFERRED");
    }

    [Fact]
    public void ExplicitTableHeaderIsNotInferredFromPosition()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("Header") + "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(P("before") + table + P("after"))).Html);
        Assert.Equal("Header", doc.QuerySelector("thead th")?.TextContent);
        Assert.Equal("col", doc.QuerySelector("thead th")?.GetAttribute("scope"));
        Assert.Equal("Data", doc.QuerySelector("tbody td")?.TextContent);
    }

    [Fact]
    public void XmlEntitiesAndUnknownRootsAreRejected()
    {
        Assert.ThrowsAny<Exception>(() => new Converter().ConvertXml("<!DOCTYPE x [<!ENTITY a 'x'>]><x>&a;</x>"));
        Assert.ThrowsAny<Exception>(() => new Converter().ConvertXml("<x/>"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InheritedHeadingAndFormattingCanBeOverridden(bool surrounding)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:styleId=\"custom\"><w:basedOn w:val=\"base\"/></w:style></w:styles>";
        var xml = Wrap((surrounding ? P("before") : "") + "<w:p><w:pPr><w:pStyle w:val=\"custom\"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>" + (surrounding ? P("after") : ""));
        var part = new SupportingPart("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles));
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [part]).Html);
        Assert.Equal("Heading", doc.QuerySelector("h3 [data-docx-bold=true]")?.TextContent);
    }

    [Fact]
    public void DocumentDefaultsAndDefaultStyleApplyUnlessDirectlyOverridden()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:rPr><w:b/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:r><w:t>Default</w:t></w:r><w:r><w:rPr><w:b w:val=\"0\"/><w:sz w:val=\"18\"/></w:rPr><w:t>Override</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("center", doc.QuerySelector("p")!.GetAttribute("data-docx-align"));
        Assert.Equal("Default", doc.QuerySelector("[data-docx-size='24'][data-docx-bold=true]")?.TextContent);
        Assert.Equal("Override", doc.QuerySelector("[data-docx-size='18']:not([data-docx-bold])")?.TextContent);
    }

    [Fact]
    public void StyleTogglePropertiesFollowInheritanceAndDirectOverride()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:rPr><w:b/></w:rPr></w:style><w:style w:styleId=\"child\"><w:basedOn w:val=\"base\"/><w:rPr><w:b/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"child\"/></w:pPr><w:r><w:t>Off</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>On</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]).Html);
        Assert.Equal("On", doc.QuerySelector("[data-docx-bold=true]")?.TextContent);
        Assert.Equal("OffOn", doc.QuerySelector("p")?.TextContent);
    }

    [Fact]
    public void CyclicStylesAreReportedWithoutLosingText()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"a\"><w:basedOn w:val=\"b\"/></w:style><w:style w:styleId=\"b\"><w:basedOn w:val=\"a\"/></w:style></w:styles>";
        var xml = Wrap(P("before") + "<w:p><w:pPr><w:pStyle w:val=\"a\"/></w:pPr><w:r><w:t>cycle</w:t></w:r></w:p>" + P("after"));
        var result = new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]);
        Assert.Contains("cycle", result.Html);
        Assert.Single(result.Diagnostics.Where(d => d.Code == "STYLE_CYCLE"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingCharacterAndBaseStylesAreReportedWithoutLosingText(bool surrounding)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"MissingBase\"/></w:style></w:styles>";
        var paragraph = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/></w:rPr><w:t>Child</w:t></w:r>" +
            "<w:r><w:rPr><w:rStyle w:val=\"MissingCharacter\"/></w:rPr><w:t>Missing</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + paragraph + (surrounding ? P("after") : "")),
            [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]);
        Assert.Contains("ChildMissing", new HtmlParser().ParseDocument(result.Html).Body!.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "STYLE_MISSING" && d.Message.Contains("base", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(result.Diagnostics, d => d.Code == "STYLE_MISSING" && d.Message.Contains("character", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CharacterStyleOverridesParagraphStyleAndDirectFormattingWins()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"p\"><w:rPr><w:color w:val=\"112233\"/></w:rPr></w:style><w:style w:styleId=\"c\"><w:rPr><w:color w:val=\"445566\"/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"p\"/></w:pPr><w:r><w:rPr><w:rStyle w:val=\"c\"/></w:rPr><w:t>Character</w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"c\"/><w:color w:val=\"778899\"/></w:rPr><w:t>Direct</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]).Html);
        Assert.Equal("Character", doc.QuerySelector("[data-docx-color='445566']")?.TextContent);
        Assert.Equal("Direct", doc.QuerySelector("[data-docx-color='778899']")?.TextContent);
    }

    [Fact]
    public void PartialDirectFontPropertiesRetainInheritedAttributes()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:rPr><w:rFonts w:ascii=\"Inherited\"/><w:lang w:val=\"sv\"/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"base\"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia=\"Other\"/><w:lang w:eastAsia=\"ja\"/></w:rPr><w:t>Text</w:t></w:r></w:p>");
        var span = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]).Html).QuerySelector("span");
        Assert.Equal("Inherited", span?.GetAttribute("data-docx-font"));
        Assert.Equal("sv", span?.GetAttribute("lang"));
    }

    [Fact]
    public void ThemeFontsAndColorsAreResolvedFromSupportingParts()
    {
        const string drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var theme = $"<a:theme xmlns:a=\"{drawing}\"><a:themeElements><a:clrScheme name=\"Test\"><a:accent1><a:srgbClr val=\"123456\"/></a:accent1></a:clrScheme><a:fontScheme name=\"Test\"><a:minorFont><a:latin typeface=\"Example Sans\"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>";
        var xml = Wrap("<w:p><w:r><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\"/><w:color w:themeColor=\"accent1\"/></w:rPr><w:t>Theme</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, [new("word/theme/theme1.xml", "application/xml", Encoding.UTF8.GetBytes(theme))]);
        var span = new HtmlParser().ParseDocument(result.Html).QuerySelector("span");
        Assert.Equal("Example Sans", span?.GetAttribute("data-docx-font"));
        Assert.Equal("123456", span?.GetAttribute("data-docx-color"));
        var tinted = new Converter().ConvertXml(xml.Replace("w:themeColor=\"accent1\"", "w:themeColor=\"accent1\" w:themeTint=\"80\""), [new("word/theme/theme1.xml", "application/xml", Encoding.UTF8.GetBytes(theme))]);
        Assert.Equal("5699DC", new HtmlParser().ParseDocument(tinted.Html).QuerySelector("span")?.GetAttribute("data-docx-color"));
    }

    [Fact]
    public void InvalidOptionalThemeColorFallsBackWithDiagnostic()
    {
        var xml = Wrap("<w:p><w:r><w:rPr><w:color w:themeColor=\"bad value\" w:val=\"112233\"/></w:rPr><w:t>Text</w:t></w:r></w:p>");
        var theme = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"Test\"/></a:themeElements></a:theme>";
        var result = new Converter().ConvertXml(xml, [new("word/theme/theme1.xml", "application/xml", Encoding.UTF8.GetBytes(theme))]);
        Assert.Equal("112233", new HtmlParser().ParseDocument(result.Html).QuerySelector("span")?.GetAttribute("data-docx-color"));
        Assert.Contains(result.Diagnostics, d => d.Code == "THEME_COLOR_UNRESOLVED");
    }

    [Fact]
    public void ContextualHeadingInferenceCanBeDisabled()
    {
        string Styled(string text, int size, bool bold) => $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var xml = Wrap(Styled("Before", 20, false) + Styled("Title", 32, true) + Styled("After", 20, false));
        var result = new Converter().ConvertXml(xml);
        Assert.Equal("Title", new HtmlParser().ParseDocument(result.Html).QuerySelector("h1")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADING_INFERRED");
        Assert.Empty(new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, options: new() { InferHeadings = false }).Html).QuerySelectorAll("h1, h2"));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void UnanchoredVisualHeadingSizesDetermineRanks(bool surrounding, bool sections)
    {
        string Styled(string text, int size, bool bold, bool endSection = false) =>
            $"<w:p>{(endSection ? "<w:pPr><w:sectPr/></w:pPr>" : "")}<w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var source = Styled("Body", 20, false) + Styled("Major", 40, true) + Styled("Body", 20, false, sections) +
            Styled("Minor", 30, true) + Styled("Body", 20, false) + Styled("Large nonheading", 60, false) + Styled("Body", 20, false);
        if (surrounding) source = Styled("Earlier", 20, false) + source + Styled("Later", 20, false);
        var result = new Converter().ConvertXml(Wrap(source));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("Major", doc.QuerySelector("h1")?.TextContent);
        Assert.Equal("Minor", doc.QuerySelector("h2")?.TextContent);
        Assert.Contains(doc.QuerySelectorAll("p"), p => p.TextContent == "Large nonheading");
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == "HEADING_INFERRED"));
    }

    [Fact]
    public void SimilarUnanchoredHeadingSizesShareARank()
    {
        string Styled(string text, int size, bool bold) => $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var xml = Wrap(Styled("body", 20, false) + Styled("First", 40, true) + Styled("body", 20, false) +
            Styled("Second", 38, true) + Styled("body", 20, false) + Styled("Lower", 30, true) + Styled("body", 20, false));
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html);
        Assert.Equal(new[] { "First", "Second" }, doc.QuerySelectorAll("h1").Select(e => e.TextContent));
        Assert.Equal("Lower", doc.QuerySelector("h2")?.TextContent);
    }

    [Fact]
    public void TableFormattingDoesNotAffectBodyHeadingRanks()
    {
        string Styled(string text, int size, bool bold) => $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var cell = "<w:tc>" + string.Concat(Enumerable.Repeat(Styled("Table", 100, true), 8)) + "</w:tc>";
        var table = "<w:tbl><w:tr>" + cell + "</w:tr></w:tbl>";
        var xml = Wrap(Styled("body", 20, false) + Styled("Major", 40, true) + Styled("body", 20, false) +
            Styled("Minor", 30, true) + Styled("body", 20, false) + table);
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html);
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
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("h3").Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImagesAreDeduplicatedAndExportedDeterministically(bool surrounding)
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var image = $"<w:r><w:drawing><wp:docPr descr=\"A diagram\"/><a:blip r:embed=\"rId1\"/></w:drawing></w:r>";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\"><w:body>{(surrounding ? P("before") : "")}<w:p>{image}{image}</w:p>{(surrounding ? P("after") : "")}</w:body></w:document>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Target=\"media/a.png\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\"/></Relationships>";
        byte[] png = [137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3];
        SupportingPart[] parts = [new("word/_rels/document.xml.rels", "application/xml", Encoding.UTF8.GetBytes(rels)), new("word/media/a.png", "image/png", png)];
        var result = new Converter().ConvertXml(xml, parts);
        Assert.Single(result.Assets);
        Assert.Equal(2, new HtmlParser().ParseDocument(result.Html).QuerySelectorAll("img[alt='A diagram']").Length);
        Assert.Contains("data:image/png;base64,", Exporter.InlineHtml(result));
        Assert.Equal(Exporter.Zip(result), Exporter.Zip(result));
        Assert.Throws<InvalidDataException>(() => Exporter.Html(result, assetUrl: _ => "javascript:alert(1)"));
        Assert.Throws<InvalidDataException>(() => Exporter.Html(result, assetUrl: _ => "data:image/svg+xml;base64,abc"));
        Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml(xml, parts, new() { MaxAssetBytes = 4 }));
        using var zip = new ZipArchive(new MemoryStream(Exporter.Zip(result)));
        Assert.NotNull(zip.GetEntry(result.Assets[0].Name));
        Assert.NotNull(zip.GetEntry("report.json"));
    }

    [Fact]
    public void EmbeddedPackageImageResolvesInSiblingExport()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\"><w:body><w:p><w:r><w:drawing><a:blip r:embed=\"rIdImage\"/></w:drawing></w:r></w:p></w:body></w:document>";
        using var stream = Package(xml);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            using (var writer = new StreamWriter(zip.CreateEntry("word/_rels/document.xml.rels").Open(), new UTF8Encoding(false)))
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rIdImage\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/p.png\"/></Relationships>");
            using var image = zip.CreateEntry("word/media/p.png").Open();
            image.Write(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        }
        stream.Position = 0;
        var result = new Converter().ConvertStream(stream);
        Assert.Contains(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
        var directory = Path.Combine(Path.GetTempPath(), "docx-to-html-assets-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var output = Path.Combine(directory, "out.html");
            Exporter.WriteFiles(result, output);
            var doc = new HtmlParser().ParseDocument(File.ReadAllText(output));
            var src = doc.QuerySelector("img")!.GetAttribute("src")!;
            Assert.StartsWith("out.assets/", src);
            Assert.True(File.Exists(Path.Combine(directory, Uri.UnescapeDataString(src))));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void EmbeddedObjectUsesSafeRasterPreviewAndReportsLostBehavior()
    {
        const string v = "urn:schemas-microsoft-com:vml";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:v=\"{v}\" xmlns:r=\"{r}\"><w:r><w:object><v:shape alt=\"Preview\"><v:imagedata r:id=\"image\"/></v:shape></w:object></w:r></w:p>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Target=\"media/p.png\"/></Relationships>";
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        var result = new Converter().ConvertXml(xml, [new("word/_rels/document.xml.rels", "application/xml", Encoding.UTF8.GetBytes(rels)), new("word/media/p.png", "image/png", png)]);
        Assert.Equal("Preview", new HtmlParser().ParseDocument(result.Html).QuerySelector("img")?.GetAttribute("alt"));
        Assert.Contains(result.Diagnostics, d => d.Code == "CONTENT_OMITTED");
    }

    [Fact]
    public void PackageStreamIsLeftOpenAndFlatOpcIsAccepted()
    {
        var xml = Wrap(P("Package"));
        using var stream = Package(xml);
        var result = new Converter().ConvertStream(stream);
        Assert.True(stream.CanRead);
        Assert.Contains("Package", result.Html);
        string flat = $"<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\"><pkg:part pkg:name=\"/word/document.xml\" pkg:contentType=\"application/xml\"><pkg:xmlData>{xml}</pkg:xmlData></pkg:part></pkg:package>";
        Assert.Equal(result.Html, new Converter().ConvertFlatOpc(flat).Html);
    }

    [Fact]
    public void PackageMainPartIsResolvedFromRelationship()
    {
        using var stream = Package(Wrap(P("Relocated")), "custom/main.xml");
        var result = new Converter().ConvertStream(stream);
        Assert.Contains("Relocated", result.Html);
    }

    [Fact]
    public void FlatOpcBinaryPartsProduceResolvableAssets()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var doc = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\"><w:body><w:p><w:r><w:drawing><a:blip r:embed=\"img\"/></w:drawing></w:r></w:p></w:body></w:document>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"img\" Target=\"media/p.png\"/></Relationships>";
        const string image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
        var flat = $"<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\"><pkg:part pkg:name=\"/word/document.xml\"><pkg:xmlData>{doc}</pkg:xmlData></pkg:part><pkg:part pkg:name=\"/word/_rels/document.xml.rels\"><pkg:xmlData>{rels}</pkg:xmlData></pkg:part><pkg:part pkg:name=\"/word/media/p.png\"><pkg:binaryData>{image}</pkg:binaryData></pkg:part></pkg:package>";
        var result = new Converter().ConvertFlatOpc(flat);
        Assert.Single(result.Assets);
        Assert.Contains("data:image/png;base64,", Exporter.InlineHtml(result));
        Assert.Contains(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
    }

    [Fact]
    public void FileInputMatchesStreamInputWithoutChangingSource()
    {
        var directory = Path.Combine(Path.GetTempPath(), "docx-to-html-input-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            using var package = Package(Wrap(P("file")));
            var bytes = package.ToArray();
            var path = Path.Combine(directory, "input.docx");
            File.WriteAllBytes(path, bytes);
            var converter = new Converter();
            Assert.Equal(converter.ConvertStream(package).Html, converter.ConvertFile(path).Html);
            Assert.Equal(bytes, File.ReadAllBytes(path));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void SiblingExportRejectsOverwrite()
    {
        string directory = Path.Combine(Path.GetTempPath(), "docx-to-html-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var result = new Converter().ConvertXml(Wrap(P("Content")));
            var path = Path.Combine(directory, "out.html");
            Exporter.WriteFiles(result, path);
            Assert.Throws<IOException>(() => Exporter.WriteFiles(result, path));
            Assert.Equal(result.Html, File.ReadAllText(path));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void SiblingExportDoesNotFollowOutputSymlinks()
    {
        var directory = Path.Combine(Path.GetTempPath(), "docx-to-html-link-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var target = Path.Combine(directory, "target.html");
            var output = Path.Combine(directory, "output.html");
            File.WriteAllText(target, "untouched");
            File.CreateSymbolicLink(output, target);
            Assert.Throws<IOException>(() => Exporter.WriteFiles(new Converter().ConvertXml(Wrap(P("new"))), output, new() { Overwrite = true }));
            Assert.Equal("untouched", File.ReadAllText(target));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void CliConvertsPackageAndSeparatesDiagnostics()
    {
        string directory = Path.Combine(Path.GetTempPath(), "docx-to-html-cli-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            string input = Path.Combine(directory, "input.docx");
            using (var package = Package(Wrap(P("1. One") + P("2. Two")))) File.WriteAllBytes(input, package.ToArray());
            var root = new DirectoryInfo(AppContext.BaseDirectory);
            while (root is not null && !File.Exists(Path.Combine(root.FullName, "DocxToHtml.slnx"))) root = root.Parent;
            Assert.NotNull(root);
            var configuration = new DirectoryInfo(AppContext.BaseDirectory).Parent!.Name;
            var dll = Path.Combine(root.FullName, "src", "DocxToHtml.Cli", "bin", configuration, "net10.0", "DocxToHtml.Cli.dll");
            var start = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "inline", "--stdout" }) start.ArgumentList.Add(arg);
            using var process = Process.Start(start)!;
            var html = process.StandardOutput.ReadToEnd();
            var errors = process.StandardError.ReadToEnd();
            process.WaitForExit();
            Assert.Equal(0, process.ExitCode);
            Assert.Equal(2, new HtmlParser().ParseDocument(html).QuerySelectorAll("ol li").Length);
            Assert.Contains("LIST_INFERRED", errors);
            Assert.DoesNotContain("LIST_INFERRED", html);

            var output = Path.Combine(directory, "out.zip");
            var report = Path.Combine(directory, "report.json");
            var zipStart = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "zip", "--output", output, "--report", report, "--full-document", "--title", "Test" }) zipStart.ArgumentList.Add(arg);
            using var zipProcess = Process.Start(zipStart)!;
            Assert.Equal("", zipProcess.StandardOutput.ReadToEnd());
            _ = zipProcess.StandardError.ReadToEnd();
            zipProcess.WaitForExit();
            Assert.Equal(0, zipProcess.ExitCode);
            using var archive = ZipFile.OpenRead(output);
            using var reader = new StreamReader(archive.GetEntry("index.html")!.Open());
            Assert.Contains("<title>Test</title>", reader.ReadToEnd());
            Assert.Contains("LIST_INFERRED", File.ReadAllText(report));

            var fileOutput = Path.Combine(directory, "out.html");
            var fileStart = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--output", fileOutput }) fileStart.ArgumentList.Add(arg);
            using var fileProcess = Process.Start(fileStart)!;
            Assert.Equal("", fileProcess.StandardOutput.ReadToEnd());
            _ = fileProcess.StandardError.ReadToEnd();
            fileProcess.WaitForExit();
            Assert.Equal(0, fileProcess.ExitCode);
            Assert.Equal(2, new HtmlParser().ParseDocument(File.ReadAllText(fileOutput)).QuerySelectorAll("ol li").Length);

            var failure = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--output", fileOutput }) failure.ArgumentList.Add(arg);
            using var failedProcess = Process.Start(failure)!;
            Assert.Equal("", failedProcess.StandardOutput.ReadToEnd());
            Assert.Contains("already exists", failedProcess.StandardError.ReadToEnd());
            failedProcess.WaitForExit();
            Assert.Equal(1, failedProcess.ExitCode);

            var invalid = new ProcessStartInfo("dotnet") { RedirectStandardError = true };
            invalid.ArgumentList.Add(dll);
            using var invalidProcess = Process.Start(invalid)!;
            _ = invalidProcess.StandardError.ReadToEnd();
            invalidProcess.WaitForExit();
            Assert.Equal(2, invalidProcess.ExitCode);
        }
        finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NumberingDefinitionsControlNestedOrderedAndBulletLists(bool surrounding)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        string Item(string text, int level) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + Item("Parent", 0) + Item("Child", 1) + (surrounding ? P("after") : "")), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
        var doc = new HtmlParser().ParseDocument(result.Html);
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
        var result = new Converter().ConvertXml(xml, [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
        Assert.Equal(type, new HtmlParser().ParseDocument(result.Html).QuerySelector("ol")?.GetAttribute("type"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "NUMBERING_FORMAT");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedNumberingPatternsPreserveTextAndAreDiagnosed(bool surrounding)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"chicago\"/><w:lvlText w:val=\"[%1]\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + item + (surrounding ? P("after") : "")),
            [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
        Assert.Equal("Item", new HtmlParser().ParseDocument(result.Html).QuerySelector("li")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "NUMBERING_FORMAT");
        Assert.Contains(result.Diagnostics, d => d.Code == "NUMBERING_PATTERN");
    }

    [Fact]
    public void TableSpansPreserveContinuationTextAndUncertainCellsRemainData()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("A") + "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/></w:tcPr>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(table.Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\">"));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Empty(doc.QuerySelectorAll("th"));
        Assert.Equal("2", doc.QuerySelector("td")?.GetAttribute("colspan"));
        Assert.Equal("2", doc.QuerySelector("td")?.GetAttribute("rowspan"));
        Assert.Equal("AB", doc.QuerySelector("td")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void InvalidTableSpansAreReportedAndGridLimitsAreEnforced()
    {
        var invalid = "<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"0\"/></w:tcPr>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var converter = new Converter();
        var result = converter.ConvertXml(Wrap(invalid));
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_GRID_INVALID");
        Assert.Equal(2, new HtmlParser().ParseDocument(result.Html).QuerySelectorAll("td").Length);
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(Wrap(invalid), options: new() { MaxTableColumns = 1 }));
    }

    [Fact]
    public void InvalidVerticalMergeRetainsTextAndIsDiagnosed()
    {
        var xml = Wrap("<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + P("kept") + "</w:tc></w:tr></w:tbl>");
        var result = new Converter().ConvertXml(xml);
        Assert.Equal("kept", new HtmlParser().ParseDocument(result.Html).QuerySelector("td")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_INVALID");
    }

    [Fact]
    public void LegacyHorizontalMergesPreserveCellContentAndHeaderAssociations()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/></w:tcPr>" + P("Group") + "</w:tc><w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("Name") + "</w:tc></w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Single(doc.QuerySelectorAll("thead th"));
        var header = doc.QuerySelector("thead th")!;
        Assert.Equal("2", header.GetAttribute("colspan"));
        Assert.Equal("GroupName", header.TextContent);
        Assert.All(doc.QuerySelectorAll("tbody td"), td => Assert.Equal(header.Id, td.GetAttribute("headers")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CombinedHorizontalAndVerticalMergesUseOneLogicalCell(bool surrounding)
    {
        string Cell(string horizontal, string vertical, string text) => $"<w:tc><w:tcPr><w:hMerge{(horizontal == "restart" ? " w:val=\"restart\"" : "")}/><w:vMerge{(vertical == "restart" ? " w:val=\"restart\"" : "")}/></w:tcPr>{P(text)}</w:tc>";
        var table = "<w:tbl><w:tr>" + Cell("restart", "restart", "A") + Cell("continue", "restart", "") + "</w:tr><w:tr>" + Cell("restart", "continue", "") + Cell("continue", "continue", "B") + "</w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(surrounding ? P("before") + table + P("after") : table));
        var cells = new HtmlParser().ParseDocument(result.Html).QuerySelectorAll("td");
        Assert.Single(cells);
        Assert.Equal("2", cells[0].GetAttribute("colspan"));
        Assert.Equal("2", cells[0].GetAttribute("rowspan"));
        Assert.Equal("AB", cells[0].TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void InconsistentCombinedMergesAreReportedWithoutLosingContent()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("A") + "</w:tc>" +
            "<w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("B") + "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge/></w:tcPr>" + P("C") +
            "</w:tc><w:tc><w:tcPr><w:hMerge/><w:vMerge/></w:tcPr>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var cells = new HtmlParser().ParseDocument(result.Html).QuerySelectorAll("td");
        Assert.Equal(2, cells.Length);
        Assert.Equal("AB", cells[0].TextContent);
        Assert.Equal("CD", cells[1].TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_COMPLEX");
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_INVALID");
    }

    [Fact]
    public void NestedTableInMergeContinuationIsPreserved()
    {
        var nested = "<w:tbl><w:tr><w:tc>" + P("nested") + "</w:tc></w:tr></w:tbl>";
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("outer") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + nested + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("nested", doc.QuerySelector("td > table td")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_CONTENT");
    }

    [Fact]
    public void NonTextContentInMergeContinuationIsPreserved()
    {
        var table = "<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("start") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:br w:type=\"page\"/></w:r></w:p></w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.NotNull(doc.QuerySelector("td [data-docx-break=page]"));
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_CONTENT");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedInlineWrappersRetainNestedBreaksAndReportLostLeaves(bool surrounding)
    {
        var paragraph = "<w:p><w:customWrapper><w:r><w:br w:type=\"page\"/></w:r></w:customWrapper><w:r><w:sym w:font=\"Symbol\" w:char=\"F020\"/></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + paragraph + (surrounding ? P("after") : "")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.NotNull(doc.QuerySelector("p [data-docx-break=page]"));
        Assert.Contains(result.Diagnostics, d => d.Code == "INLINE_WRAPPER_UNSUPPORTED");
        Assert.Contains(result.Diagnostics, d => d.Code == "INLINE_OMITTED");
    }

    [Fact]
    public void CombinedMergedHeadersAssociateWithEveryCoveredDataColumn()
    {
        string Header(string horizontal, string vertical) => $"<w:tc><w:tcPr><w:hMerge w:val=\"{horizontal}\"/><w:vMerge w:val=\"{vertical}\"/></w:tcPr>{P(horizontal == "restart" && vertical == "restart" ? "Group" : "")}</w:tc>";
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr>" + Header("restart", "restart") + Header("continue", "restart") +
            "</w:tr><w:tr><w:trPr><w:tblHeader/></w:trPr>" + Header("restart", "continue") + Header("continue", "continue") +
            "</w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = new HtmlParser().ParseDocument(result.Html);
        var header = Assert.Single(doc.QuerySelectorAll("thead th"));
        Assert.Equal("2", header.GetAttribute("colspan"));
        Assert.Equal("2", header.GetAttribute("rowspan"));
        Assert.All(doc.QuerySelectorAll("tbody td"), cell => Assert.Equal(header.Id, cell.GetAttribute("headers")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InconsistentMergedHeadersDoNotInventHeaderAssociations(bool surrounding)
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:hMerge w:val=\"restart\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("Header") +
            "</w:tc><w:tc><w:tcPr><w:hMerge/></w:tcPr>" + P("More") + "</w:tc></w:tr><w:tr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + table + (surrounding ? P("after") : "")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.All(doc.QuerySelectorAll("tbody td"), cell => Assert.Null(cell.GetAttribute("headers")));
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_COMPLEX");
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_COMPLEX_HEADERS");
    }

    [Fact]
    public void IrregularTableHeadersAreReportedWithoutInventingAssociations()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("A") + "</w:tc><w:tc>" + P("B") +
            "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Null(doc.QuerySelector("tbody td")?.GetAttribute("headers"));
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_COMPLEX_HEADERS");
    }

    [Fact]
    public void VerticalMergeDoesNotCrossTableRowGroups()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>" + P("header") +
            "</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" + P("body") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(table));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Null(doc.QuerySelector("thead th")?.GetAttribute("rowspan"));
        Assert.Equal("body", doc.QuerySelector("tbody td")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_MERGE_INVALID");
    }

    [Fact]
    public void TypedMarkerMismatchAndIsolatedNumberRemainParagraphs()
    {
        var html = new Converter().ConvertXml(Wrap(P("1. One") + P("2) Two") + P("3.14 is pi"))).Html;
        var doc = new HtmlParser().ParseDocument(html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.Equal(3, doc.QuerySelectorAll("p").Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConsecutiveDatesAreNotInferredAsNumberedLists(bool surrounding)
    {
        var dates = P("1. January 2026") + P("2. January 2026") + P("3. 2. 2026") + P("4. 2. 2026");
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + dates + (surrounding ? P("after") : "")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "LIST_INFERRED");
    }

    [Fact]
    public void ExplicitHeadingsAreNotReclassifiedAsTypedLists()
    {
        string Heading(string text) => $"<w:p><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(Heading("1. First") + Heading("2. Second"))).Html);
        Assert.Equal(2, doc.QuerySelectorAll("h2").Length);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
    }

    [Fact]
    public void NumberedExplicitHeadingRetainsBothSemantics()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var xml = Wrap("<w:p><w:pPr><w:outlineLvl w:val=\"1\"/><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html);
        Assert.Equal("Heading", doc.QuerySelector("ol > li > h2")?.TextContent);
    }

    [Fact]
    public void TypedHyphensNeedACoherentRun()
    {
        var result = new Converter().ConvertXml(Wrap(P("- First") + P("- Second") + P("Normal") + P("- incidental")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ul > li").Length);
        Assert.Equal("- incidental", doc.QuerySelectorAll("body > p")[1].TextContent);
    }

    [Fact]
    public void ExplicitNumberingContinuesAfterAnInterruptedList()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        string Item(string text) => $"<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Item("First") + P("interruption") + Item("Next")), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
        var lists = new HtmlParser().ParseDocument(result.Html).QuerySelectorAll("ol");
        Assert.Equal("3", lists[0].GetAttribute("start"));
        Assert.Equal("4", lists[1].GetAttribute("start"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NumberingInstanceStartOverrideIsPreserved(bool surrounding)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride></w:num></w:numbering>";
        var xml = Wrap((surrounding ? P("before") : "") + "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>" + (surrounding ? P("after") : ""));
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html);
        Assert.Equal("7", doc.QuerySelector("ol")?.GetAttribute("start"));
    }

    [Fact]
    public void NumberingPropertiesMergeWithParagraphStyle()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"List\"><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"List\"/><w:numPr><w:ilvl w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles)), new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html);
        Assert.Equal("Item", doc.QuerySelector("ul li")?.TextContent);
    }

    [Theory]
    [InlineData("0", "2")]
    [InlineData("1", null)]
    public void NumberingRestartOverridesControlNestedContinuity(string restart, string? expectedStart)
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"decimal\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"decimal\"/><w:lvlRestart w:val=\"{restart}\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        string Item(string text, int level) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var html = new Converter().ConvertXml(Wrap(Item("parent 1", 0) + Item("child 1", 1) + Item("parent 2", 0) + Item("child 2", 1)), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html;
        var nested = new HtmlParser().ParseDocument(html).QuerySelectorAll("ol > li > ol");
        Assert.Equal(2, nested.Length);
        Assert.Equal(expectedStart, nested[1].GetAttribute("start"));
    }

    [Fact]
    public void IndentedContinuationParagraphAndTableStayInListItem()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var continuation = "<w:p><w:pPr><w:ind w:left=\"720\"/></w:pPr><w:r><w:t>Continuation</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tblPr><w:tblInd w:w=\"720\" w:type=\"dxa\"/></w:tblPr><w:tr><w:tc>" + P("Cell") + "</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + item + continuation + table + P("after")), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("ul > li > p").Length);
        Assert.Equal("Cell", doc.QuerySelector("ul > li > table td")?.TextContent);
        Assert.Equal("after", doc.QuerySelector("body > p:last-child")?.TextContent);
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == "LIST_CONTINUATION_INFERRED"));
        var noInference = new Converter().ConvertXml(Wrap(item + continuation + table), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))], new() { InferListContinuations = false });
        Assert.Null(new HtmlParser().ParseDocument(noInference.Html).QuerySelector("li table"));
    }

    [Fact]
    public void UnindentedFollowingTableIsNotAbsorbedByList()
    {
        var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tr><w:tc>" + P("Cell") + "</w:tc></w:tr></w:tbl>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(item + table), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]).Html);
        Assert.NotNull(doc.QuerySelector("body > table"));
        Assert.Null(doc.QuerySelector("li table"));
    }

    [Fact]
    public void InputLimitsAndCancellationAreEnforced()
    {
        Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml(Wrap(P("data")), options: new() { MaxXmlCharacters = 10 }));
        Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml(Wrap(P("one") + P("two")), options: new() { MaxInferenceWork = 1 }));
        using var source = Package(Wrap(P("data")));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => new Converter().ConvertStream(source, cancellationToken: cancellation.Token));
    }

    [Fact]
    public void PackageAndSupportingPartLimitsRejectInvalidNamesAndDuplicates()
    {
        var converter = new Converter();
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(Wrap(P("x")), [new("../outside.xml", "application/xml", [])]));
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(Wrap(P("x")), [new("word/a.xml", "application/xml", []), new("word/b.xml", "application/xml", [])], new() { MaxParts = 1 }));
        using var package = Package(Wrap(P("x")));
        Assert.Throws<InvalidDataException>(() => converter.ConvertStream(package, new() { MaxPackageBytes = 10 }));
        Assert.True(package.CanRead);
        package.Position = 0;
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, true))
        using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open())) writer.Write(Wrap(P("duplicate")));
        package.Position = 0;
        Assert.Throws<InvalidDataException>(() => converter.ConvertStream(package));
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
    public void DeepAndSkippedHeadingsRetainRanksAndDiagnostics()
    {
        var xml = Wrap("<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>One</w:t></w:r></w:p>" +
                       "<w:p><w:pPr><w:outlineLvl w:val=\"7\"/></w:pPr><w:r><w:t>Eight</w:t></w:r></w:p>" +
                       "<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>Again</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("Eight", doc.QuerySelector("[role=heading][aria-level='8']")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADING_GAP");
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADING_REPEATED_H1");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContextualTableHeaderInferenceRequiresDistinctEvidence(bool surrounding)
    {
        string Cell(string text, bool bold) => $"<w:tc><w:p><w:r>{(bold ? "<w:rPr><w:b/></w:rPr>" : "")}<w:t>{text}</w:t></w:r></w:p></w:tc>";
        string Table(bool bold) => $"<w:tbl><w:tr>{Cell("Name", bold)}{Cell("Count", bold)}</w:tr><w:tr>{Cell("Items", false)}{Cell("4", false)}</w:tr></w:tbl>";
        var converter = new Converter();
        var inferred = converter.ConvertXml(Wrap((surrounding ? P("before") : "") + Table(true) + (surrounding ? P("after") : "")));
        Assert.Equal(2, new HtmlParser().ParseDocument(inferred.Html).QuerySelectorAll("thead th").Length);
        Assert.Contains(inferred.Diagnostics, d => d.Code == "TABLE_HEADER_INFERRED");
        Assert.Empty(new HtmlParser().ParseDocument(converter.ConvertXml(Wrap(Table(false))).Html).QuerySelectorAll("th"));
        Assert.Empty(new HtmlParser().ParseDocument(converter.ConvertXml(Wrap(Table(true)), options: new() { InferTableSemantics = false }).Html).QuerySelectorAll("th"));
        var singleRow = $"<w:tbl><w:tr>{Cell("Emphasized", true)}{Cell("Data", true)}</w:tr></w:tbl>";
        Assert.Empty(new HtmlParser().ParseDocument(converter.ConvertXml(Wrap(singleRow)).Html).QuerySelectorAll("th"));
    }

    [Theory]
    [InlineData("1", true)]
    [InlineData("0", false)]
    public void ConditionalTableStyleFormattingFollowsTableLook(string enabled, bool inferredHeader)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"table\" w:styleId=\"Table\"><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>";
        var table = $"<w:tbl><w:tblPr><w:tblStyle w:val=\"Table\"/><w:tblLook w:firstRow=\"{enabled}\"/></w:tblPr><w:tr><w:tc>{P("Name")}</w:tc><w:tc>{P("Count")}</w:tc></w:tr><w:tr><w:tc>{P("Value")}</w:tc><w:tc>{P("1")}</w:tc></w:tr></w:tbl>";
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")), [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(inferredHeader, doc.QuerySelector("thead") is not null);
    }

    [Fact]
    public void UnsupportedConditionalTableStyleIsReported()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"table\" w:styleId=\"Table\"><w:tblStylePr w:type=\"band1Horz\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style></w:styles>";
        var xml = Wrap("<w:tbl><w:tblPr><w:tblStyle w:val=\"Table\"/></w:tblPr><w:tr><w:tc>" + P("Text") + "</w:tc></w:tr></w:tbl>");
        var result = new Converter().ConvertXml(xml, [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))]);
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_STYLE_PARTIAL");
    }

    [Fact]
    public void MappedComplexHeadersAndFooterHaveAssociations()
    {
        string Cell(string text, int span = 1) => $"<w:tc><w:tcPr><w:gridSpan w:val=\"{span}\"/></w:tcPr>{P(text)}</w:tc>";
        var table = $"<w:tbl><w:tr>{Cell("Group", 2)}</w:tr><w:tr>{Cell("A")}{Cell("B")}</w:tr><w:tr>{Cell("one")}{Cell("two")}</w:tr><w:tr>{Cell("sum")}{Cell("3")}</w:tr></w:tbl>";
        var options = new ConversionOptions { InferTableSemantics = false, TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 2, FooterRows: 1) } };
        var result = new Converter().ConvertXml(Wrap(P("before") + table + P("after")), options: options);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("thead tr").Length);
        Assert.Equal(1, doc.QuerySelectorAll("tfoot tr").Length);
        var group = doc.QuerySelector("thead tr:first-child th")!;
        var leaf = doc.QuerySelector("thead tr:nth-child(2) th")!;
        var headers = doc.QuerySelector("tbody td")!.GetAttribute("headers")!.Split(' ');
        Assert.Contains(group.Id, headers);
        Assert.Contains(leaf.Id, headers);
    }

    [Fact]
    public void ExplicitHeaderWinsOverMappingAndInvalidMappingsFail()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("H") + "</w:tc></w:tr><w:tr><w:tc>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var converter = new Converter();
        var html = converter.ConvertXml(Wrap(table), options: new() { InferTableSemantics = false, TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 0) } }).Html;
        Assert.NotNull(new HtmlParser().ParseDocument(html).QuerySelector("thead th"));
        Assert.Throws<ArgumentException>(() => converter.ConvertXml(Wrap(table), options: new() { TableMappings = new Dictionary<int, TableMapping> { [1] = new(HeaderRows: 2, FooterRows: 1) } }));
        Assert.Throws<ArgumentException>(() => converter.ConvertXml(Wrap(table), options: new() { TableMappings = new Dictionary<int, TableMapping> { [2] = new(HeaderRows: 1) } }));
    }

    [Fact]
    public void ExplicitTableCaptionIsPreservedWithoutInventingOne()
    {
        var body = "<w:tr><w:tc>" + P("D") + "</w:tc></w:tr>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap("<w:tbl><w:tblPr><w:tblCaption w:val=\"Inventory\"/></w:tblPr>" + body + "</w:tbl><w:tbl>" + body + "</w:tbl>")).Html);
        Assert.Equal("Inventory", doc.QuerySelector("table:first-child caption")?.TextContent);
        Assert.Null(doc.QuerySelector("table:last-child caption"));
    }

    [Fact]
    public void GeneratedHeaderIdsDoNotCollideWithBookmarks()
    {
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("H") + "</w:tc></w:tr><w:tr><w:tc>" + P("D") + "</w:tc></w:tr></w:tbl>";
        var bookmark = "<w:p><w:bookmarkStart w:name=\"docx-t1-h1\" w:id=\"1\"/><w:r><w:t>Target</w:t></w:r></w:p>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(table + bookmark)).Html);
        Assert.NotEqual(doc.QuerySelector("th")!.Id, doc.QuerySelector("span[id]")!.Id);
        Assert.Equal(doc.QuerySelector("th")!.Id, doc.QuerySelector("td")!.GetAttribute("headers"));
    }

    [Fact]
    public void UnsafeHyperlinksRetainTextAndReport()
    {
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"bad\" Target=\"javascript:alert(1)\" TargetMode=\"External\"/></Relationships>";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:hyperlink r:id=\"bad\"><w:r><w:t>Click</w:t></w:r></w:hyperlink></w:p>";
        var result = new Converter().ConvertXml(xml, [new("word/_rels/document.xml.rels", "application/xml", Encoding.UTF8.GetBytes(rels))]);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("Click", doc.Body!.TextContent);
        Assert.Null(doc.QuerySelector("a"));
        Assert.Contains(result.Diagnostics, d => d.Code == "LINK_BLOCKED");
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
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(linked, doc.QuerySelector("a") is not null);
        Assert.Equal("Link text", doc.Body!.TextContent);
    }

    [Fact]
    public void ComplexHyperlinkFieldPreservesDisplayedResultInContext()
    {
        var field = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> HYPERLINK </w:instrText></w:r><w:r><w:instrText>\"https://example.test/\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Link</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(P("before") + field + P("after")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("https://example.test/", doc.QuerySelector("a")?.GetAttribute("href"));
        Assert.Equal("Link", doc.QuerySelector("a")?.TextContent);
        Assert.DoesNotContain("HYPERLINK", doc.Body!.TextContent);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "FIELD_RESULT_ONLY");
    }

    [Fact]
    public void HyperlinkFieldRetainsAnExternalFragment()
    {
        var xml = Wrap("<w:p><w:fldSimple w:instr=\"HYPERLINK &quot;https://example.test/page&quot; \\l &quot;part 1&quot;\"><w:r><w:t>Link</w:t></w:r></w:fldSimple></w:p>");
        var link = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html).QuerySelector("a");
        Assert.Equal("https://example.test/page#part%201", link?.GetAttribute("href"));
    }

    [Fact]
    public void InternalLinksResolveWordGeneratedBookmarkNames()
    {
        var xml = Wrap("<w:p><w:hyperlink w:anchor=\"_Toc 1\"><w:r><w:t>Jump</w:t></w:r></w:hyperlink></w:p><w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Toc 1\"/><w:r><w:t>Target</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html);
        var id = doc.QuerySelector("span[id]")!.Id;
        Assert.NotNull(id);
        Assert.DoesNotContain(" ", id);
        Assert.Equal("#" + Uri.EscapeDataString(id), doc.QuerySelector("a")?.GetAttribute("href"));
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
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal(type, doc.QuerySelector("section")?.GetAttribute("data-docx-section-break"));
        Assert.Equal("true", doc.QuerySelector("p")?.GetAttribute("data-docx-page-break-before"));
        Assert.Empty(doc.QuerySelectorAll("[data-docx-break]"));
    }

    [Fact]
    public void TerminalSectionPropertiesDoNotCreateEmptySection()
    {
        var paragraph = "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Last</w:t></w:r></w:p>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(paragraph + "<w:sectPr/>")).Html);
        Assert.Single(doc.QuerySelectorAll("section"));
        Assert.Equal("Last", doc.QuerySelector("section")?.TextContent);
    }

    [Fact]
    public void SingleSectionBreakKindIsNotDiscarded()
    {
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(P("Content") + "<w:sectPr><w:type w:val=\"oddPage\"/></w:sectPr>")).Html);
        Assert.Equal("oddPage", doc.QuerySelector("section")?.GetAttribute("data-docx-section-break"));
        Assert.Equal("Content", doc.QuerySelector("section")?.TextContent);
    }

    [Fact]
    public void SemanticFormattingIsOptInAndTextIsEscaped()
    {
        var xml = Wrap("<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t xml:space=\"preserve\"> &amp; &lt; å </w:t></w:r></w:p>");
        var converter = new Converter();
        var normal = converter.ConvertXml(xml);
        var semantic = converter.ConvertXml(xml, options: new() { SemanticBoldItalic = true });
        var first = new HtmlParser().ParseDocument(normal.Html);
        var second = new HtmlParser().ParseDocument(semantic.Html);
        Assert.Null(first.QuerySelector("strong, em"));
        Assert.NotNull(second.QuerySelector("strong em"));
        Assert.Equal(" & < å ", second.Body!.TextContent);
        Assert.DoesNotContain("< å", semantic.Html);
        Assert.Empty(second.QuerySelectorAll("[style]"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CharacterStyleMappingsExpressExplicitInlineSemantics(bool surrounding)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"Important\"/></w:style><w:style w:type=\"character\" w:styleId=\"Important\"/></w:styles>";
        var paragraph = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/><w:b/></w:rPr><w:t>Important</w:t></w:r>" +
            "<w:r><w:rPr><w:rStyle w:val=\"Other\"/></w:rPr><w:t>ordinary</w:t></w:r></w:p>";
        var options = new ConversionOptions
        {
            InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Important"] = InlineSemanticStyle.Strong },
            SemanticBoldItalic = true
        };
        var result = new Converter().ConvertXml(Wrap((surrounding ? P("before") : "") + paragraph + (surrounding ? P("after") : "")),
            [new("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles))], options);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("Important", doc.QuerySelector("strong")?.TextContent);
        Assert.Single(doc.QuerySelectorAll("strong"));
        Assert.DoesNotContain(doc.QuerySelectorAll("strong"), element => element.TextContent.Contains("ordinary", StringComparison.Ordinal));
    }

    [Fact]
    public void DirectCharacterStyleMappingOverridesInheritedMapping()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"Base\"/></w:style><w:style w:type=\"character\" w:styleId=\"Base\"/></w:styles>";
        var text = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/><w:b/></w:rPr><w:t>Mapped</w:t></w:r></w:p>";
        var part = new SupportingPart("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles));
        var options = new ConversionOptions { InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Base"] = InlineSemanticStyle.Strong, ["Child"] = InlineSemanticStyle.Emphasis } };
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(text), [part], options).Html);
        Assert.Equal("Mapped", doc.QuerySelector("em")?.TextContent);
        Assert.Empty(doc.QuerySelectorAll("strong"));
        Assert.NotNull(doc.QuerySelector("[data-docx-bold=true]"));
        Assert.Throws<ArgumentException>(() => new Converter().ConvertXml(Wrap(text), options: new() { InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Bad"] = (InlineSemanticStyle)4 } }));
    }

    [Fact]
    public void LanguageDirectionAndSubscriptSurviveFormatting()
    {
        var xml = Wrap("<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/><w:lang w:val=\"ar\"/><w:vertAlign w:val=\"subscript\"/></w:rPr><w:t>س</w:t></w:r></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html);
        Assert.Equal("rtl", doc.QuerySelector("p")?.GetAttribute("dir"));
        Assert.Equal("ar", doc.QuerySelector("span")?.GetAttribute("lang"));
        Assert.Equal("rtl", doc.QuerySelector("span")?.GetAttribute("dir"));
        Assert.Equal("س", doc.QuerySelector("sub")?.TextContent);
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
        var standalone = new HtmlParser().ParseDocument(converter.ConvertXml(Wrap(heading)).Html);
        var context = new HtmlParser().ParseDocument(converter.ConvertXml(Wrap(P("before") + heading + P("after"))).Html);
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
            var doc = new HtmlParser().ParseDocument(converter.ConvertXml(xml).Html);
            Assert.Equal(text, doc.QuerySelector(selector)?.TextContent);
            if (surrounded)
            {
                Assert.Contains("before context", doc.Body!.TextContent);
                Assert.Contains("after context", doc.Body.TextContent);
            }
        }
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

    [Fact]
    public void DecorativeImagesHaveEmptyAltAndUnsupportedImagesAreReported()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\" xmlns:adec=\"http://schemas.microsoft.com/office/drawing/2017/decorative\"><w:r><w:drawing><wp:docPr><adec:decorative val=\"1\"/></wp:docPr><a:blip r:embed=\"img\"/></w:drawing></w:r></w:p>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"img\" Target=\"media/p.png\"/></Relationships>";
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        SupportingPart[] parts = [new("word/_rels/document.xml.rels", "application/xml", Encoding.UTF8.GetBytes(rels)), new("word/media/p.png", "image/png", png)];
        var result = new Converter().ConvertXml(xml, parts);
        Assert.Equal("", new HtmlParser().ParseDocument(result.Html).QuerySelector("img")?.GetAttribute("alt"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
        parts[1] = new("word/media/p.png", "image/svg+xml", Encoding.UTF8.GetBytes("<svg/>"));
        var unsupported = new Converter().ConvertXml(xml, parts);
        Assert.Empty(unsupported.Assets);
        Assert.Contains(unsupported.Diagnostics, d => d.Code == "IMAGE_UNSUPPORTED");
    }

    [Fact]
    public void ExternallyLinkedImagesAreOmittedWithoutFetching()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\"><w:r><w:drawing><a:blip r:embed=\"external\"/></w:drawing></w:r></w:p>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"external\" Target=\"https://example.invalid/image.png\" TargetMode=\"External\"/></Relationships>";
        var result = new Converter().ConvertXml(xml, [new("word/_rels/document.xml.rels", "application/xml", Encoding.UTF8.GetBytes(rels))]);
        Assert.Empty(result.Assets);
        Assert.Contains(result.Diagnostics, d => d.Code == "IMAGE_MISSING");
        Assert.Null(new HtmlParser().ParseDocument(result.Html).QuerySelector("img"));
    }

    [Fact]
    public void CorruptPackagesAndExcessiveDepthFailExplicitly()
    {
        using var bad = new MemoryStream(Encoding.UTF8.GetBytes("not a package"));
        Assert.ThrowsAny<Exception>(() => new Converter().ConvertStream(bad));
        var xml = Wrap("<w:p><w:r><w:t>text</w:t></w:r></w:p>");
        Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml(xml, options: new() { MaxXmlDepth = 2 }));
    }

    [Fact]
    public void XmlDepthIsBoundedBeforeBuildingTheDocumentTree()
    {
        var converter = new Converter();
        var paragraph = $"<w:p xmlns:w=\"{W}\"><w:r><w:t>ok</w:t></w:r></w:p>";
        Assert.Contains("ok", converter.ConvertXml(paragraph, options: new() { MaxXmlDepth = 3 }).Html);
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(paragraph, options: new() { MaxXmlDepth = 2 }));
        var deeplyNested = $"<w:p xmlns:w=\"{W}\">" + string.Concat(Enumerable.Repeat("<w:ins>", 5000)) +
            string.Concat(Enumerable.Repeat("</w:ins>", 5000)) + "</w:p>";
        Assert.Throws<InvalidDataException>(() => converter.ConvertXml(deeplyNested));
    }

    [Fact]
    public void EncryptedOrLegacyInputsHaveClearUnsupportedErrors()
    {
        using var encrypted = new MemoryStream([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0]);
        var exception = Assert.Throws<InvalidDataException>(() => new Converter().ConvertStream(encrypted));
        Assert.Contains("encrypted", exception.Message, StringComparison.OrdinalIgnoreCase);
        var old = Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml("<w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\"/>"));
        Assert.Contains("2003", old.Message);
    }

    [Fact]
    public void ExportVariantsPreserveSemanticDomAndRejectUnsafeMappings()
    {
        var result = new Converter().ConvertXml(Wrap(P("1. One") + P("2. Two")));
        var fragment = new HtmlParser().ParseDocument(Exporter.Html(result));
        var full = new HtmlParser().ParseDocument(Exporter.InlineHtml(result, new() { FullDocument = true, Title = "Demo", Language = "sv" }));
        Assert.Equal(fragment.Body!.InnerHtml, full.Body!.InnerHtml);
        Assert.Equal("sv", full.DocumentElement.GetAttribute("lang"));
        Assert.Equal("Demo", full.Title);
    }

    [Fact]
    public void LargeOrBoldTextAloneIsNotInferredAsHeading()
    {
        string Styled(string text, int size, bool bold, bool bodyOutline = false) => $"<w:p><w:pPr>{(bodyOutline ? "<w:outlineLvl w:val=\"9\"/>" : "")}</w:pPr><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var converter = new Converter();
        var isolated = converter.ConvertXml(Wrap(Styled("Large", 32, true)));
        var contextual = converter.ConvertXml(Wrap(Styled("before", 20, false) + Styled("large", 32, false) + Styled("body", 20, false) + Styled("explicit body", 32, true, true) + Styled("after", 20, false)));
        Assert.Empty(new HtmlParser().ParseDocument(isolated.Html).QuerySelectorAll("h1,h2,h3,h4,h5,h6,[role=heading]"));
        Assert.Empty(new HtmlParser().ParseDocument(contextual.Html).QuerySelectorAll("h1,h2,h3,h4,h5,h6,[role=heading]"));
    }

    [Fact]
    public void TableRowHeadersAndCorroboratedFooterAreRecognized()
    {
        string Cell(string text, bool bold = false) => $"<w:tc><w:p><w:r>{(bold ? "<w:rPr><w:b/></w:rPr>" : "")}<w:t>{text}</w:t></w:r></w:p></w:tc>";
        var header = "<w:tr><w:trPr><w:tblHeader/></w:trPr>" + Cell("Label") + Cell("Amount") + "</w:tr>";
        var row = "<w:tr>" + Cell("Widgets", true) + Cell("2") + "</w:tr>";
        var footer = "<w:tr>" + Cell("Total", true) + Cell("2") + "</w:tr>";
        var result = new Converter().ConvertXml(Wrap(P("before") + "<w:tbl>" + header + row + footer + "</w:tbl>" + P("after")));
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal("Widgets", doc.QuerySelector("tbody th[scope=row]")?.TextContent);
        Assert.Equal("Total", doc.QuerySelector("tfoot th")?.TextContent);
        var rowHead = doc.QuerySelector("tbody th")!.Id;
        Assert.Contains(rowHead!, doc.QuerySelector("tbody td")!.GetAttribute("headers")!.Split(' '));
        Assert.Contains(result.Diagnostics, d => d.Code == "TABLE_FOOTER_INFERRED");
        var withoutTotal = new Converter().ConvertXml(Wrap("<w:tbl>" + header + row + footer.Replace("Total", "Emphasis") + "</w:tbl>"));
        Assert.Empty(new HtmlParser().ParseDocument(withoutTotal.Html).QuerySelectorAll("tfoot"));
    }

    [Fact]
    public void NestedTablesRemainInsideTheirCells()
    {
        var nested = "<w:tbl><w:tr><w:tc>" + P("inner") + "</w:tc></w:tr></w:tbl>";
        var outer = "<w:tbl><w:tr><w:tc>" + P("outer") + nested + "</w:tc></w:tr></w:tbl>";
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(Wrap(P("before") + outer + P("after"))).Html);
        Assert.Equal("inner", doc.QuerySelector("table td table td")?.TextContent);
        Assert.Equal("after", doc.QuerySelector("body > p:last-child")?.TextContent);
    }

    [Fact]
    public void CommentsAreRemovedAndFinalRevisionsRetainVisibleText()
    {
        var xml = Wrap("<w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:t>Start</w:t><w:commentReference w:id=\"1\"/></w:r><w:commentRangeEnd w:id=\"1\"/><w:moveFrom><w:r><w:t>gone</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>kept</w:t></w:r></w:moveTo></w:p>");
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml).Html);
        Assert.Equal("Startkept", doc.Body!.TextContent);
    }

    [Fact]
    public void DeferredNotesEquationsAndHeadersAreReportedWithoutLeakingContent()
    {
        const string math = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:m=\"{math}\"><w:body>{P("before")}<w:p><w:r><w:footnoteReference w:id=\"1\"/><w:endnoteReference w:id=\"2\"/></w:r><m:oMath><m:r><m:t>equation</m:t></m:r></m:oMath></w:p>{P("after")}<w:sectPr><w:headerReference/></w:sectPr></w:body></w:document>";
        var result = new Converter().ConvertXml(xml);
        Assert.Equal(3, result.Diagnostics.Count(d => d.Code == "CONTENT_OMITTED"));
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADER_FOOTER_OMITTED");
        Assert.DoesNotContain("equation", result.Html);
        Assert.Contains("before", result.Html);
        Assert.Contains("after", result.Html);
    }

    [Fact]
    public void MissingNumberingIsDiagnosedWithoutInventingAList()
    {
        var xml = Wrap("<w:p><w:pPr><w:numPr><w:numId w:val=\"7\"/></w:numPr></w:pPr><w:r><w:t>Readable</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml);
        Assert.Contains(result.Diagnostics, d => d.Code == "NUMBERING_MISSING");
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Empty(doc.QuerySelectorAll("ol, ul"));
        Assert.Equal("Readable", doc.Body!.TextContent);
    }

    [Fact]
    public void ExplicitFormattingProducesStableDiagnosticsAndLocations()
    {
        var result = new Converter().ConvertXml(Wrap(P("before") + "<w:p><w:pPr><w:pStyle w:val=\"Missing\"/></w:pPr><w:r><w:t>kept</w:t></w:r></w:p>"));
        var diagnostic = Assert.Single(result.Diagnostics.Where(d => d.Code == "STYLE_MISSING"));
        Assert.Equal(DiagnosticSeverity.Warning, diagnostic.Severity);
        Assert.Equal("word/document.xml", diagnostic.Part);
        Assert.NotNull(diagnostic.Location);
        Assert.EndsWith("/p[2]", diagnostic.Location);
    }

    [Fact]
    public void SyntheticPackageCombinesSectionsNumberingTablesAndMedia()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var heading = "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>";
        var item = "<w:p><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var section = "<w:p><w:pPr><w:sectPr><w:type w:val=\"continuous\"/></w:sectPr></w:pPr><w:r><w:t>End section</w:t></w:r></w:p>";
        var table = "<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + P("Header") + "</w:tc></w:tr><w:tr><w:tc>" + P("Data") + "</w:tc></w:tr></w:tbl>";
        var image = "<w:p><w:r><w:drawing><wp:docPr descr=\"A square\"/><a:blip r:embed=\"image\"/></w:drawing></w:r></w:p>";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\"><w:body>{heading}{item}{section}{table}{image}<w:sectPr/></w:body></w:document>";
        using var stream = Package(xml);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            void Add(string name, string content) { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); writer.Write(content); }
            Add("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/p.png\"/><Relationship Id=\"numbering\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/></Relationships>");
            Add("word/numbering.xml", $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"decimal\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
            using var imageStream = zip.CreateEntry("word/media/p.png").Open();
            imageStream.Write(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        }
        stream.Position = 0;
        var result = new Converter().ConvertStream(stream);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal("Heading", doc.QuerySelector("section h1")?.TextContent);
        Assert.Equal("Item", doc.QuerySelector("section ol li")?.TextContent);
        Assert.Equal("Header", doc.QuerySelector("section thead th")?.TextContent);
        Assert.Equal("A square", doc.QuerySelector("section img")?.GetAttribute("alt"));
        Assert.Single(result.Assets);
    }
    private static MemoryStream Package(string xml, string mainPart = "word/document.xml")
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            void Add(string name, string content) { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); writer.Write(content); }
            Add("[Content_Types].xml", $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/{mainPart}\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"{mainPart}\"/></Relationships>");
            Add(mainPart, xml);
        }
        stream.Position = 0;
        return stream;
    }
}

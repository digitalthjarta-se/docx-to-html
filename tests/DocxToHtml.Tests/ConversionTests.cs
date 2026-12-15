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

    [Fact]
    public void ExplicitHeadingsSectionsAndBreaksSurviveContext()
    {
        var xml = Wrap(P("before") + "<w:p><w:pPr><w:outlineLvl w:val=\"1\"/><w:sectPr><w:type w:val=\"continuous\"/></w:sectPr></w:pPr><w:r><w:t>Heading</w:t><w:br w:type=\"page\"/></w:r></w:p>" + P("after") + "<w:sectPr/>");
        var result = new Converter().ConvertXml(xml);
        var doc = new HtmlParser().ParseDocument(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal("Heading", doc.QuerySelector("h2")?.TextContent);
        Assert.NotNull(doc.QuerySelector("h2 [data-docx-break=page]"));
        Assert.Equal("after", doc.QuerySelectorAll("section")[1].TextContent);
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

    [Fact]
    public void InheritedHeadingAndFormattingCanBeOverridden()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:styleId=\"custom\"><w:basedOn w:val=\"base\"/></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"custom\"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>" + P("after"));
        var part = new SupportingPart("word/styles.xml", "application/xml", Encoding.UTF8.GetBytes(styles));
        var doc = new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, [part]).Html);
        Assert.Equal("Heading", doc.QuerySelector("h3 [data-docx-bold=true]")?.TextContent);
    }

    [Fact]
    public void ContextualHeadingInferenceCanBeDisabled()
    {
        string Styled(string text, int size, bool bold) => $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        var xml = Wrap(Styled("Before", 20, false) + Styled("Title", 32, true) + Styled("After", 20, false));
        var result = new Converter().ConvertXml(xml);
        Assert.Equal("Title", new HtmlParser().ParseDocument(result.Html).QuerySelector("h2")?.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "HEADING_INFERRED");
        Assert.Null(new HtmlParser().ParseDocument(new Converter().ConvertXml(xml, options: new() { InferHeadings = false }).Html).QuerySelector("h2"));
    }

    [Fact]
    public void ImagesAreDeduplicatedAndExportedDeterministically()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var image = $"<w:r><w:drawing><wp:docPr descr=\"A diagram\"/><a:blip r:embed=\"rId1\"/></w:drawing></w:r>";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\"><w:body><w:p>{image}{image}</w:p></w:body></w:document>";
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
        using var zip = new ZipArchive(new MemoryStream(Exporter.Zip(result)));
        Assert.NotNull(zip.GetEntry(result.Assets[0].Name));
        Assert.NotNull(zip.GetEntry("report.json"));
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
            }
            finally { Directory.Delete(directory, true); }
        }

            [Fact]
            public void NumberingDefinitionsControlNestedOrderedAndBulletLists()
            {
                var numbers = $"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"bullet\"/></w:lvl></w:abstractNum><w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
                string Item(string text, int level) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
                var result = new Converter().ConvertXml(Wrap(P("before") + Item("Parent", 0) + Item("Child", 1) + P("after")), [new("word/numbering.xml", "application/xml", Encoding.UTF8.GetBytes(numbers))]);
                var doc = new HtmlParser().ParseDocument(result.Html);
                Assert.Equal("3", doc.QuerySelector("ol")?.GetAttribute("start"));
                Assert.Equal("Child", doc.QuerySelector("ol > li > ul > li")?.TextContent);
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
            public void TypedMarkerMismatchAndIsolatedNumberRemainParagraphs()
            {
                var html = new Converter().ConvertXml(Wrap(P("1. One") + P("2) Two") + P("3.14 is pi"))).Html;
                var doc = new HtmlParser().ParseDocument(html);
                Assert.Empty(doc.QuerySelectorAll("ol, ul"));
                Assert.Equal(3, doc.QuerySelectorAll("p").Length);
            }

            [Fact]
            public void InputLimitsAndCancellationAreEnforced()
            {
                Assert.Throws<InvalidDataException>(() => new Converter().ConvertXml(Wrap(P("data")), options: new() { MaxXmlCharacters = 10 }));
                using var source = Package(Wrap(P("data")));
                using var cancellation = new CancellationTokenSource();
                cancellation.Cancel();
                Assert.Throws<OperationCanceledException>(() => new Converter().ConvertStream(source, cancellationToken: cancellation.Token));
            }
    private static MemoryStream Package(string xml)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            void Add(string name, string content) { using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); writer.Write(content); }
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Add("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Add("word/document.xml", xml);
        }
        stream.Position = 0;
        return stream;
    }
}

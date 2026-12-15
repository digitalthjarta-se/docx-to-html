using System.IO.Compression;
using System.Text;
using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class PackageTests
{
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
        var doc = Html(result.Html);
        Assert.Equal(2, doc.QuerySelectorAll("section").Length);
        Assert.Equal("Heading", doc.QuerySelector("section h1")?.TextContent);
        Assert.Equal("Item", doc.QuerySelector("section ol li")?.TextContent);
        Assert.Equal("Header", doc.QuerySelector("section thead th")?.TextContent);
        Assert.Equal("A square", doc.QuerySelector("section img")?.GetAttribute("alt"));
        Assert.Single(result.Assets);
    }
}

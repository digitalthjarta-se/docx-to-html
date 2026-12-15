using System.IO.Compression;
using System.Text;
using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class ImageTests
{
    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void ImagesAreDeduplicatedAndExportedDeterministically(Context context)
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var image = $"<w:r><w:drawing><wp:docPr descr=\"A diagram\"/><a:blip r:embed=\"rId1\"/></w:drawing></w:r>";
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\" xmlns:wp=\"{wp}\"><w:body>{Surround(context, $"<w:p>{image}{image}</w:p>")}</w:body></w:document>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Target=\"media/a.png\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\"/></Relationships>";
        byte[] png = [137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3];
        SupportingPart[] parts = [Part("word/_rels/document.xml.rels", rels), new("word/media/a.png", "image/png", png)];
        var result = new Converter().ConvertXml(xml, parts);
        Assert.Single(result.Assets);
        Assert.Equal(2, Html(result.Html).QuerySelectorAll("img[alt='A diagram']").Length);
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
        AssertDiagnostics(result, "IMAGE_ALT_MISSING");
        var directory = Path.Combine(Path.GetTempPath(), "docx-to-html-assets-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var output = Path.Combine(directory, "out.html");
            Exporter.WriteFiles(result, output);
            var doc = Html(File.ReadAllText(output));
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
        var result = new Converter().ConvertXml(xml, [Part("word/_rels/document.xml.rels", rels), new("word/media/p.png", "image/png", png)]);
        Assert.Equal("Preview", Html(result.Html).QuerySelector("img")?.GetAttribute("alt"));
        AssertDiagnostics(result, "CONTENT_OMITTED");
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
        AssertDiagnostics(result, "IMAGE_ALT_MISSING");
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
        SupportingPart[] parts = [Part("word/_rels/document.xml.rels", rels), new("word/media/p.png", "image/png", png)];
        var result = new Converter().ConvertXml(xml, parts);
        Assert.Equal("", Html(result.Html).QuerySelector("img")?.GetAttribute("alt"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
        parts[1] = new("word/media/p.png", "image/svg+xml", Encoding.UTF8.GetBytes("<svg/>"));
        var unsupported = new Converter().ConvertXml(xml, parts);
        Assert.Empty(unsupported.Assets);
        AssertDiagnostics(unsupported, "IMAGE_UNSUPPORTED");
    }

    [Fact]
    public void ExternallyLinkedImagesAreOmittedWithoutFetching()
    {
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var xml = $"<w:p xmlns:w=\"{W}\" xmlns:r=\"{r}\" xmlns:a=\"{a}\"><w:r><w:drawing><a:blip r:embed=\"external\"/></w:drawing></w:r></w:p>";
        var rels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"external\" Target=\"https://example.invalid/image.png\" TargetMode=\"External\"/></Relationships>";
        var result = new Converter().ConvertXml(xml, [Part("word/_rels/document.xml.rels", rels)]);
        Assert.Empty(result.Assets);
        AssertDiagnostics(result, "IMAGE_MISSING");
        Assert.Null(Html(result.Html).QuerySelector("img"));
    }
}

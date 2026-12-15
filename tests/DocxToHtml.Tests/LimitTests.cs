using System.IO.Compression;
using System.Text;
using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class LimitTests
{
    [Fact]
    public void XmlEntitiesAndUnknownRootsAreRejected()
    {
        Assert.ThrowsAny<Exception>(() => new Converter().ConvertXml("<!DOCTYPE x [<!ENTITY a 'x'>]><x>&a;</x>"));
        Assert.ThrowsAny<Exception>(() => new Converter().ConvertXml("<x/>"));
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
}

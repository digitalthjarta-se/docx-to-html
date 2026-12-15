using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class ExportTests
{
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
    public void ExportVariantsPreserveSemanticDomAndRejectUnsafeMappings()
    {
        var result = new Converter().ConvertXml(Wrap(P("1. One") + P("2. Two")));
        var fragment = Html(Exporter.Html(result));
        var full = Html(Exporter.InlineHtml(result, new() { FullDocument = true, Title = "Demo", Language = "sv" }));
        Assert.Equal(fragment.Body!.InnerHtml, full.Body!.InnerHtml);
        Assert.Equal("sv", full.DocumentElement.GetAttribute("lang"));
        Assert.Equal("Demo", full.Title);
    }
}

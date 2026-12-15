using System.IO.Compression;
using System.Text;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;

namespace DocxToHtml.Tests;

/// <summary>Whether a structure is converted on its own or between ordinary paragraphs.</summary>
public enum Context { Isolated, Surrounded }

/// <summary>Builders for WordprocessingML test input and helpers for inspecting the output.</summary>
internal static class Docx
{
    public const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public const string RelationshipsNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    public static string Wrap(string body) => $"<w:document xmlns:w=\"{W}\"><w:body>{body}</w:body></w:document>";

    public static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    public static string Surround(Context context, string body) =>
        context == Context.Surrounded ? P("before") + body + P("after") : body;

    /// <summary>A paragraph whose single run has a font size and optional bold.</summary>
    public static string Styled(string text, int size, bool bold = false) =>
        $"<w:p><w:r><w:rPr><w:sz w:val=\"{size}\"/>{(bold ? "<w:b/>" : "")}</w:rPr><w:t>{text}</w:t></w:r></w:p>";

    public static string ListItem(string text, int numId = 4) =>
        $"<w:p><w:pPr><w:numPr><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    public static string NestedListItem(string text, int level) =>
        $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"4\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    public static string Relationships(string relationships) => $"<Relationships xmlns=\"{RelationshipsNs}\">{relationships}</Relationships>";

    public static SupportingPart Part(string name, string xml) => new(name, "application/xml", Encoding.UTF8.GetBytes(xml));

    public static IHtmlDocument Html(string html) => new HtmlParser().ParseDocument(html);

    public static IHtmlDocument Html(ConversionResult result) => Html(result.Html);

    public static void AssertDiagnostics(ConversionResult result, params string[] codes)
    {
        foreach (var code in codes) Assert.Contains(result.Diagnostics, d => d.Code == code);
    }

    public static void AddEntry(ZipArchive zip, string name, string content)
    {
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    public static MemoryStream Package(string xml, string mainPart = "word/document.xml")
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            AddEntry(zip, "[Content_Types].xml", $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/{mainPart}\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            AddEntry(zip, "_rels/.rels", Relationships($"<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"{mainPart}\"/>"));
            AddEntry(zip, mainPart, xml);
        }
        stream.Position = 0;
        return stream;
    }
}

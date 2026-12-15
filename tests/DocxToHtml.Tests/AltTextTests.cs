using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

// Word stores "Alternative Text" (Format Picture > Alt Text) on <wp:docPr descr="..."/>.
// Older files and the legacy dialog use title=, VML images use <v:shape alt="..."/>,
// and "Mark as decorative" is <adec:decorative val="1"/> inside docPr.
public class AltTextTests
{
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private const string Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private const string Adec = "http://schemas.microsoft.com/office/drawing/2017/decorative";
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

    [Theory]
    [InlineData("inline", "descr=\"Stapeldiagram över försäljning 2025\"", "Stapeldiagram över försäljning 2025")]
    [InlineData("anchor", "descr=\"Flytande logotyp\"", "Flytande logotyp")]
    [InlineData("inline", "descr=\"Beskrivning\" title=\"Rubrik\"", "Beskrivning")]
    [InlineData("inline", "title=\"Bara rubrik\"", "Bara rubrik")]
    [InlineData("inline", "descr=\"   \" title=\"Rubrik vinner över blank descr\"", "Rubrik vinner över blank descr")]
    [InlineData("inline", "descr=\"Citat &quot;A&quot; &amp; &lt;B&gt;\"", "Citat \"A\" & <B>")]
    [InlineData("inline", "descr=\"Rad ett&#10;Rad två\"", "Rad ett\nRad två")]
    public void WordAltTextBecomesImgAlt(string placement, string docPrAttributes, string expectedAlt)
    {
        var result = Convert(WordPicture(placement, $"<wp:docPr id=\"1\" name=\"Bild 1\" {docPrAttributes}/>"));
        var img = Html(result).QuerySelector("img");
        Assert.NotNull(img);
        Assert.Equal(expectedAlt, img.GetAttribute("alt"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
    }

    [Fact]
    public void AltTextIsEscapedInRawHtml()
    {
        var result = Convert(WordPicture("inline", "<wp:docPr id=\"1\" name=\"Bild 1\" descr=\"&quot; onerror=&quot;alert(1)\"/>"));
        Assert.DoesNotContain("onerror=\"alert", result.Html);
        var img = Html(result).QuerySelector("img")!;
        Assert.Null(img.GetAttribute("onerror"));
        Assert.Equal("\" onerror=\"alert(1)", img.GetAttribute("alt"));
    }

    [Fact]
    public void DecorativeWinsOverDescriptionAndGivesEmptyAlt()
    {
        var docPr = $"<wp:docPr id=\"1\" name=\"Bild 1\" descr=\"Ignoreras\"><a:extLst><a:ext uri=\"{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}\"><adec:decorative xmlns:adec=\"{Adec}\" val=\"1\"/></a:ext></a:extLst></wp:docPr>";
        var result = Convert(WordPicture("inline", docPr));
        var img = Html(result).QuerySelector("img")!;
        Assert.True(img.HasAttribute("alt"));
        Assert.Equal("", img.GetAttribute("alt"));
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "IMAGE_ALT_MISSING");
    }

    [Fact]
    public void MissingAltTextIsReportedAndNotInvented()
    {
        var result = Convert(WordPicture("inline", "<wp:docPr id=\"1\" name=\"Bild 1\"/>"));
        var img = Html(result).QuerySelector("img")!;
        Assert.False(img.HasAttribute("alt"));
        AssertDiagnostics(result, "IMAGE_ALT_MISSING");
    }

    [Fact]
    public void AltTextSurvivesAllExportFormats()
    {
        var result = Convert(WordPicture("inline", "<wp:docPr id=\"1\" name=\"Bild 1\" descr=\"Exporterad bild\"/>"));
        Assert.Equal("Exporterad bild", Html(Exporter.InlineHtml(result)).QuerySelector("img")?.GetAttribute("alt"));
        Assert.Equal("Exporterad bild", Html(Exporter.Html(result)).QuerySelector("img")?.GetAttribute("alt"));
    }

    private static ConversionResult Convert(string paragraph)
    {
        var xml = $"<w:document xmlns:w=\"{W}\" xmlns:r=\"{R}\" xmlns:a=\"{A}\" xmlns:wp=\"{WP}\" xmlns:pic=\"{Pic}\"><w:body>{paragraph}</w:body></w:document>";
        var rels = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId5\" Type=\"{R}/image\" Target=\"media/image1.png\"/></Relationships>";
        SupportingPart[] parts = [Part("word/_rels/document.xml.rels", rels), new("word/media/image1.png", "image/png", System.Convert.FromBase64String(Png))];
        return new Converter().ConvertXml(xml, parts);
    }

    // Same structure Word writes for an inserted picture (In line with text / floating).
    private static string WordPicture(string placement, string docPr)
    {
        var position = placement == "anchor"
            ? "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV>"
            : "";
        var anchorAttributes = placement == "anchor" ? " behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\" relativeHeight=\"1\" simplePos=\"0\"" : "";
        return $"<w:p><w:r><w:drawing><wp:{placement} distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"{anchorAttributes}>{position}<wp:extent cx=\"952500\" cy=\"952500\"/>{docPr}"
            + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"image1.png\"/><pic:cNvPicPr/></pic:nvPicPr>"
            + "<pic:blipFill><a:blip r:embed=\"rId5\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"952500\" cy=\"952500\"/></a:xfrm><a:prstGeom prst=\"rect\"/></pic:spPr></pic:pic></a:graphicData></a:graphic>"
            + $"</wp:{placement}></w:drawing></w:r></w:p>";
    }
}

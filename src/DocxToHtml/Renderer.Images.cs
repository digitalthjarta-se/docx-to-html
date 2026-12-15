using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly XNamespace Decorative = "http://schemas.microsoft.com/office/drawing/2017/decorative";
    private static readonly byte[] PngSignature = [137, 80, 78, 71, 13, 10, 26, 10];
    private static readonly byte[] JpegSignature = [255, 216, 255];

    private void Image(XElement parent, XElement drawing)
    {
        var bytes = ImageBytes(drawing);
        if (bytes is null) return;
        if (bytes.LongLength > options.MaxAssetBytes) throw new InvalidDataException("Image exceeds the asset size limit.");
        var (media, extension) = ImageType(bytes);
        if (media is null)
        {
            Warn("IMAGE_UNSUPPORTED", "Unsupported or unsafe image omitted.", drawing);
            return;
        }
        string filename = "assets/" + System.Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() + extension;
        assets.TryAdd(filename, new ConversionAsset(filename, media, bytes));
        var image = new XElement("img", new XAttribute("src", filename));
        ApplyAlternativeText(image, drawing);
        parent.Add(image);
    }

    private byte[]? ImageBytes(XElement drawing)
    {
        var relationship = ImageRelationship(drawing);
        if (relationship is null)
        {
            Warn("IMAGE_MISSING", "External or unresolved image omitted.", drawing);
            return null;
        }
        if (!TryResolvePart((string?)relationship.Attribute("Target"), out var path))
        {
            Warn("IMAGE_MISSING", "Invalid image path omitted.", drawing);
            return null;
        }
        if (parts.TryGetValue(path, out var bytes)) return bytes;
        Warn("IMAGE_MISSING", "Image is missing.", drawing);
        return null;
    }

    private XElement? ImageRelationship(XElement drawing)
    {
        var relId = ImageRelationshipId(drawing);
        if (relId is null || !relationships.TryGetValue(relId, out var relationship)) return null;
        return IsExternal(relationship) ? null : relationship;
    }

    private static string? ImageRelationshipId(XElement drawing)
    {
        var blip = drawing.Descendants(A + "blip").FirstOrDefault();
        var imageData = drawing.Descendants(V + "imagedata").FirstOrDefault();
        return (string?)blip?.Attribute(R + "embed") ?? (string?)imageData?.Attribute(R + "id") ?? (string?)imageData?.Attribute(Office + "relid");
    }

    private void ApplyAlternativeText(XElement image, XElement drawing)
    {
        var docPr = drawing.Descendants(WP + "docPr").FirstOrDefault();
        var description = ImageDescription(drawing, docPr);
        if (IsDecorative(docPr)) image.SetAttributeValue("alt", "");
        else if (description is not null) image.SetAttributeValue("alt", description);
        else Warn("IMAGE_ALT_MISSING", "Image has no author-supplied alternative text.", drawing);
    }

    private static string? ImageDescription(XElement drawing, XElement? docPr) => new[]
    {
        (string?)docPr?.Attribute("descr"),
        (string?)docPr?.Attribute("title"),
        (string?)drawing.Descendants(V + "shape").FirstOrDefault()?.Attribute("alt"),
    }.FirstOrDefault(text => !string.IsNullOrWhiteSpace(text));

    private static bool IsDecorative(XElement? docPr) =>
        docPr?.Descendants(Decorative + "decorative").Any(e => (string?)e.Attribute("val") is "1" or "true") == true;

    private static (string?, string) ImageType(byte[] bytes)
    {
        if (bytes.AsSpan().StartsWith(PngSignature)) return ("image/png", ".png");
        if (bytes.AsSpan().StartsWith(JpegSignature)) return ("image/jpeg", ".jpg");
        if (bytes.Length >= 6 && Ascii(bytes, 0, 6) is "GIF87a" or "GIF89a") return ("image/gif", ".gif");
        if (IsWebP(bytes)) return ("image/webp", ".webp");
        return (null, "");
    }

    private static bool IsWebP(byte[] bytes) => bytes.Length >= 12 && Ascii(bytes, 0, 4) == "RIFF" && Ascii(bytes, 8, 4) == "WEBP";

    private static string Ascii(byte[] bytes, int index, int count) => Encoding.ASCII.GetString(bytes, index, count);
}

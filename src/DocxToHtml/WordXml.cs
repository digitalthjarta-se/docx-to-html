using System.Globalization;
using System.Xml.Linq;
using static DocxToHtml.Converter;

namespace DocxToHtml;

/// <summary>Small, side-effect free helpers for reading WordprocessingML.</summary>
internal static class WordXml
{
    private static readonly HashSet<XName> RemovedContent = [W + "del", W + "moveFrom"];

    public static string? Val(XElement? element) => (string?)element?.Attribute(W + "val");

    public static bool Enabled(XElement element) => Val(element) is not ("0" or "false" or "off");

    public static bool IsOn(XElement? element) => element is not null && Enabled(element);

    public static int Int(string? text, int fallback) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : fallback;

    public static string PlainText(XElement element) => string.Concat(element.Descendants(W + "t")
        .Where(t => !t.Ancestors().Any(a => RemovedContent.Contains(a.Name)))
        .Select(t => t.Value));

    public static List<XElement> Cells(XElement row) => row.Elements(W + "tc").ToList();

    public static bool HasRelationshipType(XElement relationship, string kind) =>
        ((string?)relationship.Attribute("Type"))?.EndsWith("/" + kind, StringComparison.Ordinal) == true;

    public static bool IsExternal(XElement relationship) => (string?)relationship.Attribute("TargetMode") == "External";
}

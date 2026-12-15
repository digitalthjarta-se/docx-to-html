using System.Text;
using System.Text.Encodings.Web;
using System.Xml.Linq;

namespace DocxToHtml;

internal static class HtmlWriter
{
    private static readonly HashSet<string> VoidElements = new(StringComparer.Ordinal) { "br", "img" };

    public static string Write(IEnumerable<XNode> nodes)
    {
        var output = new StringBuilder();
        Write(output, nodes);
        return output.ToString();
    }

    public static void Write(StringBuilder output, IEnumerable<XNode> nodes)
    {
        foreach (var node in nodes) Write(output, node);
    }

    private static void Write(StringBuilder output, XNode node)
    {
        if (node is XText text) output.Append(Encode(text.Value));
        else if (node is XElement element) WriteElement(output, element);
    }

    private static void WriteElement(StringBuilder output, XElement element)
    {
        var name = element.Name.LocalName;
        output.Append('<').Append(name);
        foreach (var attribute in element.Attributes())
            output.Append(' ').Append(attribute.Name.LocalName).Append("=\"").Append(Encode(attribute.Value)).Append('"');
        output.Append('>');
        if (VoidElements.Contains(name)) return;
        Write(output, element.Nodes());
        output.Append("</").Append(name).Append('>');
    }

    private static string Encode(string value) => HtmlEncoder.Default.Encode(value);
}

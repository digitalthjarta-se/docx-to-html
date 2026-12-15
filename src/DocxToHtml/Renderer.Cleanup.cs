using System.Xml.Linq;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    /// <summary>
    /// Removes markup that carries nothing in HTML: formatting spans without content, and
    /// paragraphs that Word uses only for vertical spacing.
    /// </summary>
    private static void RemoveEmptyElements(XElement output)
    {
        foreach (var inline in output.Descendants().Where(e => EmptyInlineNames.Contains(e.Name.LocalName)).Reverse().ToList())
            if (IsEmptyInline(inline)) inline.Remove();
        foreach (var paragraph in output.Descendants("p").Where(IsEmptyParagraph).ToList()) paragraph.Remove();
        foreach (var section in output.Elements("section").Where(s => !s.Nodes().Any()).ToList()) section.Remove();
    }

    private static readonly HashSet<string> EmptyInlineNames = new(StringComparer.Ordinal) { "span", "strong", "em", "sup", "sub" };

    private static bool IsEmptyInline(XElement inline) =>
        !inline.Nodes().Any() && inline.Attribute("id") is null && inline.Attribute("data-docx-break") is null;

    private static bool IsEmptyParagraph(XElement paragraph) =>
        !paragraph.HasElements && string.IsNullOrWhiteSpace(paragraph.Value) &&
        paragraph.Attribute("id") is null && paragraph.Attribute("data-docx-page-break-before") is null;
}

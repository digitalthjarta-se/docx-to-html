using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly HashSet<XName> IgnoredInlines =
    [
        W + "del", W + "moveFrom", W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference", W + "delText",
        W + "lastRenderedPageBreak", W + "bookmarkEnd", W + "proofErr", W + "permStart", W + "permEnd", W + "sdtPr",
        W + "smartTagPr", W + "txbxContent", W + "footnoteRef", W + "endnoteRef", W + "separator", W + "continuationSeparator"
    ];
    private static readonly Dictionary<XName, string> SpecialCharacters = new()
    {
        [W + "tab"] = "\t",
        [W + "noBreakHyphen"] = "‑",
        [W + "softHyphen"] = "­",
    };
    private static readonly HashSet<XName> BreakElements = [W + "br", W + "cr"];
    private static readonly HashSet<XName> ImageElements = [W + "drawing", W + "object", W + "pict"];
    private static readonly HashSet<XName> TransparentInlines = [W + "ins", W + "moveTo", W + "smartTag", W + "sdt", W + "sdtContent"];
    private static readonly HashSet<XName> FieldMarkers = [W + "fldChar", W + "instrText"];
    private static readonly (string Property, string Attribute)[] RunDataAttributes = [("sz", "size"), ("highlight", "highlight"), ("u", "underline")];
    private static readonly Regex LocalHyperlinkField = new("^\\s*HYPERLINK\\s+\\\\l\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    private static readonly Regex ExternalHyperlinkField = new("^\\s*HYPERLINK\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    private static readonly Regex CrossReferenceField = new("^\\s*(NOTEREF|REF|PAGEREF)\\s+\"?([^\\s\"\\\\]+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    private static readonly Regex FieldFragmentSwitch = new("\\\\l\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private sealed class FieldState(XElement parent)
    {
        public XElement Parent { get; } = parent;
        public XElement? Output { get; set; }
        public StringBuilder Instruction { get; } = new();
        public bool Separated { get; set; }

        public bool Redirects(XElement parent) => Separated && ReferenceEquals(parent, Parent);
    }

    private void Inline(XElement parent, XElement node, XElement paragraph)
    {
        token.ThrowIfCancellationRequested();
        if (node.Name == W + "fldChar") FieldCharacter(parent, node);
        else if (node.Name == W + "instrText") FieldInstruction(node);
        else InlineContent(FieldOutputFor(parent), node, paragraph);
    }

    private void InlineContent(XElement parent, XElement node, XElement paragraph)
    {
        if (IgnoredInlines.Contains(node.Name) || node.Name.NamespaceName == MathNamespace) return;
        if (TryAppendText(parent, node) || TryAppendLeaf(parent, node)) return;
        InlineContainer(parent, node, paragraph);
    }

    private bool TryAppendLeaf(XElement parent, XElement node)
    {
        if (BreakElements.Contains(node.Name)) parent.Add(Break(node));
        else if (node.Name == W + "bookmarkStart") AddBookmark(parent, node);
        else if (NoteReferences.Contains(node.Name)) NoteReference(parent, node);
        else if (ImageElements.Contains(node.Name)) Image(parent, node);
        else return false;
        return true;
    }

    private void InlineContainer(XElement parent, XElement node, XElement paragraph)
    {
        var name = node.Name;
        if (name == W + "hyperlink") Hyperlink(parent, node, paragraph);
        else if (name == W + "fldSimple") SimpleField(parent, node, paragraph);
        else if (name == W + "r") Run(parent, node, paragraph);
        else if (TransparentInlines.Contains(name)) InlineChildren(parent, node, paragraph);
        else UnsupportedInline(parent, node, paragraph);
    }

    private void InlineChildren(XElement parent, XElement node, XElement paragraph)
    {
        foreach (var child in node.Elements()) Inline(parent, child, paragraph);
    }

    private bool TryAppendText(XElement parent, XElement node)
    {
        if (node.Name == W + "t")
        {
            if (!customNoteMarks.Contains(node)) parent.Add(new XText(node.Value));
            return true;
        }
        if (!SpecialCharacters.TryGetValue(node.Name, out var text)) return false;
        parent.Add(new XText(text));
        return true;
    }

    private static XElement Break(XElement node)
    {
        var type = (string?)node.Attribute(W + "type");
        return type is "page" or "column"
            ? new XElement("span", new XAttribute("data-docx-break", type), new XAttribute("aria-hidden", "true"))
            : new XElement("br");
    }

    private void UnsupportedInline(XElement parent, XElement node, XElement paragraph)
    {
        if (!node.HasElements)
        {
            Warn("INLINE_OMITTED", $"Unsupported inline {node.Name.LocalName} content omitted.", node);
            return;
        }
        Warn("INLINE_WRAPPER_UNSUPPORTED", $"Unsupported {node.Name.LocalName} wrapper flattened to retain supported content.", node);
        InlineChildren(parent, node, paragraph);
    }

    private void FieldCharacter(XElement parent, XElement node)
    {
        switch ((string?)node.Attribute(W + "fldCharType"))
        {
            case "begin": fields.Push(new FieldState(parent)); break;
            case "separate" when fields.Count > 0: SeparateField(fields.Peek(), node); break;
            case "end" when fields.Count > 0: fields.Pop(); break;
            default: Warn("FIELD_INVALID", "Unexpected field marker was ignored.", node); break;
        }
    }

    private void SeparateField(FieldState field, XElement node)
    {
        field.Separated = true;
        var destination = SafeTarget(ResolveFieldDestination(field.Instruction.ToString(), node));
        if (destination is not null && !InsideLink(field.Parent))
        {
            field.Output = new XElement("a", new XAttribute("href", destination));
            field.Parent.Add(field.Output);
            return;
        }
        field.Output = field.Parent;
        if (destination is null) Warn("FIELD_RESULT_ONLY", "Field instructions were not evaluated; displayed results were retained.", node);
    }

    private void FieldInstruction(XElement node)
    {
        if (fields.TryPeek(out var field) && !field.Separated) field.Instruction.Append(node.Value);
        else Warn("FIELD_INVALID", "Field instruction outside a field was ignored.", node);
    }

    private XElement FieldOutputFor(XElement parent) =>
        fields.TryPeek(out var field) && field.Redirects(parent) ? field.Output! : parent;

    private static bool InsideLink(XElement parent) => parent.AncestorsAndSelf("a").Any();

    private string? ResolveFieldDestination(string instruction, XElement node)
    {
        var crossReference = CrossReferenceField.Match(instruction);
        if (crossReference.Success) return CrossReferenceDestination(crossReference, node);
        var destination = FieldDestination(instruction);
        return destination?.StartsWith('#') == true ? BookmarkHref(destination[1..], node) : destination;
    }

    /// <summary>REF, NOTEREF and PAGEREF link to their bookmark; NOTEREF links straight to the note when the bookmark holds a note reference.</summary>
    private string CrossReferenceDestination(Match match, XElement node)
    {
        var bookmark = match.Groups[2].Value;
        if (match.Groups[1].Value.Equals("NOTEREF", StringComparison.OrdinalIgnoreCase) && noteBookmarks.TryGetValue(bookmark, out var note))
            return "#" + note.Anchor;
        return BookmarkHref(bookmark, node);
    }

    private static string? FieldDestination(string instruction)
    {
        var local = LocalHyperlinkField.Match(instruction);
        if (local.Success) return "#" + local.Groups[1].Value;
        var external = ExternalHyperlinkField.Match(instruction);
        if (!external.Success) return null;
        var target = external.Groups[1].Value;
        var fragment = FieldFragmentSwitch.Match(instruction[external.Length..]);
        return fragment.Success ? target.Split('#')[0] + "#" + Uri.EscapeDataString(fragment.Groups[1].Value) : target;
    }

    private static string? SafeTarget(string? href) => href is not null && SafeLink(href) ? href : null;

    private void Hyperlink(XElement parent, XElement node, XElement paragraph)
    {
        var href = SafeTarget(HyperlinkTarget(node));
        if (href is null) Warn("LINK_BLOCKED", "Unsafe or unresolved hyperlink was removed.", node);
        LinkOrFlatten(parent, node, paragraph, href);
    }

    private string? HyperlinkTarget(XElement node)
    {
        if ((string?)node.Attribute(W + "anchor") is { } anchor) return BookmarkHref(anchor, node);
        var relId = (string?)node.Attribute(R + "id");
        return relId is not null && relationships.TryGetValue(relId, out var relationship) ? (string?)relationship.Attribute("Target") : null;
    }

    private void SimpleField(XElement parent, XElement node, XElement paragraph)
    {
        var href = SafeTarget(ResolveFieldDestination((string?)node.Attribute(W + "instr") ?? "", node));
        if (href is null) Warn("FIELD_RESULT_ONLY", "Field instructions were not evaluated; displayed results were retained.", node);
        LinkOrFlatten(parent, node, paragraph, href);
    }

    private void LinkOrFlatten(XElement parent, XElement node, XElement paragraph, string? href)
    {
        if (href is null || InsideLink(parent))
        {
            InlineChildren(parent, node, paragraph);
            return;
        }
        var link = new XElement("a", new XAttribute("href", href));
        InlineChildren(link, node, paragraph);
        parent.Add(link);
    }

    private void Run(XElement parent, XElement run, XElement paragraph)
    {
        if (IsNoteMarkRun(run)) return;
        if (run.Elements().Any(e => FieldMarkers.Contains(e.Name)))
        {
            SplitFieldRun(parent, run, paragraph);
            return;
        }
        if (Val(run.Element(W + "rPr")?.Element(W + "rStyle")) is { } characterStyle && !styles.ContainsKey(characterStyle))
            Warn("STYLE_MISSING", "Referenced character style is missing.", run);
        var container = RunContainer(parent, run, paragraph);
        foreach (var child in run.Elements().Where(e => e.Name != W + "rPr")) Inline(container, child, paragraph);
    }

    /// <summary>The note's own mark at the start of a footnote or endnote; the HTML list numbers the note instead.</summary>
    private static bool IsNoteMarkRun(XElement run) =>
        run.Elements().Any(e => e.Name == W + "footnoteRef" || e.Name == W + "endnoteRef") &&
        run.Elements().All(e => e.Name == W + "rPr" || e.Name == W + "footnoteRef" || e.Name == W + "endnoteRef");

    /// <summary>Field markers must reach the field state machine; other children keep the run's formatting.</summary>
    private void SplitFieldRun(XElement parent, XElement run, XElement paragraph)
    {
        foreach (var child in run.Elements().Where(e => e.Name != W + "rPr"))
        {
            if (FieldMarkers.Contains(child.Name)) Inline(parent, child, paragraph);
            else Inline(parent, new XElement(W + "r", CopyOf(run.Element(W + "rPr")), new XElement(child)), paragraph);
        }
    }

    private static XElement? CopyOf(XElement? element) => element is null ? null : new XElement(element);

    private XElement RunContainer(XElement parent, XElement run, XElement paragraph)
    {
        var attributes = RunAttributes(run, paragraph);
        bool bold = IsOn(RunProperty(run, paragraph, "b"));
        bool italic = IsOn(RunProperty(run, paragraph, "i"));
        var semantic = InlineStyleSemantic(run, paragraph);
        if (!options.SemanticBoldItalic) AddVisualEmphasis(attributes, bold, italic);
        var container = parent;
        if (attributes.Count > 0) container = Nest(container, new XElement("span", attributes));
        if (UsesSemanticEmphasis(bold, semantic, InlineSemanticStyle.Strong)) container = Nest(container, new XElement("strong"));
        if (UsesSemanticEmphasis(italic, semantic, InlineSemanticStyle.Emphasis)) container = Nest(container, new XElement("em"));
        if (VerticalAlignment(run, paragraph) is { } vertical) container = Nest(container, vertical);
        return container;
    }

    private static XElement Nest(XElement parent, XElement child)
    {
        parent.Add(child);
        return child;
    }

    private bool UsesSemanticEmphasis(bool formatted, InlineSemanticStyle semantic, InlineSemanticStyle flag) =>
        (options.SemanticBoldItalic && formatted) || (semantic & flag) != 0;

    private List<XAttribute> RunAttributes(XElement run, XElement paragraph)
    {
        var attributes = new List<XAttribute>();
        foreach (var (property, attribute) in RunDataAttributes)
            AddAttribute(attributes, "data-docx-" + attribute, Val(RunProperty(run, paragraph, property)));
        AddAttribute(attributes, "data-docx-color", ResolveColor(RunProperty(run, paragraph, "color"), run));
        AddAttribute(attributes, "data-docx-font", ResolveFont(RunProperty(run, paragraph, "rFonts"), run));
        AddAttribute(attributes, "lang", Val(RunProperty(run, paragraph, "lang")));
        if (IsOn(RunProperty(run, paragraph, "rtl"))) attributes.Add(new XAttribute("dir", "rtl"));
        AddAttribute(attributes, "class", StyleClass(Val(run.Element(W + "rPr")?.Element(W + "rStyle"))));
        return attributes;
    }

    private static void AddAttribute(List<XAttribute> attributes, string name, string? value)
    {
        if (value is not null) attributes.Add(new XAttribute(name, value));
    }

    private static void AddVisualEmphasis(List<XAttribute> attributes, bool bold, bool italic)
    {
        if (bold) attributes.Add(new XAttribute("data-docx-bold", "true"));
        if (italic) attributes.Add(new XAttribute("data-docx-italic", "true"));
    }

    private XElement? VerticalAlignment(XElement run, XElement paragraph) => Val(RunProperty(run, paragraph, "vertAlign")) switch
    {
        "superscript" => new XElement("sup"),
        "subscript" => new XElement("sub"),
        _ => null
    };

    private void AddBookmark(XElement parent, XElement source)
    {
        var name = (string?)source.Attribute(W + "name");
        if (string.IsNullOrEmpty(name)) return;
        if (!bookmarkIds.ContainsKey(name)) return;
        if (bookmarks.Add(name)) parent.Add(new XElement("span", new XAttribute("id", bookmarkIds[name])));
        else Warn("BOOKMARK_DUPLICATE", "A duplicate bookmark name was ignored.", source);
    }

    private string BookmarkHref(string name, XElement source)
    {
        if (!bookmarkIds.TryGetValue(name, out var id))
        {
            Warn("BOOKMARK_MISSING", "Internal hyperlink target was not found in the supplied document or selection.", source);
            id = name;
        }
        return "#" + Uri.EscapeDataString(id);
    }

    private static bool SafeLink(string href)
    {
        if (HasUnsafeLinkCharacters(href)) return false;
        if (href.StartsWith('#') || href.StartsWith('/')) return true;
        if (Uri.TryCreate(href, UriKind.Absolute, out var uri)) return uri.Scheme is "http" or "https" or "mailto";
        return !href.Contains(':') && Uri.TryCreate(href, UriKind.Relative, out _);
    }

    private static bool HasUnsafeLinkCharacters(string href) =>
        href.Length == 0 || href.Any(char.IsControl) || href.Contains('\\') || href.StartsWith("//", StringComparison.Ordinal);
}

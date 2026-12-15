using System.Text;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

/// <summary>
/// Footnotes and endnotes. References become links to notes collected in a list at the end
/// of the output; each note links back to its first reference.
/// </summary>
internal sealed partial class Renderer
{
    private static readonly HashSet<XName> NoteReferences = [W + "footnoteReference", W + "endnoteReference"];

    private sealed class NoteSet(string kind, string prefix, string part, XElement? root, string format, int start)
    {
        public string Kind { get; } = kind;
        public string Prefix { get; } = prefix;
        public string Part { get; } = part;
        public string Format { get; } = format;
        public int Start { get; } = start;
        public Dictionary<string, XElement> Notes { get; } = NotesById(root);
        public List<Note> Order { get; } = [];
        public Dictionary<string, Note> ById { get; } = new(StringComparer.Ordinal);
        public IEnumerable<XElement> Roots => Notes.Values;

        private static Dictionary<string, XElement> NotesById(XElement? root)
        {
            var notes = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var note in root?.Elements() ?? [])
                if ((string?)note.Attribute(W + "type") is null or "normal" && (string?)note.Attribute(W + "id") is { } id)
                    notes.TryAdd(id, note);
            return notes;
        }
    }

    private sealed class Note(string id, string anchor, string referenceAnchor, string label, int? number)
    {
        public string Id { get; } = id;
        public string Anchor { get; } = anchor;
        public string ReferenceAnchor { get; } = referenceAnchor;
        public string Label { get; } = label;
        public int? Number { get; } = number;
        public bool Referenced { get; set; }
    }

    private NoteSet footnotes = null!;
    private NoteSet endnotes = null!;
    private readonly Dictionary<string, Note> noteBookmarks = new(StringComparer.Ordinal);
    private readonly HashSet<XElement> customNoteMarks = [];

    private void LoadNotes(XElement root)
    {
        var folder = mainPart[..(mainPart.LastIndexOf('/') + 1)];
        var sources = new[] { DocumentBody(root).Element(W + "sectPr"), RelatedXml("settings", folder + "settings.xml") };
        footnotes = LoadNoteSet("footnotes", "fn", folder, sources, "decimal");
        endnotes = LoadNoteSet("endnotes", "en", folder, sources, "lowerRoman");
    }

    /// <summary>Numbering format: the final section's note properties win over the document settings.</summary>
    private NoteSet LoadNoteSet(string kind, string prefix, string folder, XElement?[] sources, string defaultFormat)
    {
        var part = NotePart(kind, folder + kind + ".xml");
        var root = part is null ? null : PartXml(part);
        var properties = sources.Select(s => s?.Element(W + (kind[..^1] + "Pr"))).Where(p => p is not null).ToList();
        string? Property(string name) => properties.Select(p => Val(p!.Element(W + name))).FirstOrDefault(v => v is not null);
        return new NoteSet(kind, prefix, part ?? "", root, Property("numFmt") ?? defaultFormat, Int(Property("numStart"), 1));
    }

    private string? NotePart(string kind, string fallback)
    {
        var relationship = relationships.Values.FirstOrDefault(e => HasRelationshipType(e, kind));
        if (relationship is null) return parts.ContainsKey(fallback) ? fallback : null;
        if (!IsExternal(relationship) && TryResolvePart((string?)relationship.Attribute("Target"), out var path)) return path;
        Warn("RELATIONSHIP_UNSUPPORTED", $"External or invalid {kind} relationship was ignored.");
        return null;
    }

    private IEnumerable<XElement> NoteRoots => footnotes.Roots.Concat(endnotes.Roots);

    private NoteSet NoteSetFor(XElement reference) => reference.Name == W + "footnoteReference" ? footnotes : endnotes;

    /// <summary>Numbers notes in document order before rendering, so cross-references can point to notes that come later.</summary>
    private void NumberNotes(XElement root)
    {
        var openBookmarks = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var element in root.DescendantsAndSelf().Where(e => !IsHiddenContent(e)))
        {
            if (element.Name == W + "bookmarkStart") OpenBookmark(openBookmarks, element);
            else if (element.Name == W + "bookmarkEnd") openBookmarks.Remove((string?)element.Attribute(W + "id") ?? "");
            else if (NoteReferences.Contains(element.Name) && RegisterNote(element) is { } note)
                foreach (var name in openBookmarks.Values) noteBookmarks.TryAdd(name, note);
        }
    }

    private static bool IsHiddenContent(XElement element) => element.Ancestors().Any(a => HiddenBookmarkContainers.Contains(a.Name));

    private static void OpenBookmark(Dictionary<string, string> open, XElement bookmark)
    {
        if ((string?)bookmark.Attribute(W + "id") is { } id && (string?)bookmark.Attribute(W + "name") is { Length: > 0 } name) open[id] = name;
    }

    private Note? RegisterNote(XElement reference)
    {
        var set = NoteSetFor(reference);
        var id = (string?)reference.Attribute(W + "id");
        if (id is null || !set.Notes.ContainsKey(id)) return null;
        if (set.ById.TryGetValue(id, out var existing)) return existing;
        var order = set.Order.Count + 1;
        var mark = CustomNoteMark(reference);
        int? number = mark is null ? set.Start + set.Order.Count(n => n.Number is not null) : null;
        var note = new Note(id, ReserveId($"docx-{set.Prefix}-{order}"), ReserveId($"docx-{set.Prefix}ref-{order}"),
            mark?.Value ?? FormatNoteNumber(number!.Value, set.Format), number);
        set.Order.Add(note);
        set.ById[id] = note;
        return note;
    }

    /// <summary>With customMarkFollows, the reference's displayed mark is the run text that follows it.</summary>
    private static XElement? CustomNoteMark(XElement reference) =>
        (string?)reference.Attribute(W + "customMarkFollows") is "1" or "true" or "on"
            ? reference.ElementsAfterSelf(W + "t").FirstOrDefault()
            : null;

    private void NoteReference(XElement parent, XElement reference)
    {
        var set = NoteSetFor(reference);
        if (!set.ById.TryGetValue((string?)reference.Attribute(W + "id") ?? "", out var note))
        {
            Warn("NOTE_MISSING", $"Referenced {set.Kind[..^1]} was not found and was omitted.", reference);
            return;
        }
        if (CustomNoteMark(reference) is { } mark) customNoteMarks.Add(mark);
        if (parent.AncestorsAndSelf("a").Any())
        {
            parent.Add(new XText(note.Label));
            return;
        }
        var link = new XElement("a", new XAttribute("href", "#" + note.Anchor), new XAttribute("role", "doc-noteref"), note.Label);
        if (!note.Referenced) link.SetAttributeValue("id", note.ReferenceAnchor);
        note.Referenced = true;
        parent.Add(link);
    }

    private void RenderNotes(XElement output)
    {
        foreach (var set in new[] { footnotes, endnotes }.Where(s => s.Order.Count > 0))
            WithPartRelationships(set.Part, () => output.Add(NoteList(set)));
    }

    private XElement NoteList(NoteSet set)
    {
        var list = new XElement("ol");
        if (HtmlListType(set.Format) is { } type) list.SetAttributeValue("type", type);
        foreach (var note in set.Order) list.Add(NoteItem(set, note));
        return new XElement("section", new XAttribute("data-docx-notes", set.Kind), new XAttribute("role", "doc-endnotes"), list);
    }

    private XElement NoteItem(NoteSet set, Note note)
    {
        var item = new XElement("li", new XAttribute("id", note.Anchor));
        if (note.Number is { } number) item.SetAttributeValue("value", number);
        else item.SetAttributeValue("data-docx-note-mark", note.Label);
        RenderBlocks(item, set.Notes[note.Id].Elements().ToList());
        TrimLeadingSpace(item);
        if (note.Referenced) BacklinkTarget(item).Add(new XText(" "), new XElement("a",
            new XAttribute("href", "#" + note.ReferenceAnchor), new XAttribute("role", "doc-backlink"), "↩"));
        return item;
    }

    /// <summary>Word puts a space between the note mark and its text; the mark itself is not rendered.</summary>
    private static void TrimLeadingSpace(XElement item)
    {
        if (item.DescendantNodes().OfType<XText>().FirstOrDefault() is { } text) text.Value = text.Value.TrimStart();
    }

    private static XElement BacklinkTarget(XElement item) => item.Elements().LastOrDefault() is { Name.LocalName: "p" } last ? last : item;

    private void WithPartRelationships(string part, Action action)
    {
        var saved = relationships.ToList();
        relationships.Clear();
        LoadRelationships(RelationshipPart(part));
        try { action(); }
        finally
        {
            relationships.Clear();
            foreach (var (key, value) in saved) relationships[key] = value;
        }
    }

    private static string RelationshipPart(string part)
    {
        var slash = part.LastIndexOf('/');
        return (slash < 0 ? "" : part[..(slash + 1)]) + "_rels/" + part[(slash + 1)..] + ".rels";
    }

    private static string FormatNoteNumber(int number, string format) => format switch
    {
        "lowerRoman" => Roman(number).ToLowerInvariant(),
        "upperRoman" => Roman(number),
        "lowerLetter" => Letters(number).ToLowerInvariant(),
        "upperLetter" => Letters(number),
        _ => number.ToString(System.Globalization.CultureInfo.InvariantCulture)
    };

    private static readonly (int Value, string Digits)[] RomanDigits =
        [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")];

    private static string Roman(int number)
    {
        var text = new StringBuilder();
        foreach (var (value, digits) in RomanDigits)
            for (; number >= value; number -= value) text.Append(digits);
        return text.ToString();
    }

    /// <summary>Word's letter format repeats the letter: a … z, aa … zz.</summary>
    private static string Letters(int number) => new((char)('A' + (number - 1) % 26), (number - 1) / 26 + 1);
}

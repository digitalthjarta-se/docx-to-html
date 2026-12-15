using System.Globalization;
using System.Xml.Linq;
using static DocxToHtml.Converter;

namespace DocxToHtml;

/// <summary>
/// Footnotes and endnotes. References become numbered links; the note text is collected,
/// in reference order, into a list after the body with a link back to each reference.
/// </summary>
internal sealed partial class Renderer
{
    private static readonly Dictionary<XName, string> NoteKinds = new()
    {
        [W + "footnoteReference"] = "footnote",
        [W + "endnoteReference"] = "endnote",
    };

    private sealed record NotePart(string Kind, string Part, XElement Root, Dictionary<string, XElement> Relationships);

    private sealed record NoteUse(string Kind, string Id, int Number, string NoteId, string ReferenceId);

    private readonly List<NotePart> noteParts = [];
    private readonly List<NoteUse> noteUses = [];
    private readonly Dictionary<(string Kind, string Id), NoteUse> firstNoteUse = [];

    private void LoadNotes(string folder)
    {
        foreach (var kind in new[] { "footnote", "endnote" })
        {
            if (RelatedPartName(kind + "s", folder + kind + "s.xml") is not { } part || PartXml(part) is not { } root) continue;
            IndexSiblings(root);
            noteParts.Add(new NotePart(kind, part, root, LoadRelationships(part)));
        }
    }

    private void NoteReference(XElement parent, XElement reference, string kind)
    {
        var id = (string?)reference.Attribute(W + "id");
        if (id is null || FindNote(kind, id) is null)
        {
            Warn("NOTE_MISSING", $"The referenced {kind} was not found; the reference was omitted.", reference);
            return;
        }
        var use = RegisterNoteUse(kind, id);
        var link = new XElement("a", new XAttribute("href", "#" + use.NoteId), new XAttribute("id", use.ReferenceId),
            new XAttribute("role", "doc-noteref"), use.Number.ToString(CultureInfo.InvariantCulture));
        parent.Add(parent.Name == "sup" ? link : new XElement("sup", link));
    }

    private NoteUse RegisterNoteUse(string kind, string id)
    {
        int number = firstNoteUse.TryGetValue((kind, id), out var first)
            ? first.Number
            : noteUses.Select(u => (u.Kind, u.Id)).Distinct().Count(u => u.Kind == kind) + 1;
        string prefix = kind == "footnote" ? "docx-fn-" : "docx-en-";
        var noteId = first?.NoteId ?? ReserveId(prefix + number.ToString(CultureInfo.InvariantCulture));
        var use = new NoteUse(kind, id, number, noteId, ReserveId(prefix + "ref-" + number.ToString(CultureInfo.InvariantCulture)));
        noteUses.Add(use);
        firstNoteUse.TryAdd((kind, id), use);
        return use;
    }

    private XElement? FindNote(string kind, string id) => noteParts
        .Where(part => part.Kind == kind)
        .SelectMany(part => part.Root.Elements(W + kind))
        .FirstOrDefault(note => (string?)note.Attribute(W + "id") == id && (string?)note.Attribute(W + "type") is null or "normal");

    /// <summary>Renders notes in reference order. Notes may reference further notes, which are then appended.</summary>
    private void RenderNotes(XElement output)
    {
        foreach (var kind in new[] { "footnote", "endnote" })
        {
            var list = new XElement("ol");
            for (int i = 0; i < noteUses.Count; i++)
            {
                var use = noteUses[i];
                if (use.Kind != kind || !ReferenceEquals(firstNoteUse[(kind, use.Id)], use)) continue;
                list.Add(NoteItem(use));
            }
            if (list.HasElements)
                output.Add(new XElement("section", new XAttribute("data-docx-notes", kind + "s"), new XAttribute("role", "doc-endnotes"), list));
        }
    }

    private XElement NoteItem(NoteUse use)
    {
        var note = FindNote(use.Kind, use.Id)!;
        var part = noteParts.First(p => p.Root == note.Parent);
        var item = new XElement("li", new XAttribute("id", use.NoteId));
        var bodyRelationships = relationships;
        relationships = part.Relationships;
        try { RenderBlocks(item, note.Elements().ToList()); }
        finally { relationships = bodyRelationships; }
        TrimLeadingWhitespace(item);
        var backLink = new XElement("a", new XAttribute("href", "#" + use.ReferenceId), new XAttribute("role", "doc-backlink"), "↩");
        var last = item.Elements().LastOrDefault(e => e.Name == "p" || IsHeadingName(e.Name.LocalName));
        if (last is null) item.Add(backLink);
        else last.Add(" ", backLink);
        return item;
    }

    /// <summary>Word separates the note mark from the note text with a space that the list marker makes redundant.</summary>
    private static void TrimLeadingWhitespace(XElement item)
    {
        var first = item.DescendantNodes().OfType<XText>().FirstOrDefault(t => t.Value.Length > 0);
        if (first is not null) first.Value = first.Value.TrimStart();
    }

    private static bool IsHeadingName(string name) => name.Length == 2 && name[0] == 'h' && name[1] is >= '1' and <= '6';
}

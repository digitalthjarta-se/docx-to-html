using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly Regex HeadingStyle = new(@"^Heading([1-9])$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private readonly record struct HeadingAnchor(int Index, int Level, int Size);

    private Dictionary<int, int> FindHeadings(List<XElement> blocks)
    {
        var result = new Dictionary<int, int>();
        if (!options.InferHeadings || blocks.Count < 3) return result;
        var sizes = blocks.Where(b => b.Name == W + "p").Select(FirstRunSize).Where(n => n > 0).Order().ToArray();
        if (sizes.Length < 3) return result;
        var anchors = HeadingAnchors(blocks);
        var candidates = HeadingCandidates(blocks, sizes[sizes.Length / 2]);
        ChargeWork(candidates.Count);
        var sizeRanks = RankSizes(candidates);
        foreach (var (index, size) in candidates)
        {
            int rank = AnchoredRank(anchors, index, size) ?? sizeRanks[size];
            result[index] = rank;
            Warn("HEADING_INFERRED", $"Short bold text with a larger font than surrounding body text was interpreted as a level-{rank} heading.", blocks[index]);
        }
        return result;
    }

    private int FirstRunSize(XElement paragraph) =>
        Int(Val(RunProperty(paragraph.Elements(W + "r").FirstOrDefault(), paragraph, "sz")), 0);

    private HeadingAnchor[] HeadingAnchors(List<XElement> blocks) => blocks
        .Select((paragraph, index) => (Paragraph: paragraph, Index: index))
        .Where(item => item.Paragraph.Name == W + "p")
        .Select(item => (item.Index, Level: HeadingLevel(item.Paragraph), Size: FirstRunSize(item.Paragraph)))
        .Where(item => item.Level is not null && item.Size > 0)
        .Select(item => new HeadingAnchor(item.Index, item.Level!.Value, item.Size))
        .ToArray();

    private List<(int Index, int Size)> HeadingCandidates(List<XElement> blocks, int median)
    {
        var typedLists = FindTypedLists(blocks, report: false);
        var candidates = new List<(int Index, int Size)>();
        for (int i = 1; i < blocks.Count - 1; i++)
        {
            if (!IsHeadingCandidate(blocks, i) || typedLists.ContainsKey(i)) continue;
            if (HeadingCandidateSize(blocks[i], median) is { } size) candidates.Add((i, size));
        }
        return candidates;
    }

    private bool IsHeadingCandidate(List<XElement> blocks, int index)
    {
        if (!blocks.Skip(index - 1).Take(3).All(b => b.Name == W + "p")) return false;
        var p = blocks[index];
        return HeadingLevel(p) is null && EffectiveProperty(p, "outlineLvl") is null && EffectiveProperty(p, "numPr") is null;
    }

    private int? HeadingCandidateSize(XElement p, int median)
    {
        var text = PlainText(p).Trim();
        var run = p.Elements(W + "r").FirstOrDefault();
        int size = Int(Val(RunProperty(run, p, "sz")), 0);
        bool bold = IsOn(RunProperty(run, p, "b"));
        bool looksLikeHeading = text.Length is > 0 and <= 80 && size >= median * 1.25 && bold;
        return looksLikeHeading ? size : null;
    }

    private static Dictionary<int, int> RankSizes(List<(int Index, int Size)> candidates)
    {
        var ranks = new Dictionary<int, int>();
        int clusterTop = 0, clusterRank = 0;
        foreach (var size in candidates.Select(c => c.Size).Distinct().OrderDescending())
        {
            if (clusterRank == 0 || (long)size * 10 <= (long)clusterTop * 9)
            {
                clusterRank = Math.Min(clusterRank + 1, 9);
                clusterTop = size;
            }
            ranks[size] = clusterRank;
        }
        return ranks;
    }

    private int? AnchoredRank(HeadingAnchor[] anchors, int index, int size)
    {
        if (anchors.Length == 0) return null;
        ChargeWork(anchors.Length);
        var anchor = anchors.MinBy(a => (Math.Abs(a.Size - size), Math.Abs(a.Index - index)));
        int rank = anchor.Level;
        if (size >= anchor.Size * 1.1) rank--;
        else if (size <= anchor.Size * 0.9) rank++;
        return Math.Clamp(rank, 1, 9);
    }

    private int? HeadingLevel(XElement p)
    {
        var outline = EffectiveProperty(p, "outlineLvl");
        return outline is not null ? OutlineHeadingLevel(outline) : StyleHeadingLevel(ParagraphStyleId(p));
    }

    private static int? OutlineHeadingLevel(XElement outline)
    {
        var value = Int(Val(outline), 9);
        return value is >= 0 and <= 8 ? value + 1 : null;
    }

    private int? StyleHeadingLevel(string? id)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (id is not null && seen.Add(id))
        {
            var match = HeadingStyle.Match(id);
            if (match.Success) return int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
            id = styles.TryGetValue(id, out var style) ? Val(style.Element(W + "basedOn")) : null;
        }
        return null;
    }

    private XElement Paragraph(XElement p, bool headingAllowed, int inferredHeading = 0)
    {
        int? level = headingAllowed ? HeadingLevel(p) ?? (inferredHeading > 0 ? inferredHeading : null) : null;
        var element = ParagraphElement(level);
        if (level is { } headingLevel) TrackHeading(headingLevel, p);
        ApplyParagraphAttributes(element, p);
        foreach (var child in p.Elements().Where(e => e.Name != W + "pPr")) Inline(element, child, p);
        CloseUnterminatedFields(p);
        Coalesce(element);
        return element;
    }

    private static XElement ParagraphElement(int? level)
    {
        if (level is >= 1 and <= 6) return new XElement("h" + level);
        if (level is not > 6) return new XElement("p");
        return new XElement("div", new XAttribute("role", "heading"), new XAttribute("aria-level", level.Value),
            new XAttribute("data-docx-outline-level", level.Value));
    }

    private void TrackHeading(int level, XElement p)
    {
        if (SkipsHeadingRank(level)) Warn("HEADING_GAP", "Heading level skips a rank in the supplied content.", p);
        if (level == 1 && ++h1Count > 1) Warn("HEADING_REPEATED_H1", "Multiple level-one headings occur in the document.", p);
        lastHeading = level;
    }

    private bool SkipsHeadingRank(int level) => lastHeading is null ? level > 1 : level > lastHeading + 1;

    private void ApplyParagraphAttributes(XElement element, XElement p)
    {
        ApplyParagraphStyle(element, p);
        AddStyleClass(element, ParagraphStyleId(p));
        if (Val(EffectiveProperty(p, "jc")) is { } align) element.SetAttributeValue("data-docx-align", align);
        if (IsOn(EffectiveProperty(p, "bidi"))) element.SetAttributeValue("dir", "rtl");
        if (IsOn(EffectiveProperty(p, "pageBreakBefore"))) element.SetAttributeValue("data-docx-page-break-before", "true");
    }

    private void ApplyParagraphStyle(XElement element, XElement p)
    {
        var styleId = Val(p.Element(W + "pPr")?.Element(W + "pStyle"));
        if (styleId is null) return;
        element.SetAttributeValue("data-docx-style", styleId);
        if (!styles.ContainsKey(styleId) && !HeadingStyle.IsMatch(styleId))
            Warn("STYLE_MISSING", "Referenced paragraph style is missing.", p);
    }

    private void CloseUnterminatedFields(XElement p)
    {
        while (fields.Count > 0)
        {
            fields.Pop();
            Warn("FIELD_UNCLOSED", "A field without an end marker was not fully interpreted.", p);
        }
    }

    private static void Coalesce(XElement parent)
    {
        var children = parent.Nodes().ToList();
        parent.RemoveNodes();
        XElement? previous = null;
        foreach (var current in children)
        {
            if (current is XElement next && CanMerge(previous, next)) MoveChildren(next, previous!);
            else
            {
                parent.Add(current);
                previous = current as XElement;
            }
        }
        foreach (var child in parent.Elements().ToList()) Coalesce(child);
    }

    private static bool CanMerge(XElement? first, XElement second) =>
        first is not null && first.Name == second.Name && IsMergeableInline(first) &&
        first.Attributes().Select(a => (a.Name, a.Value)).SequenceEqual(second.Attributes().Select(a => (a.Name, a.Value)));

    private static bool IsMergeableInline(XElement element) =>
        element.Name.LocalName is "span" or "strong" or "em" or "sup" or "sub" &&
        element.Attribute("id") is null && element.Attribute("data-docx-break") is null;

    private static void MoveChildren(XElement source, XElement target)
    {
        foreach (var node in source.Nodes().ToList())
        {
            node.Remove();
            target.Add(node);
        }
    }
}

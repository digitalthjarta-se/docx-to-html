using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;

namespace DocxToHtml;

internal sealed class Renderer
{
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Office = "urn:schemas-microsoft-com:office:office";
    private readonly Dictionary<string, byte[]> parts;
    private readonly string mainPart;
    private readonly ConversionOptions options;
    private readonly CancellationToken token;
    private readonly List<ConversionDiagnostic> diagnostics = [];
    private readonly SortedDictionary<string, ConversionAsset> assets = new(StringComparer.Ordinal);
    private readonly Dictionary<string, XElement> styles = new(StringComparer.Ordinal);
    private readonly HashSet<string> reportedStyleCycles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, List<XElement>> styleChains = new(StringComparer.Ordinal);
    private readonly Dictionary<(XElement Cell, string Group), List<XElement>> tablePropertyCache = [];
    private readonly Dictionary<string, XElement> relationships = new(StringComparer.Ordinal);
    private readonly HashSet<string> bookmarks = new(StringComparer.Ordinal);
    private readonly HashSet<string> reservedIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> bookmarkIds = new(StringComparer.Ordinal);
    private readonly Dictionary<XElement, int> siblingIndexes = [];
    private readonly Stack<FieldState> fields = new();
    private readonly Dictionary<string, int> listCounters = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> listRestartLevels = new(StringComparer.Ordinal);
    private HashSet<XElement> bodyBlocks = [];
    private Dictionary<XElement, int> bodyHeadingRanks = [];
    private XElement? numbering;
    private XElement? theme;
    private XElement? defaultParagraphProperties;
    private XElement? defaultRunProperties;
    private string? defaultParagraphStyle;
    private int? lastHeading;
    private int h1Count;
    private int tableCount;
    private long inferenceWork;

    public Renderer(Dictionary<string, byte[]> parts, string mainPart, ConversionOptions options, CancellationToken token)
    {
        this.parts = parts;
        this.mainPart = mainPart;
        this.options = options;
        this.token = token;
        var slash = mainPart.LastIndexOf('/');
        var folder = slash < 0 ? "" : mainPart[..(slash + 1)];
        var filename = mainPart[(slash + 1)..];
        var relRoot = PartXml(folder + "_rels/" + filename + ".rels");
        if (relRoot is not null)
            foreach (var rel in relRoot.Elements(Rel + "Relationship"))
                if ((string?)rel.Attribute("Id") is { } id) relationships.TryAdd(id, rel);
        var styleRoot = RelatedXml("styles", folder + "styles.xml");
        if (styleRoot is not null)
        {
            defaultParagraphProperties = styleRoot.Element(W + "docDefaults")?.Element(W + "pPrDefault")?.Element(W + "pPr");
            defaultRunProperties = styleRoot.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr");
            foreach (var style in styleRoot.Elements(W + "style"))
                if ((string?)style.Attribute(W + "styleId") is { } id)
                {
                    styles.TryAdd(id, style);
                    if ((string?)style.Attribute(W + "type") == "paragraph" && (string?)style.Attribute(W + "default") is "1" or "true")
                        defaultParagraphStyle ??= id;
                }
        }
        numbering = RelatedXml("numbering", folder + "numbering.xml");
        theme = RelatedXml("theme", folder + "theme/theme1.xml");
    }

    private XElement? PartXml(string name) => parts.TryGetValue(name, out var bytes)
        ? Parse(bytes, options).Root : null;

    private XElement? RelatedXml(string kind, string fallback)
    {
        var rel = relationships.Values.FirstOrDefault(e => ((string?)e.Attribute("Type"))?.EndsWith("/" + kind, StringComparison.Ordinal) == true);
        if (rel is null) return PartXml(fallback);
        if ((string?)rel.Attribute("TargetMode") == "External") { Warn("RELATIONSHIP_UNSUPPORTED", $"External {kind} part was ignored."); return null; }
        try { return PartXml(ResolvePart(mainPart, (string?)rel.Attribute("Target") ?? "")); }
        catch (InvalidDataException) { Warn("RELATIONSHIP_UNSUPPORTED", $"Invalid {kind} relationship was ignored."); return null; }
    }

    public ConversionResult Convert(XElement root)
    {
        siblingIndexes[root] = 1;
        foreach (var parent in root.DescendantsAndSelf())
        {
            var counts = new Dictionary<XName, int>();
            foreach (var child in parent.Elements())
            {
                counts.TryGetValue(child.Name, out int index);
                siblingIndexes[child] = ++index;
                counts[child.Name] = index;
            }
        }
        var names = root.DescendantsAndSelf(W + "bookmarkStart")
            .Where(e => !e.Ancestors().Any(a => a.Name == W + "del" || a.Name == W + "moveFrom" || a.Name == W + "txbxContent"))
            .Select(e => (string?)e.Attribute(W + "name"))
            .Where(name => !string.IsNullOrEmpty(name)).Cast<string>().Distinct(StringComparer.Ordinal).ToList();
        foreach (var name in names.Where(name => !name.Any(c => char.IsWhiteSpace(c) || char.IsControl(c))))
        {
            bookmarkIds[name] = name;
            reservedIds.Add(name);
        }
        foreach (var name in names.Where(name => !bookmarkIds.ContainsKey(name)))
        {
            var id = "docx-b-" + System.Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(name))).ToLowerInvariant()[..16];
            while (!reservedIds.Add(id)) id += "-x";
            bookmarkIds[name] = id;
        }
        var body = root.Name == W + "document" ? root.Element(W + "body") ?? throw new InvalidDataException("Document has no body.") : root;
        var blocks = body.Name == W + "body" ? body.Elements().Where(e => e.Name != W + "sectPr").ToList() : [body];
        bodyBlocks = blocks.ToHashSet();
        bodyHeadingRanks = FindHeadings(blocks).ToDictionary(pair => blocks[pair.Key], pair => pair.Value);
        var output = new XElement("root");
        var boundaries = blocks.Count(b => b.Name == W + "p" && b.Element(W + "pPr")?.Element(W + "sectPr") is not null);
        if (boundaries > 0)
        {
            var group = new List<XElement>();
            var sectionNumber = 1;
            foreach (var block in blocks)
            {
                group.Add(block);
                var sect = block.Element(W + "pPr")?.Element(W + "sectPr");
                if (sect is not null)
                {
                    output.Add(Section(group, sect, sectionNumber++));
                    group.Clear();
                }
            }
            if (group.Count > 0) output.Add(Section(group, body.Element(W + "sectPr"), sectionNumber));
        }
        else if (body.Element(W + "sectPr")?.Element(W + "type") is not null)
            output.Add(Section(blocks, body.Element(W + "sectPr"), 1));
        else RenderBlocks(output, blocks);
        if (options.TableMappings is not null && options.TableMappings.Any(entry => entry.Key < 1 || entry.Key > tableCount || entry.Value is null))
            throw new ArgumentException("A table mapping refers to a nonexistent table or has no value.", nameof(options));

        foreach (var omitted in root.Descendants().Where(e => e.Name == W + "footnoteReference" || e.Name == W + "endnoteReference" ||
            e.Name == W + "altChunk" || e.Name == W + "object" || e.Name == W + "pict" || e.Name == W + "txbxContent" ||
            (e.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math" &&
             !e.Ancestors().Any(a => a.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math")) ||
            (e.Name.LocalName == "chart" && e.Name.NamespaceName == "http://schemas.openxmlformats.org/drawingml/2006/chart") ||
            (e.Name.LocalName == "relIds" && e.Name.NamespaceName == "http://schemas.openxmlformats.org/drawingml/2006/diagram")))
            Warn("CONTENT_OMITTED", $"Unsupported {omitted.Name.LocalName} content omitted.", omitted);
        if (root.Descendants().Any(e => e.Name == W + "headerReference" || e.Name == W + "footerReference") ||
            relationships.Values.Any(e => ((string?)e.Attribute("Type")) is { } type &&
                (type.EndsWith("/header", StringComparison.Ordinal) || type.EndsWith("/footer", StringComparison.Ordinal))) ||
            parts.Keys.Any(k => k.StartsWith("word/header", StringComparison.OrdinalIgnoreCase) || k.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase)))
            Warn("HEADER_FOOTER_OMITTED", "Headers and footers are not converted.");

        var builder = new StringBuilder();
        foreach (var node in output.Nodes()) WriteHtml(builder, node);
        return new ConversionResult(builder.ToString(), output, assets.Values, diagnostics);
    }

    private XElement Section(List<XElement> blocks, XElement? properties, int number)
    {
        var section = new XElement("section", new XAttribute("data-docx-section", number));
        var kind = (string?)properties?.Element(W + "type")?.Attribute(W + "val");
        if (!string.IsNullOrEmpty(kind)) section.SetAttributeValue("data-docx-section-break", kind);
        RenderBlocks(section, blocks);
        return section;
    }

    private void RenderBlocks(XElement parent, List<XElement> blocks)
    {
        ChargeWork(blocks.Count);
        var levels = new List<(int Level, string Key, XElement List, XElement Item, int? Indent)>();
        var inferred = FindTypedLists(blocks);
        var inferredHeadings = blocks.Count > 0 && blocks.All(bodyBlocks.Contains)
            ? blocks.Select((block, index) => (block, index)).Where(item => bodyHeadingRanks.ContainsKey(item.block))
                .ToDictionary(item => item.index, item => bodyHeadingRanks[item.block])
            : FindHeadings(blocks);
        for (int i = 0; i < blocks.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var block = blocks[i];
            if (block.Name == W + "p")
            {
                var list = ExplicitList(block);
                if (list is null && inferred.TryGetValue(i, out var typed)) list = typed;
                if (list is not null)
                {
                    var (level, key, tag, start, strip, indent, listType) = list.Value;
                    bool explicitNumbering = !key.StartsWith("typed:", StringComparison.Ordinal);
                    if (explicitNumbering)
                    {
                        var prefix = key[..(key.LastIndexOf(':') + 1)];
                        foreach (var deeper in listCounters.Keys.Where(k => k.StartsWith(prefix, StringComparison.Ordinal) &&
                            Int(k[prefix.Length..], -1) > level &&
                            (!listRestartLevels.TryGetValue(k, out int restart) || (restart > 0 && level < restart))).ToList())
                            listCounters.Remove(deeper);
                        if (tag == "ol")
                        {
                            start = listCounters.GetValueOrDefault(key, start);
                            listCounters[key] = start + 1;
                        }
                    }
                    while (levels.Count > 0 && (levels[^1].Level > level || (levels[^1].Level == level && levels[^1].Key != key)))
                        levels.RemoveAt(levels.Count - 1);
                    if (levels.Count == 0 || levels[^1].Level < level)
                    {
                        if ((levels.Count == 0 && level > 0) || (levels.Count > 0 && level > levels[^1].Level + 1))
                            Warn("LIST_LEVEL_GAP", "A numbering level was skipped; the list was nested at the nearest available level.", block);
                        var element = new XElement(tag);
                        if (tag == "ol" && start != 1) element.SetAttributeValue("start", start);
                        if (listType is not null) element.SetAttributeValue("type", listType);
                        if (levels.Count == 0) parent.Add(element); else levels[^1].Item.Add(element);
                        var item = new XElement("li");
                        element.Add(item);
                        levels.Add((level, key, element, item, indent));
                    }
                    else
                    {
                        var item = new XElement("li");
                        levels[^1].List.Add(item);
                        levels[^1] = (level, key, levels[^1].List, item, indent);
                    }
                    var p = Paragraph(block, true);
                    if (strip > 0) StripPrefix(p, strip);
                    levels[^1].Item.Add(p);
                }
                else
                {
                    int continuationIndent = Int(ParagraphIndent(block), 0);
                    if (options.InferListContinuations && levels.Count > 0 && levels[^1].Indent is > 0 and var listIndent &&
                        continuationIndent >= listIndent && EffectiveProperty(block, "numPr") is null &&
                        HeadingLevel(block) is null && !inferredHeadings.ContainsKey(i) && block.Element(W + "pPr")?.Element(W + "sectPr") is null)
                    {
                        levels[^1].Item.Add(Paragraph(block, false));
                        Warn("LIST_CONTINUATION_INFERRED", "An indented paragraph was attached to the preceding list item.", block);
                        continue;
                    }
                    levels.Clear();
                    var paragraph = Paragraph(block, true, inferredHeadings.GetValueOrDefault(i));
                    parent.Add(paragraph);
                }
            }
            else if (block.Name == W + "tbl")
            {
                var tableIndent = block.Element(W + "tblPr")?.Element(W + "tblInd");
                if (options.InferListContinuations && levels.Count > 0 && levels[^1].Indent is > 0 and var listIndent &&
                    (string?)tableIndent?.Attribute(W + "type") is null or "dxa" &&
                    Int((string?)tableIndent?.Attribute(W + "w"), 0) >= listIndent)
                {
                    levels[^1].Item.Add(Table(block));
                    Warn("LIST_CONTINUATION_INFERRED", "An indented table was attached to the preceding list item.", block);
                    continue;
                }
                levels.Clear();
                parent.Add(Table(block));
            }
            else if (block.Name == W + "sdt")
            {
                levels.Clear();
                var content = block.Element(W + "sdtContent");
                if (content is not null) RenderBlocks(parent, content.Elements().ToList());
            }
            else if (block.Name == W + "ins" || block.Name == W + "moveTo" || block.Name == W + "customXml")
            {
                levels.Clear();
                RenderBlocks(parent, block.Elements().ToList());
            }
            else if (block.Name == W + "del" || block.Name == W + "moveFrom") levels.Clear();
            else if (block.Name == W + "bookmarkStart")
            {
                levels.Clear();
                AddBookmark(parent, block);
            }
            else if (block.Name != W + "bookmarkEnd")
                Warn("BLOCK_OMITTED", $"Unsupported block {block.Name.LocalName} omitted.", block);
        }
    }

    private readonly record struct ListInfo(int Level, string Key, string Tag, int Start, int Strip, int? Indent, string? Type);

    private ListInfo? ExplicitList(XElement p)
    {
        var numId = (string?)NumberingProperty(p, "numId")?.Attribute(W + "val");
        if (numId is null or "0") return null;
        int level = Int((string?)NumberingProperty(p, "ilvl")?.Attribute(W + "val"), 0);
        var num = numbering?.Elements(W + "num").FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId);
        var abstractId = (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val");
        var abs = numbering?.Elements(W + "abstractNum").FirstOrDefault(n => (string?)n.Attribute(W + "abstractNumId") == abstractId);
        var lvl = abs?.Elements(W + "lvl").FirstOrDefault(n => Int((string?)n.Attribute(W + "ilvl"), 0) == level);
        var over = num?.Elements(W + "lvlOverride").FirstOrDefault(n => Int((string?)n.Attribute(W + "ilvl"), 0) == level);
        lvl = over?.Element(W + "lvl") ?? lvl;
        if (lvl is null)
        {
            Warn("NUMBERING_MISSING", "Numbering definition is missing; paragraph retained.", p);
            return null;
        }
        string format = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val") ?? "decimal";
        string? htmlType = format switch { "upperRoman" => "I", "lowerRoman" => "i", "upperLetter" => "A", "lowerLetter" => "a", _ => null };
        if (format is not ("bullet" or "decimal" or "upperRoman" or "lowerRoman" or "upperLetter" or "lowerLetter"))
            Warn("NUMBERING_FORMAT", $"Numbering format '{format}' may not be faithfully represented.", p);
        var marker = (string?)lvl.Element(W + "lvlText")?.Attribute(W + "val");
        if (marker is not null && (format == "bullet" ? marker is not ("•" or "·") : marker != $"%{level + 1}."))
            Warn("NUMBERING_PATTERN", "The Word list marker pattern cannot be represented exactly without visual styling.", p);
        int start = Int((string?)over?.Element(W + "startOverride")?.Attribute(W + "val"),
            Int((string?)lvl.Element(W + "start")?.Attribute(W + "val"), 1));
        if (lvl.Element(W + "lvlRestart") is { } restart)
            listRestartLevels[numId + ":" + level] = Int((string?)restart.Attribute(W + "val"), level);
        var levelIndent = lvl.Element(W + "pPr")?.Element(W + "ind");
        int indent = Int(ParagraphIndent(p),
            Int((string?)levelIndent?.Attribute(W + "start") ?? (string?)levelIndent?.Attribute(W + "left"), 0));
        return new(level, numId + ":" + level, format == "bullet" ? "ul" : "ol", start, 0, indent > 0 ? indent : null, htmlType);
    }

    private Dictionary<int, ListInfo> FindTypedLists(List<XElement> blocks, bool report = true)
    {
        var result = new Dictionary<int, ListInfo>();
        if (!options.InferTypedLists) return result;
        var regex = new Regex(@"^(?<marker>[•●▪◦*-]|(?<number>[0-9]{1,6})[.)])\s+", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        var date = new Regex(@"^(?:[1-9]|[12][0-9]|3[01])\.\s*(?:(?:0?[1-9]|1[0-2])\.\s*[0-9]{2,4}\b|(?:january|february|march|april|may|june|july|august|september|october|november|december)\b|\p{L}+\s+[0-9]{4}\b)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        for (int i = 0; i + 1 < blocks.Count; i++)
        {
            if (blocks[i].Name != W + "p" || EffectiveProperty(blocks[i], "numPr") is not null || HeadingLevel(blocks[i]) is not null) continue;
            string firstText = PlainText(blocks[i]);
            if (date.IsMatch(firstText)) continue;
            var first = regex.Match(firstText);
            if (!first.Success) continue;
            bool ordered = first.Groups["number"].Success;
            string markerSuffix = ordered ? first.Groups["marker"].Value[^1..] : first.Groups["marker"].Value;
            string? indent = ParagraphIndent(blocks[i]);
            int previous = ordered ? int.Parse(first.Groups["number"].Value, CultureInfo.InvariantCulture) : 0;
            var entries = new List<(int Index, Match Match)> { (i, first) };
            int j = i + 1;
            for (; j < blocks.Count && blocks[j].Name == W + "p" && EffectiveProperty(blocks[j], "numPr") is null && HeadingLevel(blocks[j]) is null; j++)
            {
                string text = PlainText(blocks[j]);
                if (date.IsMatch(text)) break;
                var m = regex.Match(text);
                if (!m.Success || m.Groups["number"].Success != ordered) break;
                if (ParagraphIndent(blocks[j]) != indent) break;
                if (ordered && (!int.TryParse(m.Groups["number"].Value, out var current) || current != previous + 1)) break;
                if ((ordered ? m.Groups["marker"].Value[^1..] : m.Groups["marker"].Value) != markerSuffix) break;
                previous++;
                entries.Add((j, m));
            }
            if (entries.Count < 2) continue;
            var start = ordered ? int.Parse(first.Groups["number"].Value, CultureInfo.InvariantCulture) : 1;
            foreach (var (index, match) in entries) result[index] = new(0, "typed:" + i, ordered ? "ol" : "ul", start, match.Length, Int(indent, 0) is > 0 and var n ? n : null, null);
            if (report) Warn("LIST_INFERRED", "A consecutive sequence of compatible typed markers was interpreted as a list.", blocks[i]);
            if (report && ((ordered && markerSuffix == ")") || (!ordered && markerSuffix != "•")))
                Warn("NUMBERING_PATTERN", "The typed list marker cannot be represented exactly without visual styling.", blocks[i]);
            i = j - 1;
        }
        return result;
    }

    private static void StripPrefix(XElement element, int count)
    {
        foreach (var node in element.DescendantNodes().OfType<XText>().ToList())
        {
            int take = Math.Min(count, node.Value.Length);
            node.Value = node.Value[take..];
            count -= take;
            if (count == 0) break;
        }
    }

    private Dictionary<int, int> FindHeadings(List<XElement> blocks)
    {
        var result = new Dictionary<int, int>();
        if (!options.InferHeadings || blocks.Count < 3) return result;
        var sizes = blocks.Where(b => b.Name == W + "p").Select(b => RunProperty(b.Elements(W + "r").FirstOrDefault(), b, "sz"))
            .Select(e => Int((string?)e?.Attribute(W + "val"), 0)).Where(n => n > 0).Order().ToArray();
        if (sizes.Length < 3) return result;
        int median = sizes[sizes.Length / 2];
        var anchors = blocks.Select((p, index) => (Paragraph: p, Index: index))
            .Where(item => item.Paragraph.Name == W + "p")
            .Select(item => (item.Index, Level: HeadingLevel(item.Paragraph), Size: Int((string?)RunProperty(item.Paragraph.Elements(W + "r").FirstOrDefault(), item.Paragraph, "sz")?.Attribute(W + "val"), 0)))
            .Where(item => item.Level is not null && item.Size > 0).ToArray();
        var typedLists = FindTypedLists(blocks, report: false);
        var candidates = new List<(int Index, int Size)>();
        for (int i = 1; i < blocks.Count - 1; i++)
        {
            var p = blocks[i];
            if (p.Name != W + "p" || blocks[i - 1].Name != W + "p" || blocks[i + 1].Name != W + "p" ||
                HeadingLevel(p) is not null || EffectiveProperty(p, "outlineLvl") is not null || EffectiveProperty(p, "numPr") is not null ||
                typedLists.ContainsKey(i)) continue;
            var text = PlainText(p).Trim();
            var run = p.Elements(W + "r").FirstOrDefault();
            int size = Int((string?)RunProperty(run, p, "sz")?.Attribute(W + "val"), 0);
            var bold = RunProperty(run, p, "b");
            if (text.Length is > 0 and <= 80 && size >= median * 1.25 && bold is not null && Enabled(bold))
                candidates.Add((i, size));
        }
        ChargeWork(candidates.Count);
        var sizeRanks = new Dictionary<int, int>();
        int clusterTop = 0, clusterRank = 0;
        foreach (var size in candidates.Select(c => c.Size).Distinct().OrderDescending())
        {
            if (clusterRank == 0 || (long)size * 10 <= (long)clusterTop * 9)
            {
                clusterRank = Math.Min(clusterRank + 1, 9);
                clusterTop = size;
            }
            sizeRanks[size] = clusterRank;
        }
        foreach (var (index, size) in candidates)
        {
            int rank = sizeRanks[size];
            if (anchors.Length > 0)
            {
                ChargeWork(anchors.Length);
                var anchor = anchors.MinBy(a => (Math.Abs(a.Size - size), Math.Abs(a.Index - index)));
                rank = anchor.Level!.Value;
                if (size >= anchor.Size * 1.1) rank--;
                else if (size <= anchor.Size * 0.9) rank++;
                rank = Math.Clamp(rank, 1, 9);
            }
            result[index] = rank;
            Warn("HEADING_INFERRED", $"Short bold text with a larger font than surrounding body text was interpreted as a level-{rank} heading.", blocks[index]);
        }
        return result;
    }

    private XElement Paragraph(XElement p, bool headingAllowed, int inferredHeading = 0)
    {
        int? level = headingAllowed ? HeadingLevel(p) ?? (inferredHeading > 0 ? inferredHeading : null) : null;
        XElement element;
        if (level is >= 1 and <= 6) element = new XElement("h" + level);
        else if (level > 6) element = new XElement("div", new XAttribute("role", "heading"), new XAttribute("aria-level", level.Value), new XAttribute("data-docx-outline-level", level.Value));
        else element = new XElement("p");
        if (level is not null)
        {
            if ((lastHeading is null && level > 1) || (lastHeading is not null && level > lastHeading + 1))
                Warn("HEADING_GAP", "Heading level skips a rank in the supplied content.", p);
            if (level == 1 && ++h1Count > 1) Warn("HEADING_REPEATED_H1", "Multiple level-one headings occur in the document.", p);
            lastHeading = level;
        }
        var pPr = p.Element(W + "pPr");
        var styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
        if (styleId is not null)
        {
            element.SetAttributeValue("data-docx-style", styleId);
            if (!styles.ContainsKey(styleId) && !Regex.IsMatch(styleId, @"^Heading[1-9]$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                Warn("STYLE_MISSING", "Referenced paragraph style is missing.", p);
        }
        var align = (string?)EffectiveProperty(p, "jc")?.Attribute(W + "val");
        if (align is not null) element.SetAttributeValue("data-docx-align", align);
        if (EffectiveProperty(p, "bidi") is { } bidi && Enabled(bidi)) element.SetAttributeValue("dir", "rtl");
        if (EffectiveProperty(p, "pageBreakBefore") is { } page && Enabled(page))
            element.SetAttributeValue("data-docx-page-break-before", "true");
        foreach (var child in p.Elements().Where(e => e.Name != W + "pPr")) Inline(element, child, p);
        while (fields.Count > 0)
        {
            fields.Pop();
            Warn("FIELD_UNCLOSED", "A field without an end marker was not fully interpreted.", p);
        }
        Coalesce(element);
        return element;
    }

    private static void Coalesce(XElement parent)
    {
        var children = parent.Nodes().ToList();
        parent.RemoveNodes();
        XNode? previous = null;
        foreach (var current in children)
        {
            if (previous is XElement first && current is XElement second &&
                     first.Name == second.Name && first.Name.LocalName is "span" or "strong" or "em" or "sup" or "sub" &&
                     first.Attribute("id") is null && first.Attribute("data-docx-break") is null &&
                     first.Attributes().Select(a => (a.Name, a.Value)).SequenceEqual(second.Attributes().Select(a => (a.Name, a.Value))))
            {
                foreach (var node in second.Nodes().ToList()) { node.Remove(); first.Add(node); }
            }
            else
            {
                parent.Add(current);
                previous = current;
            }
        }
        foreach (var child in parent.Elements().ToList()) Coalesce(child);
    }

    private int? HeadingLevel(XElement p)
    {
        var outline = EffectiveProperty(p, "outlineLvl");
        if (outline is not null)
        {
            var value = Int((string?)outline.Attribute(W + "val"), 9);
            if (value is >= 0 and <= 8) return value + 1;
            return null;
        }
        string? id = ParagraphStyleId(p);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (id is not null && seen.Add(id))
        {
            if (Regex.Match(id, @"^Heading([1-9])$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) is { Success: true } match)
                return int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
            id = styles.TryGetValue(id, out var style) ? (string?)style.Element(W + "basedOn")?.Attribute(W + "val") : null;
        }
        return null;
    }

    private XElement? EffectiveProperty(XElement p, string name)
    {
        var direct = p.Element(W + "pPr")?.Element(W + name);
        if (direct is not null) return direct;
        foreach (var style in StyleChain(ParagraphStyleId(p), p))
            if (style.Element(W + "pPr")?.Element(W + name) is { } property) return property;
        foreach (var properties in TableStyleProperties(p, "pPr"))
            if (properties.Element(W + name) is { } property) return property;
        return defaultParagraphProperties?.Element(W + name);
    }

    private XElement? NumberingProperty(XElement p, string name)
    {
        var direct = p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + name);
        if (direct is not null) return direct;
        foreach (var style in StyleChain(ParagraphStyleId(p), p))
            if (style.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + name) is { } property) return property;
        return defaultParagraphProperties?.Element(W + "numPr")?.Element(W + name);
    }

    private string? ParagraphIndent(XElement p)
    {
        static string? Read(XElement? properties)
        {
            var indent = properties?.Element(W + "ind");
            return (string?)indent?.Attribute(W + "start") ?? (string?)indent?.Attribute(W + "left");
        }
        var direct = Read(p.Element(W + "pPr"));
        if (direct is not null) return direct;
        foreach (var style in StyleChain(ParagraphStyleId(p), p))
            if (Read(style.Element(W + "pPr")) is { } value) return value;
        return Read(defaultParagraphProperties);
    }

    private string? ParagraphStyleId(XElement p) =>
        (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") ?? defaultParagraphStyle;

    private List<XElement> StyleChain(string? id, XElement location)
    {
        if (id is null) return [];
        if (styleChains.TryGetValue(id, out var cached)) return cached;
        var initialId = id;
        var chain = new List<XElement>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (id is not null && styles.TryGetValue(id, out var style))
        {
            ChargeWork(1);
            if (!seen.Add(id))
            {
                if (reportedStyleCycles.Add(id)) Warn("STYLE_CYCLE", "Style inheritance cycle detected.", location);
                break;
            }
            chain.Add(style);
            id = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
        }
        if (id is not null && chain.Count > 0 && !styles.ContainsKey(id))
            Warn("STYLE_MISSING", "Referenced base style is missing.", location);
        styleChains[initialId] = chain;
        return chain;
    }

    private void ChargeWork(long amount)
    {
        inferenceWork += amount;
        if (inferenceWork > options.MaxInferenceWork) throw new InvalidDataException("Inference work limit exceeded.");
    }

    private InlineSemanticStyle InlineStyleSemantic(XElement run, XElement paragraph)
    {
        var mappings = options.InlineStyleMappings;
        var id = (string?)run.Element(W + "rPr")?.Element(W + "rStyle")?.Attribute(W + "val");
        if (mappings is null || id is null) return InlineSemanticStyle.None;
        if (mappings.TryGetValue(id, out var direct)) return direct;
        foreach (var style in StyleChain(id, paragraph))
            if ((string?)style.Attribute(W + "styleId") is { } styleId && mappings.TryGetValue(styleId, out var inherited))
                return inherited;
        return InlineSemanticStyle.None;
    }

    private XElement? RunProperty(XElement? run, XElement paragraph, string name)
    {
        var props = run?.Element(W + "rPr");
        var direct = props?.Element(W + name);
        var character = StyleChain((string?)props?.Element(W + "rStyle")?.Attribute(W + "val"), paragraph);
        var paragraphStyles = StyleChain(ParagraphStyleId(paragraph), paragraph);
        var tableProperties = TableStyleProperties(paragraph, "rPr");
        if (name is "rFonts" or "lang")
        {
            var combined = new XElement(W + name);
            var layers = new[] { defaultRunProperties?.Element(W + name) }
                .Concat(tableProperties.AsEnumerable().Reverse().Select(properties => properties.Element(W + name)))
                .Concat(paragraphStyles.AsEnumerable().Reverse().Concat(character.AsEnumerable().Reverse()).Select(style => style.Element(W + "rPr")?.Element(W + name)))
                .Append(direct);
            bool present = false;
            foreach (var layer in layers)
            {
                if (layer is null) continue;
                present = true;
                if (name == "rFonts" && layer.Attribute(W + "ascii") is not null && layer.Attribute(W + "asciiTheme") is null)
                    combined.SetAttributeValue(W + "asciiTheme", null);
                foreach (var attribute in layer.Attributes().Where(a => !a.IsNamespaceDeclaration))
                    combined.SetAttributeValue(attribute.Name, attribute.Value);
            }
            return present ? combined : null;
        }
        if (direct is not null) return direct;
        if (name is "b" or "i")
        {
            var defaultValue = defaultRunProperties?.Element(W + name);
            bool value = defaultValue is not null && Enabled(defaultValue);
            bool present = defaultValue is not null;
            foreach (var properties in tableProperties.AsEnumerable().Reverse())
            {
                var property = properties.Element(W + name);
                if (property is null) continue;
                present = true;
                if (Enabled(property)) value = !value;
            }
            foreach (var style in paragraphStyles.AsEnumerable().Reverse().Concat(character.AsEnumerable().Reverse()))
            {
                var property = style.Element(W + "rPr")?.Element(W + name);
                if (property is null) continue;
                present = true;
                if (Enabled(property)) value = !value;
            }
            return present ? new XElement(W + name, new XAttribute(W + "val", value ? "1" : "0")) : null;
        }
        foreach (var style in character.Concat(paragraphStyles))
            if (style.Element(W + "rPr")?.Element(W + name) is { } property) return property;
        foreach (var properties in tableProperties)
            if (properties.Element(W + name) is { } property) return property;
        return defaultRunProperties?.Element(W + name);
    }

    private List<XElement> TableStyleProperties(XElement paragraph, string group)
    {
        var cell = paragraph.Ancestors(W + "tc").FirstOrDefault();
        if (cell is null) return [];
        if (tablePropertyCache.TryGetValue((cell, group), out var cached)) return cached;
        var row = cell.Parent;
        var table = row?.Parent;
        var result = new List<XElement>();
        if (row?.Name != W + "tr" || table?.Name != W + "tbl") return result;
        var tableProperties = table.Element(W + "tblPr");
        var styleId = (string?)tableProperties?.Element(W + "tblStyle")?.Attribute(W + "val");
        var look = tableProperties?.Element(W + "tblLook");
        bool IsEnabled(string name, int mask)
        {
            var value = (string?)look?.Attribute(W + name);
            if (value is not null) return value is not ("0" or "false" or "off");
            return int.TryParse((string?)look?.Attribute(W + "val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int flags) && (flags & mask) != 0;
        }
        bool Applies(string? type) => type switch
        {
            "firstRow" => IsEnabled("firstRow", 0x20) && !row.ElementsBeforeSelf(W + "tr").Any(),
            "lastRow" => IsEnabled("lastRow", 0x40) && !row.ElementsAfterSelf(W + "tr").Any(),
            "firstCol" => IsEnabled("firstColumn", 0x80) && !cell.ElementsBeforeSelf(W + "tc").Any(),
            "lastCol" => IsEnabled("lastColumn", 0x100) && !cell.ElementsAfterSelf(W + "tc").Any(),
            _ => false
        };
        foreach (var style in StyleChain(styleId, paragraph))
        {
            foreach (var conditional in style.Elements(W + "tblStylePr").Where(e => Applies((string?)e.Attribute(W + "type"))))
                if (conditional.Element(W + group) is { } properties) result.Add(properties);
            if (style.Element(W + group) is { } baseProperties) result.Add(baseProperties);
        }
        tablePropertyCache[(cell, group)] = result;
        return result;
    }

    private void Inline(XElement parent, XElement node, XElement paragraph)
    {
        token.ThrowIfCancellationRequested();
        var name = node.Name;
        if (name == W + "fldChar")
        {
            switch ((string?)node.Attribute(W + "fldCharType"))
            {
                case "begin": fields.Push(new FieldState(parent)); break;
                case "separate" when fields.Count > 0:
                    var field = fields.Peek();
                    field.Separated = true;
                    var destination = FieldDestination(field.Instruction.ToString());
                    if (destination?.StartsWith('#') == true) destination = BookmarkHref(destination[1..], node);
                    if (destination is not null && SafeLink(destination))
                    {
                        field.Output = new XElement("a", new XAttribute("href", destination));
                        field.Parent.Add(field.Output);
                    }
                    else
                    {
                        field.Output = field.Parent;
                        Warn("FIELD_RESULT_ONLY", "Field instructions were not evaluated; displayed results were retained.", node);
                    }
                    break;
                case "end" when fields.Count > 0: fields.Pop(); break;
                default: Warn("FIELD_INVALID", "Unexpected field marker was ignored.", node); break;
            }
            return;
        }
        if (name == W + "instrText")
        {
            if (fields.Count > 0 && !fields.Peek().Separated) fields.Peek().Instruction.Append(node.Value);
            else Warn("FIELD_INVALID", "Field instruction outside a field was ignored.", node);
            return;
        }
        if (fields.Count > 0)
        {
            var field = fields.Peek();
            if (field.Separated && ReferenceEquals(parent, field.Parent)) parent = field.Output!;
        }
        if (name == W + "del" || name == W + "moveFrom" || name == W + "commentRangeStart" || name == W + "commentRangeEnd" ||
            name == W + "commentReference" || name == W + "delText" || name == W + "lastRenderedPageBreak" ||
            name == W + "bookmarkEnd" || name == W + "proofErr" || name == W + "permStart" || name == W + "permEnd" ||
            name == W + "sdtPr" || name == W + "smartTagPr" || name == W + "footnoteReference" || name == W + "endnoteReference" ||
            name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math") return;
        if (name == W + "t") { parent.Add(new XText(node.Value)); return; }
        if (name == W + "tab") { parent.Add(new XText("\t")); return; }
        if (name == W + "noBreakHyphen") { parent.Add(new XText("\u2011")); return; }
        if (name == W + "softHyphen") { parent.Add(new XText("\u00ad")); return; }
        if (name == W + "br" || name == W + "cr")
        {
            string? type = (string?)node.Attribute(W + "type");
            parent.Add(type is "page" or "column"
                ? new XElement("span", new XAttribute("data-docx-break", type), new XAttribute("aria-hidden", "true"))
                : new XElement("br"));
            return;
        }
        if (name == W + "bookmarkStart")
        {
            AddBookmark(parent, node);
            return;
        }
        if (name == W + "hyperlink")
        {
            var anchor = (string?)node.Attribute(W + "anchor");
            var relId = (string?)node.Attribute(R + "id");
            string? href = anchor is not null ? BookmarkHref(anchor, node) : relId is not null && relationships.TryGetValue(relId, out var rel) ? (string?)rel.Attribute("Target") : null;
            if (href is not null && SafeLink(href))
            {
                var link = new XElement("a", new XAttribute("href", href));
                foreach (var child in node.Elements()) Inline(link, child, paragraph);
                parent.Add(link);
            }
            else
            {
                Warn("LINK_BLOCKED", "Unsafe or unresolved hyperlink was removed.", node);
                foreach (var child in node.Elements()) Inline(parent, child, paragraph);
            }
            return;
        }
        if (name == W + "fldSimple")
        {
            var instruction = (string?)node.Attribute(W + "instr") ?? "";
            var destination = FieldDestination(instruction);
            if (destination?.StartsWith('#') == true) destination = BookmarkHref(destination[1..], node);
            if (destination is not null && SafeLink(destination))
            {
                var link = new XElement("a", new XAttribute("href", destination));
                foreach (var child in node.Elements()) Inline(link, child, paragraph);
                parent.Add(link);
            }
            else
            {
                Warn("FIELD_RESULT_ONLY", "Field instructions were not evaluated; displayed results were retained.", node);
                foreach (var child in node.Elements()) Inline(parent, child, paragraph);
            }
            return;
        }
        if (name == W + "drawing")
        {
            Image(parent, node);
            return;
        }
        if (name == W + "r")
        {
            if (node.Elements().Any(e => e.Name == W + "fldChar" || e.Name == W + "instrText"))
            {
                foreach (var child in node.Elements().Where(e => e.Name != W + "rPr"))
                {
                    if (child.Name == W + "fldChar" || child.Name == W + "instrText") Inline(parent, child, paragraph);
                    else Inline(parent, new XElement(W + "r", node.Element(W + "rPr") is { } props ? new XElement(props) : null, new XElement(child)), paragraph);
                }
                return;
            }
            if ((string?)node.Element(W + "rPr")?.Element(W + "rStyle")?.Attribute(W + "val") is { } characterStyle &&
                !styles.ContainsKey(characterStyle))
                Warn("STYLE_MISSING", "Referenced character style is missing.", node);
            XElement container = parent;
            var attrs = new List<XAttribute>();
            foreach (var (property, attr) in new[] { ("sz", "size"), ("highlight", "highlight"), ("u", "underline") })
                if ((string?)RunProperty(node, paragraph, property)?.Attribute(W + "val") is { } value) attrs.Add(new XAttribute("data-docx-" + attr, value));
            var color = ResolveColor(RunProperty(node, paragraph, "color"), node);
            if (color is not null) attrs.Add(new XAttribute("data-docx-color", color));
            var font = ResolveFont(RunProperty(node, paragraph, "rFonts"), node);
            if (font is not null) attrs.Add(new XAttribute("data-docx-font", font));
            if ((string?)RunProperty(node, paragraph, "lang")?.Attribute(W + "val") is { } lang) attrs.Add(new XAttribute("lang", lang));
            if (RunProperty(node, paragraph, "rtl") is { } rtl && Enabled(rtl)) attrs.Add(new XAttribute("dir", "rtl"));
            bool bold = RunProperty(node, paragraph, "b") is { } b && Enabled(b);
            bool italic = RunProperty(node, paragraph, "i") is { } it && Enabled(it);
            var semantic = InlineStyleSemantic(node, paragraph);
            if (!options.SemanticBoldItalic && bold) attrs.Add(new XAttribute("data-docx-bold", "true"));
            if (!options.SemanticBoldItalic && italic) attrs.Add(new XAttribute("data-docx-italic", "true"));
            if (attrs.Count > 0) { var span = new XElement("span", attrs); container.Add(span); container = span; }
            if ((options.SemanticBoldItalic && bold) || (semantic & InlineSemanticStyle.Strong) != 0) { var strong = new XElement("strong"); container.Add(strong); container = strong; }
            if ((options.SemanticBoldItalic && italic) || (semantic & InlineSemanticStyle.Emphasis) != 0) { var em = new XElement("em"); container.Add(em); container = em; }
            var vert = (string?)RunProperty(node, paragraph, "vertAlign")?.Attribute(W + "val");
            if (vert is "superscript" or "subscript") { var sup = new XElement(vert == "superscript" ? "sup" : "sub"); container.Add(sup); container = sup; }
            foreach (var child in node.Elements().Where(e => e.Name != W + "rPr")) Inline(container, child, paragraph);
            return;
        }
        if (name == W + "ins" || name == W + "moveTo" || name == W + "smartTag" || name == W + "sdt" || name == W + "sdtContent")
        {
            foreach (var child in node.Elements()) Inline(parent, child, paragraph);
            return;
        }
        if (name == W + "object" || name == W + "pict")
        {
            Image(parent, node);
            return;
        }
        if (name == W + "txbxContent") return;
        if (node.HasElements)
        {
            Warn("INLINE_WRAPPER_UNSUPPORTED", $"Unsupported {name.LocalName} wrapper flattened to retain supported content.", node);
            foreach (var child in node.Elements()) Inline(parent, child, paragraph);
        }
        else Warn("INLINE_OMITTED", $"Unsupported inline {name.LocalName} content omitted.", node);
    }

    private sealed class FieldState(XElement parent)
    {
        public XElement Parent { get; } = parent;
        public XElement? Output { get; set; }
        public StringBuilder Instruction { get; } = new();
        public bool Separated { get; set; }
    }

    private static string? FieldDestination(string instruction)
    {
        var local = Regex.Match(instruction, "^\\s*HYPERLINK\\s+\\\\l\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (local.Success) return "#" + local.Groups[1].Value;
        var external = Regex.Match(instruction, "^\\s*HYPERLINK\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (!external.Success) return null;
        var target = external.Groups[1].Value;
        var fragment = Regex.Match(instruction[external.Length..], "\\\\l\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (fragment.Success) target = target.Split('#')[0] + "#" + Uri.EscapeDataString(fragment.Groups[1].Value);
        return target;
    }

    private void AddBookmark(XElement parent, XElement source)
    {
        var name = (string?)source.Attribute(W + "name");
        if (string.IsNullOrEmpty(name)) return;
        if (!bookmarks.Add(name))
        {
            Warn("BOOKMARK_DUPLICATE", "A duplicate bookmark name was ignored.", source);
            return;
        }
        parent.Add(new XElement("span", new XAttribute("id", bookmarkIds[name])));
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

    private string? ResolveFont(XElement? fonts, XElement source)
    {
        var themeName = (string?)fonts?.Attribute(W + "asciiTheme");
        if (themeName is not null)
        {
            string? group = themeName.StartsWith("major", StringComparison.OrdinalIgnoreCase) ? "majorFont" :
                themeName.StartsWith("minor", StringComparison.OrdinalIgnoreCase) ? "minorFont" : null;
            var font = group is null ? null : (string?)theme?.Element(A + "themeElements")?.Element(A + "fontScheme")?.Element(A + group)?.Element(A + "latin")?.Attribute("typeface");
            if (!string.IsNullOrWhiteSpace(font)) return font;
            Warn("THEME_FONT_UNRESOLVED", "Theme font could not be resolved.", source);
        }
        return (string?)fonts?.Attribute(W + "ascii");
    }

    private string? ResolveColor(XElement? color, XElement source)
    {
        if (color is null) return null;
        var themeName = (string?)color.Attribute(W + "themeColor");
        var fallback = (string?)color.Attribute(W + "val");
        if (themeName is null) return fallback;
        string slot = themeName switch
        {
            "text1" or "dark1" => "dk1",
            "text2" or "dark2" => "dk2",
            "background1" or "light1" => "lt1",
            "background2" or "light2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            _ => themeName
        };
        if (slot is not ("dk1" or "dk2" or "lt1" or "lt2" or "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6" or "hlink" or "folHlink"))
        {
            Warn("THEME_COLOR_UNRESOLVED", "Invalid theme color was ignored.", source);
            return fallback;
        }
        var entry = theme?.Element(A + "themeElements")?.Element(A + "clrScheme")?.Element(A + slot);
        var rgb = (string?)entry?.Element(A + "srgbClr")?.Attribute("val") ?? (string?)entry?.Element(A + "sysClr")?.Attribute("lastClr");
        if (rgb is null || !Regex.IsMatch(rgb, @"\A[0-9a-fA-F]{6}\z", RegexOptions.CultureInvariant))
        {
            Warn("THEME_COLOR_UNRESOLVED", "Theme color could not be resolved.", source);
            return fallback;
        }
        var tint = (string?)color.Attribute(W + "themeTint");
        var shade = (string?)color.Attribute(W + "themeShade");
        if ((tint is not null && !byte.TryParse(tint, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)) ||
            (shade is not null && !byte.TryParse(shade, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)))
        {
            Warn("THEME_COLOR_UNRESOLVED", "Invalid theme color transform was ignored.", source);
            return fallback;
        }
        var bytes = System.Convert.FromHexString(rgb);
        double shadeFactor = shade is null ? 1 : byte.Parse(shade, NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
        double tintFactor = tint is null ? 1 : byte.Parse(tint, NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
        double red = bytes[0] / 255.0, green = bytes[1] / 255.0, blue = bytes[2] / 255.0;
        double max = Math.Max(red, Math.Max(green, blue)), min = Math.Min(red, Math.Min(green, blue));
        double delta = max - min, lightness = (max + min) / 2;
        double saturation = delta == 0 ? 0 : delta / (1 - Math.Abs(2 * lightness - 1));
        double hue = delta == 0 ? 0 : max == red ? ((green - blue) / delta + 6) % 6 :
            max == green ? (blue - red) / delta + 2 : (red - green) / delta + 4;
        lightness = lightness * shadeFactor * tintFactor + (1 - tintFactor);
        double chroma = (1 - Math.Abs(2 * lightness - 1)) * saturation;
        double x = chroma * (1 - Math.Abs(hue % 2 - 1));
        var (r, g, b) = hue switch
        {
            < 1 => (chroma, x, 0d),
            < 2 => (x, chroma, 0d),
            < 3 => (0d, chroma, x),
            < 4 => (0d, x, chroma),
            < 5 => (x, 0d, chroma),
            _ => (chroma, 0d, x)
        };
        double offset = lightness - chroma / 2;
        double[] components = [r + offset, g + offset, b + offset];
        for (int i = 0; i < bytes.Length; i++)
            bytes[i] = (byte)Math.Clamp((int)Math.Round(components[i] * 255, MidpointRounding.AwayFromZero), 0, 255);
        return System.Convert.ToHexString(bytes);
    }

    private void Image(XElement parent, XElement drawing)
    {
        var blip = drawing.Descendants(A + "blip").FirstOrDefault();
        var imageData = drawing.Descendants(V + "imagedata").FirstOrDefault();
        string? relId = (string?)blip?.Attribute(R + "embed") ??
            (string?)imageData?.Attribute(R + "id") ?? (string?)imageData?.Attribute(Office + "relid");
        if (relId is null || !relationships.TryGetValue(relId, out var rel) || (string?)rel.Attribute("TargetMode") == "External")
        { Warn("IMAGE_MISSING", "External or unresolved image omitted.", drawing); return; }
        var target = (string?)rel.Attribute("Target");
        string path;
        try { path = ResolvePart(mainPart, target ?? ""); }
        catch (InvalidDataException) { Warn("IMAGE_MISSING", "Invalid image path omitted.", drawing); return; }
        if (!parts.TryGetValue(path, out var bytes))
        { Warn("IMAGE_MISSING", "Image is missing.", drawing); return; }
        if (bytes.LongLength > options.MaxAssetBytes) throw new InvalidDataException("Image exceeds the asset size limit.");
        var (media, ext) = ImageType(bytes);
        if (media is null) { Warn("IMAGE_UNSUPPORTED", "Unsupported or unsafe image omitted.", drawing); return; }
        string filename = "assets/" + System.Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() + ext;
        assets.TryAdd(filename, new ConversionAsset(filename, media, bytes));
        var image = new XElement("img", new XAttribute("src", filename));
        var docPr = drawing.Descendants(WP + "docPr").FirstOrDefault();
        var description = (string?)docPr?.Attribute("descr");
        if (string.IsNullOrWhiteSpace(description)) description = (string?)docPr?.Attribute("title");
        if (string.IsNullOrWhiteSpace(description)) description = (string?)drawing.Descendants(V + "shape").FirstOrDefault()?.Attribute("alt");
        bool decorative = docPr?.Descendants().Any(e => e.Name.LocalName == "decorative" &&
            e.Name.NamespaceName == "http://schemas.microsoft.com/office/drawing/2017/decorative" && (string?)e.Attribute("val") is "1" or "true") == true;
        if (decorative) image.SetAttributeValue("alt", "");
        else if (!string.IsNullOrWhiteSpace(description)) image.SetAttributeValue("alt", description);
        else Warn("IMAGE_ALT_MISSING", "Image has no author-supplied alternative text.", drawing);
        parent.Add(image);
    }

    private static (string?, string) ImageType(byte[] b)
    {
        if (b.Length >= 8 && b.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 })) return ("image/png", ".png");
        if (b.Length >= 3 && b[0] == 255 && b[1] == 216 && b[2] == 255) return ("image/jpeg", ".jpg");
        if (b.Length >= 6 && (Encoding.ASCII.GetString(b, 0, 6) is "GIF87a" or "GIF89a")) return ("image/gif", ".gif");
        if (b.Length >= 12 && Encoding.ASCII.GetString(b, 0, 4) == "RIFF" && Encoding.ASCII.GetString(b, 8, 4) == "WEBP") return ("image/webp", ".webp");
        return (null, "");
    }

    private XElement Table(XElement table)
    {
        var result = new XElement("table");
        var caption = (string?)table.Element(W + "tblPr")?.Element(W + "tblCaption")?.Attribute(W + "val");
        if (!string.IsNullOrWhiteSpace(caption)) result.Add(new XElement("caption", caption));
        var tableStyleId = (string?)table.Element(W + "tblPr")?.Element(W + "tblStyle")?.Attribute(W + "val");
        if (tableStyleId is not null)
        {
            if (!styles.ContainsKey(tableStyleId)) Warn("STYLE_MISSING", "Referenced table style is missing.", table);
            else
            {
                var look = table.Element(W + "tblPr")?.Element(W + "tblLook");
                var conditionalTypes = StyleChain(tableStyleId, table).SelectMany(s => s.Elements(W + "tblStylePr"))
                    .Select(s => (string?)s.Attribute(W + "type")).ToList();
                if (conditionalTypes.Any(type => type is not ("firstRow" or "lastRow" or "firstCol" or "lastCol")) ||
                    conditionalTypes.Any(type => look?.Attribute(W + (type switch { "firstCol" => "firstColumn", "lastCol" => "lastColumn", _ => type ?? "" })) is null &&
                        look?.Attribute(W + "val") is null))
                    Warn("TABLE_STYLE_PARTIAL", "Some conditional table style formatting could not be resolved.", table);
            }
        }
        int tableNumber = ++tableCount;
        var rows = table.Elements(W + "tr").ToList();
        bool validGrid = true;
        int GridValue(XElement? element, int fallback, int minimum)
        {
            if (element is null) return fallback;
            if (!int.TryParse((string?)element.Attribute(W + "val"), NumberStyles.None, CultureInfo.InvariantCulture, out int value) || value < minimum)
            {
                Warn("TABLE_GRID_INVALID", "Invalid table grid value was replaced with a safe default.", element);
                validGrid = false;
                return fallback;
            }
            if (value > options.MaxTableColumns) throw new InvalidDataException("Table column limit exceeded.");
            return value;
        }
        var cellSpans = rows.SelectMany(Cells).ToDictionary(cell => cell, cell => GridValue(cell.Element(W + "tcPr")?.Element(W + "gridSpan"), 1, 1));
        var before = rows.ToDictionary(row => row, row => GridValue(row.Element(W + "trPr")?.Element(W + "gridBefore"), 0, 0));
        var widths = new List<int>();
        foreach (var row in rows)
        {
            long width = before[row] + (long)GridValue(row.Element(W + "trPr")?.Element(W + "gridAfter"), 0, 0);
            foreach (var cell in Cells(row)) width += cellSpans[cell];
            if (width > options.MaxTableColumns) throw new InvalidDataException("Table column limit exceeded.");
            widths.Add((int)width);
        }
        bool rectangular = validGrid && widths.Count > 0 && widths.Distinct().Count() == 1;
        var columnHeaders = new List<(int Start, int End, string Id)>();
        int headerNumber = 0;
        var thead = new XElement("thead");
        var tbody = new XElement("tbody");
        var tfoot = new XElement("tfoot");
        TableMapping? mapping = null;
        options.TableMappings?.TryGetValue(tableNumber, out mapping);
        if (mapping?.HeaderRows is < 0 || mapping?.FooterRows is < 0 ||
            mapping?.HeaderRows > rows.Count || mapping?.FooterRows > rows.Count)
            throw new ArgumentOutOfRangeException(nameof(options), "Table mapping row counts must be within the table.");
        int explicitHeaders = rows.TakeWhile(r => r.Element(W + "trPr")?.Element(W + "tblHeader") is { } h && Enabled(h)).Count();
        var firstHeaderProperty = rows.FirstOrDefault()?.Element(W + "trPr")?.Element(W + "tblHeader");
        bool inferredHeader = mapping?.HeaderRows is null && options.InferTableSemantics && firstHeaderProperty is null && rows.Count >= 2 && Cells(rows[0]).Count >= 2 &&
            Cells(rows[0]).All(BoldCell) && rows.Skip(1).SelectMany(Cells).Any(c => !BoldCell(c)) &&
            Cells(rows[0]).All(c => PlainText(c).Trim().Length is > 0 and <= 80);
        if (inferredHeader && rows[0].Element(W + "trPr")?.Element(W + "tblHeader") is null)
            Warn("TABLE_HEADER_INFERRED", "A uniformly bold, short first row distinct from data rows was treated as column headers.", rows[0]);
        bool footer = mapping?.FooterRows is null && options.InferTableSemantics && rows.Count >= 3 && Cells(rows[^1]).Any(c => Regex.IsMatch(PlainText(c).Trim(), @"^(total|sum|subtotal)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) &&
            Cells(rows[^1]).Any(BoldCell) && rows.Skip(1).SkipLast(1).SelectMany(Cells).Any(c => !BoldCell(c));
        if (footer) Warn("TABLE_FOOTER_INFERRED", "A visually distinct total row was treated as a footer.", rows[^1]);
        int headerRows = Math.Max(explicitHeaders, mapping?.HeaderRows ?? (inferredHeader ? 1 : 0));
        int footerRows = mapping?.FooterRows ?? (footer ? 1 : 0);
        if (headerRows + footerRows > rows.Count) throw new ArgumentException("Mapped table headers and footers overlap.");
        int skipHeader = headerRows;
        bool inferRowHeaders = mapping?.FirstColumnHeaders is null && options.InferTableSemantics && rows.Count >= 2 && rows.All(r => Cells(r).Count >= 2) &&
            rows.Skip(skipHeader).All(r => BoldCell(Cells(r)[0])) &&
            rows.Skip(skipHeader).SelectMany(r => Cells(r).Skip(1)).Any(c => !BoldCell(c));
        bool rowHeaders = mapping?.FirstColumnHeaders ?? inferRowHeaders;
        if (inferRowHeaders) Warn("TABLE_ROW_HEADER_INFERRED", "Bold first-column cells distinct from data cells were treated as row headers.", table);
        List<List<XElement>> LogicalCells(XElement row)
        {
            var groups = new List<List<XElement>>();
            bool merging = false;
            foreach (var cell in Cells(row))
            {
                var horizontal = cell.Element(W + "tcPr")?.Element(W + "hMerge");
                var value = (string?)horizontal?.Attribute(W + "val");
                if (horizontal is not null && (value is null or "continue"))
                {
                    if (merging) { groups[^1].Add(cell); continue; }
                    Warn("TABLE_MERGE_INVALID", "Horizontal merge has no matching preceding cell.", cell);
                    rectangular = false;
                }
                else if (horizontal is not null && value != "restart")
                {
                    Warn("TABLE_MERGE_INVALID", "Invalid horizontal merge value was ignored.", cell);
                    rectangular = false;
                }
                groups.Add([cell]);
                merging = horizontal is not null && value == "restart";
            }
            return groups;
        }
        var logicalRows = rows.ToDictionary(row => row, LogicalCells);
        var cellMergeStates = new Dictionary<List<XElement>, string>();
        var previousGrid = new Dictionary<int, (int Span, int Group)>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = rows[rowIndex];
            int group = rowIndex < headerRows ? 0 : rowIndex >= rows.Count - footerRows ? 2 : 1;
            int col = before[row];
            var nextGrid = new Dictionary<int, (int Span, int Group)>();
            foreach (var logicalCell in logicalRows[row])
            {
                int span = logicalCell.Sum(c => cellSpans[c]);
                var states = logicalCell.Select(c =>
                {
                    var merge = c.Element(W + "tcPr")?.Element(W + "vMerge");
                    var value = (string?)merge?.Attribute(W + "val");
                    if (merge is null) return "none";
                    if (value is null or "continue") return "continue";
                    if (value == "restart") return "restart";
                    Warn("TABLE_MERGE_INVALID", "Invalid vertical merge value was ignored.", c);
                    rectangular = false;
                    return "none";
                }).Distinct(StringComparer.Ordinal).ToList();
                if (states.Count > 1)
                {
                    Warn("TABLE_MERGE_COMPLEX", "Inconsistent vertical merges in a horizontal span require manual review.", logicalCell[0]);
                    rectangular = false;
                }
                string state = states.Count == 1 ? states[0] : "none";
                cellMergeStates[logicalCell] = state;
                if (state == "continue" && (!previousGrid.TryGetValue(col, out var previous) || previous.Span != span || previous.Group != group))
                    rectangular = false;
                if (state != "none") nextGrid[col] = (span, group);
                col += span;
            }
            previousGrid = nextGrid;
        }
        bool HasCellContent(XElement cell) => cell.Elements().Any(block =>
            block.Name != W + "tcPr" && (block.Name != W + "p" ||
                block.Descendants().Any(e =>
                    !e.Ancestors().TakeWhile(a => a != block).Any(a => a.Name == W + "pPr" || a.Name == W + "rPr") &&
                    e.Name != W + "pPr" && e.Name != W + "rPr" && e.Name != W + "r" &&
                    (e.Name != W + "t" || e.Value.Length > 0))));
        void PreserveContinuation(XElement target, XElement cell)
        {
            if (!HasCellContent(cell)) return;
            Warn("TABLE_MERGE_CONTENT", "Content in a continuation cell was preserved in the merged cell.", cell);
            RenderBlocks(target, cell.Elements().Where(e => e.Name != W + "tcPr").ToList());
        }
        var vertical = new Dictionary<int, (XElement Cell, int Span, int Group)>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = rows[rowIndex];
            bool header = rowIndex < headerRows;
            int group = header ? 0 : rowIndex >= rows.Count - footerRows ? 2 : 1;
            var tr = new XElement("tr");
            string? rowHeaderId = null;
            var nextVertical = new Dictionary<int, (XElement Cell, int Span, int Group)>();
            int col = before[row];
            if (col > 0) tr.Add(new XElement("td", new XAttribute("colspan", col), new XAttribute("aria-hidden", "true")));
            foreach (var logicalCell in logicalRows[row])
            {
                var cell = logicalCell[0];
                int span = logicalCell.Sum(c => cellSpans[c]);
                string mergeState = cellMergeStates[logicalCell];
                if (mergeState == "continue" && vertical.TryGetValue(col, out var above) && above.Span == span && above.Group == group)
                {
                    above.Cell.SetAttributeValue("rowspan", Int((string?)above.Cell.Attribute("rowspan"), 1) + 1);
                    foreach (var part in logicalCell) PreserveContinuation(above.Cell, part);
                    if (!header && rowHeaders && col == 0) rowHeaderId = (string?)above.Cell.Attribute("id");
                    nextVertical[col] = above;
                    col += span;
                    continue;
                }
                if (mergeState == "continue") Warn("TABLE_MERGE_INVALID", "Vertical merge has no matching preceding cell.", cell);
                var rowHeader = !header && rowHeaders && col == 0;
                var td = new XElement(header || rowHeader ? "th" : "td");
                if (header || rowHeader)
                {
                    if (!header || span == 1) td.SetAttributeValue("scope", header ? "col" : "row");
                    if (rectangular)
                    {
                        string id = $"docx-t{tableNumber}-h{++headerNumber}";
                        while (!reservedIds.Add(id)) id += "-x";
                        td.SetAttributeValue("id", id);
                        if (header) columnHeaders.Add((col, col + span, id));
                        else rowHeaderId = id;
                    }
                }
                else if (rectangular)
                {
                    var headers = columnHeaders.Where(h => h.Start < col + span && h.End > col).Select(h => h.Id).ToList();
                    if (rowHeaderId is not null) headers.Add(rowHeaderId);
                    if (headers.Count > 0) td.SetAttributeValue("headers", string.Join(" ", headers));
                }
                if (span > 1) td.SetAttributeValue("colspan", span);
                if (mergeState != "none") nextVertical[col] = (td, span, group);
                RenderBlocks(td, cell.Elements().Where(e => e.Name != W + "tcPr").ToList());
                foreach (var part in logicalCell.Skip(1)) PreserveContinuation(td, part);
                tr.Add(td);
                col += span;
            }
            vertical = nextVertical;
            (header ? thead : rowIndex >= rows.Count - footerRows ? tfoot : tbody).Add(tr);
        }
        if (!rectangular && (thead.HasElements || rowHeaders))
            Warn("TABLE_COMPLEX_HEADERS", "Irregular table grid prevents reliable header associations.", table);
        if (thead.HasElements) result.Add(thead);
        if (tbody.HasElements) result.Add(tbody);
        if (tfoot.HasElements) result.Add(tfoot);
        return result;
    }

    private static List<XElement> Cells(XElement row) => row.Elements(W + "tc").ToList();
    private bool BoldCell(XElement cell)
    {
        var runs = cell.Descendants(W + "r").Where(r => r.Descendants(W + "t").Any(t => !string.IsNullOrWhiteSpace(t.Value))).ToList();
        return runs.Count > 0 && runs.All(r => r.Ancestors(W + "p").FirstOrDefault() is { } p && RunProperty(r, p, "b") is { } b && Enabled(b));
    }
    private static bool SafeLink(string href)
    {
        if (href.Length == 0 || href.Any(char.IsControl) || href.Contains('\\') || href.StartsWith("//", StringComparison.Ordinal)) return false;
        if (href.StartsWith('#')) return true;
        if (href.StartsWith('/')) return true;
        if (Uri.TryCreate(href, UriKind.Absolute, out var uri)) return uri.Scheme is "http" or "https" or "mailto";
        return !href.Contains(':') && Uri.TryCreate(href, UriKind.Relative, out _);
    }
    private static bool Enabled(XElement e) => (string?)e.Attribute(W + "val") is not ("0" or "false" or "off");
    private static int Int(string? s, int fallback) => int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : fallback;
    private static string PlainText(XElement p) => string.Concat(p.Descendants(W + "t").Where(t => !t.Ancestors().Any(a => a.Name == W + "del" || a.Name == W + "moveFrom")).Select(t => t.Value));
    private void Warn(string code, string message, XElement? element = null) =>
        diagnostics.Add(new(code, DiagnosticSeverity.Warning, message, mainPart, element is null ? null : "/" + string.Join("/", element.AncestorsAndSelf().Reverse().Select(e => e.Name.LocalName + "[" + siblingIndexes.GetValueOrDefault(e, 1) + "]"))));

    internal static void WriteHtml(StringBuilder output, XNode node)
    {
        if (node is XText text) { output.Append(HtmlEncoder.Default.Encode(text.Value)); return; }
        if (node is not XElement e) return;
        output.Append('<').Append(e.Name.LocalName);
        foreach (var attribute in e.Attributes()) output.Append(' ').Append(attribute.Name.LocalName).Append("=\"").Append(HtmlEncoder.Default.Encode(attribute.Value)).Append('"');
        output.Append('>');
        if (e.Name.LocalName is "br" or "img") return;
        foreach (var child in e.Nodes()) WriteHtml(output, child);
        output.Append("</").Append(e.Name.LocalName).Append('>');
    }
}

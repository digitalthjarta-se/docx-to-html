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
    private readonly Dictionary<string, byte[]> parts;
    private readonly ConversionOptions options;
    private readonly CancellationToken token;
    private readonly List<ConversionDiagnostic> diagnostics = [];
    private readonly SortedDictionary<string, ConversionAsset> assets = new(StringComparer.Ordinal);
    private readonly Dictionary<string, XElement> styles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, XElement> relationships = new(StringComparer.Ordinal);
    private readonly HashSet<string> bookmarks = new(StringComparer.Ordinal);
    private XElement? numbering;
    private int? lastHeading;
    private int h1Count;

    public Renderer(Dictionary<string, byte[]> parts, ConversionOptions options, CancellationToken token)
    {
        this.parts = parts;
        this.options = options;
        this.token = token;
        var styleRoot = PartXml("word/styles.xml");
        if (styleRoot is not null)
            foreach (var style in styleRoot.Elements(W + "style"))
                if ((string?)style.Attribute(W + "styleId") is { } id) styles.TryAdd(id, style);
        numbering = PartXml("word/numbering.xml");
        var relRoot = PartXml("word/_rels/document.xml.rels");
        if (relRoot is not null)
            foreach (var rel in relRoot.Elements(Rel + "Relationship"))
                if ((string?)rel.Attribute("Id") is { } id) relationships.TryAdd(id, rel);
    }

    private XElement? PartXml(string name) => parts.TryGetValue(name, out var bytes)
        ? Parse(Encoding.UTF8.GetString(bytes), options).Root : null;

    public ConversionResult Convert(XElement root)
    {
        var body = root.Name == W + "document" ? root.Element(W + "body") ?? throw new InvalidDataException("Document has no body.") : root;
        var blocks = body.Name == W + "body" ? body.Elements().Where(e => e.Name != W + "sectPr").ToList() : [body];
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
        else RenderBlocks(output, blocks);

        foreach (var omitted in root.Descendants().Where(e => e.Name == W + "footnoteReference" || e.Name == W + "endnoteReference" ||
            e.Name == W + "altChunk" || e.Name == W + "object" || e.Name == W + "txbxContent" ||
            e.Name.NamespaceName == "http://schemas.openxmlformats.org/officeDocument/2006/math"))
            Warn("CONTENT_OMITTED", $"Unsupported {omitted.Name.LocalName} content omitted.", omitted);
        foreach (var field in root.Descendants(W + "instrText"))
            Warn("FIELD_RESULT_ONLY", "Field instructions were not evaluated; displayed results were retained.", field);
        if (parts.Keys.Any(k => k.StartsWith("word/header", StringComparison.OrdinalIgnoreCase) || k.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase)))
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
        var levels = new List<(int Level, string Key, XElement List, XElement Item)>();
        var inferred = FindTypedLists(blocks);
        var inferredHeadings = FindHeadings(blocks);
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
                    var (level, key, tag, start, strip) = list.Value;
                    while (levels.Count > 0 && (levels[^1].Level > level || (levels[^1].Level == level && levels[^1].Key != key)))
                        levels.RemoveAt(levels.Count - 1);
                    if (levels.Count == 0 || levels[^1].Level < level)
                    {
                        var element = new XElement(tag);
                        if (tag == "ol" && start != 1) element.SetAttributeValue("start", start);
                        if (levels.Count == 0) parent.Add(element); else levels[^1].Item.Add(element);
                        var item = new XElement("li");
                        element.Add(item);
                        levels.Add((level, key, element, item));
                    }
                    else
                    {
                        var item = new XElement("li");
                        levels[^1].List.Add(item);
                        levels[^1] = (level, key, levels[^1].List, item);
                    }
                    var p = Paragraph(block, false);
                    if (strip > 0) StripPrefix(p, strip);
                    levels[^1].Item.Add(p);
                }
                else
                {
                    levels.Clear();
                    var paragraph = Paragraph(block, true, inferredHeadings.Contains(i));
                    parent.Add(paragraph);
                }
            }
            else if (block.Name == W + "tbl")
            {
                levels.Clear();
                parent.Add(Table(block));
            }
            else if (block.Name == W + "sdt")
            {
                levels.Clear();
                var content = block.Element(W + "sdtContent");
                if (content is not null) RenderBlocks(parent, content.Elements().ToList());
            }
            else if (block.Name != W + "bookmarkStart" && block.Name != W + "bookmarkEnd")
                Warn("BLOCK_OMITTED", $"Unsupported block {block.Name.LocalName} omitted.", block);
        }
    }

    private readonly record struct ListInfo(int Level, string Key, string Tag, int Start, int Strip);

    private ListInfo? ExplicitList(XElement p)
    {
        var numPr = EffectiveProperty(p, "numPr");
        var numId = (string?)numPr?.Element(W + "numId")?.Attribute(W + "val");
        if (numId is null or "0") return null;
        int level = Int((string?)numPr?.Element(W + "ilvl")?.Attribute(W + "val"), 0);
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
        if (format is not ("bullet" or "decimal")) Warn("NUMBERING_FORMAT", $"Numbering format '{format}' may not be faithfully represented.", p);
        int start = Int((string?)over?.Element(W + "startOverride")?.Attribute(W + "val"),
            Int((string?)lvl.Element(W + "start")?.Attribute(W + "val"), 1));
        return new(level, numId + ":" + level, format == "bullet" ? "ul" : "ol", start, 0);
    }

    private Dictionary<int, ListInfo> FindTypedLists(List<XElement> blocks)
    {
        var result = new Dictionary<int, ListInfo>();
        if (!options.InferTypedLists) return result;
        var regex = new Regex(@"^(?<marker>[•●▪◦]|(?<number>[0-9]{1,6})[.)])\s+", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        for (int i = 0; i + 1 < blocks.Count; i++)
        {
            if (blocks[i].Name != W + "p" || EffectiveProperty(blocks[i], "numPr") is not null) continue;
            var first = regex.Match(PlainText(blocks[i]));
            if (!first.Success) continue;
            bool ordered = first.Groups["number"].Success;
            string markerSuffix = ordered ? first.Groups["marker"].Value[^1..] : first.Groups["marker"].Value;
            string? indent = (string?)EffectiveProperty(blocks[i], "ind")?.Attribute(W + "left");
            int previous = ordered ? int.Parse(first.Groups["number"].Value, CultureInfo.InvariantCulture) : 0;
            var entries = new List<(int Index, Match Match)> { (i, first) };
            int j = i + 1;
            for (; j < blocks.Count && blocks[j].Name == W + "p" && EffectiveProperty(blocks[j], "numPr") is null; j++)
            {
                var m = regex.Match(PlainText(blocks[j]));
                if (!m.Success || m.Groups["number"].Success != ordered) break;
                if ((string?)EffectiveProperty(blocks[j], "ind")?.Attribute(W + "left") != indent) break;
                if (ordered && (!int.TryParse(m.Groups["number"].Value, out var current) || current != previous + 1)) break;
                if ((ordered ? m.Groups["marker"].Value[^1..] : m.Groups["marker"].Value) != markerSuffix) break;
                previous++;
                entries.Add((j, m));
            }
            if (entries.Count < 2) continue;
            var start = ordered ? int.Parse(first.Groups["number"].Value, CultureInfo.InvariantCulture) : 1;
            foreach (var (index, match) in entries) result[index] = new(0, "typed:" + i, ordered ? "ol" : "ul", start, match.Length);
            Warn("LIST_INFERRED", "A consecutive sequence of compatible typed markers was interpreted as a list.", blocks[i]);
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

    private HashSet<int> FindHeadings(List<XElement> blocks)
    {
        var result = new HashSet<int>();
        if (!options.InferHeadings || blocks.Count < 3) return result;
        var sizes = blocks.Where(b => b.Name == W + "p").Select(b => RunProperty(b.Elements(W + "r").FirstOrDefault(), b, "sz"))
            .Select(e => Int((string?)e?.Attribute(W + "val"), 0)).Where(n => n > 0).Order().ToArray();
        if (sizes.Length < 3) return result;
        int median = sizes[sizes.Length / 2];
        for (int i = 1; i < blocks.Count - 1; i++)
        {
            var p = blocks[i];
            if (p.Name != W + "p" || blocks[i - 1].Name != W + "p" || blocks[i + 1].Name != W + "p" ||
                HeadingLevel(p) is not null || EffectiveProperty(p, "numPr") is not null) continue;
            var text = PlainText(p).Trim();
            var run = p.Elements(W + "r").FirstOrDefault();
            int size = Int((string?)RunProperty(run, p, "sz")?.Attribute(W + "val"), 0);
            var bold = RunProperty(run, p, "b");
            if (text.Length is > 0 and <= 80 && size >= median * 1.25 && bold is not null && Enabled(bold))
            {
                result.Add(i);
                Warn("HEADING_INFERRED", "Short bold text with a larger font than surrounding body text was interpreted as a level-two heading.", p);
            }
        }
        return result;
    }

    private XElement Paragraph(XElement p, bool headingAllowed, bool inferredHeading = false)
    {
        int? level = headingAllowed ? HeadingLevel(p) ?? (inferredHeading ? 2 : null) : null;
        XElement element;
        if (level is >= 1 and <= 6) element = new XElement("h" + level);
        else if (level > 6) element = new XElement("div", new XAttribute("role", "heading"), new XAttribute("aria-level", level.Value), new XAttribute("data-docx-outline-level", level.Value));
        else element = new XElement("p");
        if (level is not null)
        {
            if (lastHeading is not null && level > lastHeading + 1) Warn("HEADING_GAP", "Heading level skips a rank.", p);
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
        return element;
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
        string? id = (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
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
        string? id = (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (id is not null && styles.TryGetValue(id, out var style))
        {
            if (!seen.Add(id)) { Warn("STYLE_CYCLE", "Style inheritance cycle detected.", p); break; }
            var property = style.Element(W + "pPr")?.Element(W + name);
            if (property is not null) return property;
            id = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
        }
        return null;
    }

    private XElement? RunProperty(XElement? run, XElement paragraph, string name)
    {
        var props = run?.Element(W + "rPr");
        var direct = props?.Element(W + name);
        if (direct is not null) return direct;
        foreach (var styleId in new[] { (string?)props?.Element(W + "rStyle")?.Attribute(W + "val"), (string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") })
        {
            var id = styleId;
            var seen = new HashSet<string>(StringComparer.Ordinal);
            while (id is not null && styles.TryGetValue(id, out var style) && seen.Add(id))
            {
                var property = style.Element(W + "rPr")?.Element(W + name);
                if (property is not null) return property;
                id = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
            }
        }
        return null;
    }

    private void Inline(XElement parent, XElement node, XElement paragraph)
    {
        token.ThrowIfCancellationRequested();
        var name = node.Name;
        if (name == W + "del" || name == W + "moveFrom" || name == W + "commentRangeStart" || name == W + "commentRangeEnd" || name == W + "commentReference" || name == W + "instrText" || name == W + "delText" || name == W + "lastRenderedPageBreak") return;
        if (name == W + "t") { parent.Add(new XText(node.Value)); return; }
        if (name == W + "tab") { parent.Add(new XText("\t")); return; }
        if (name == W + "br" || name == W + "cr")
        {
            parent.Add((string?)node.Attribute(W + "type") == "page"
                ? new XElement("span", new XAttribute("data-docx-break", "page"), new XAttribute("aria-hidden", "true"))
                : new XElement("br"));
            return;
        }
        if (name == W + "bookmarkStart")
        {
            var id = (string?)node.Attribute(W + "name");
            if (!string.IsNullOrEmpty(id) && !id.StartsWith('_') && bookmarks.Add(id)) parent.Add(new XElement("span", new XAttribute("id", id)));
            return;
        }
        if (name == W + "hyperlink")
        {
            var anchor = (string?)node.Attribute(W + "anchor");
            var relId = (string?)node.Attribute(R + "id");
            string? href = anchor is not null ? "#" + anchor : relId is not null && relationships.TryGetValue(relId, out var rel) ? (string?)rel.Attribute("Target") : null;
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
            var match = Regex.Match(instruction, "^\\s*HYPERLINK\\s+\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
            if (match.Success && SafeLink(match.Groups[1].Value))
            {
                var link = new XElement("a", new XAttribute("href", match.Groups[1].Value));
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
            XElement container = parent;
            var attrs = new List<XAttribute>();
            foreach (var (property, attr) in new[] { ("sz", "size"), ("color", "color"), ("highlight", "highlight"), ("u", "underline") })
                if ((string?)RunProperty(node, paragraph, property)?.Attribute(W + "val") is { } value) attrs.Add(new XAttribute("data-docx-" + attr, value));
            if ((string?)RunProperty(node, paragraph, "rFonts")?.Attribute(W + "ascii") is { } font) attrs.Add(new XAttribute("data-docx-font", font));
            if ((string?)RunProperty(node, paragraph, "lang")?.Attribute(W + "val") is { } lang) attrs.Add(new XAttribute("lang", lang));
            if (RunProperty(node, paragraph, "rtl") is { } rtl && Enabled(rtl)) attrs.Add(new XAttribute("dir", "rtl"));
            bool bold = RunProperty(node, paragraph, "b") is { } b && Enabled(b);
            bool italic = RunProperty(node, paragraph, "i") is { } it && Enabled(it);
            if (!options.SemanticBoldItalic && bold) attrs.Add(new XAttribute("data-docx-bold", "true"));
            if (!options.SemanticBoldItalic && italic) attrs.Add(new XAttribute("data-docx-italic", "true"));
            if (attrs.Count > 0) { var span = new XElement("span", attrs); container.Add(span); container = span; }
            if (options.SemanticBoldItalic && bold) { var strong = new XElement("strong"); container.Add(strong); container = strong; }
            if (options.SemanticBoldItalic && italic) { var em = new XElement("em"); container.Add(em); container = em; }
            var vert = (string?)RunProperty(node, paragraph, "vertAlign")?.Attribute(W + "val");
            if (vert is "superscript" or "subscript") { var sup = new XElement(vert == "superscript" ? "sup" : "sub"); container.Add(sup); container = sup; }
            foreach (var child in node.Elements().Where(e => e.Name != W + "rPr")) Inline(container, child, paragraph);
            return;
        }
        if (name == W + "ins" || name == W + "moveTo" || name == W + "smartTag" || name == W + "sdt" || name == W + "sdtContent")
            foreach (var child in node.Elements()) Inline(parent, child, paragraph);
    }

    private void Image(XElement parent, XElement drawing)
    {
        var blip = drawing.Descendants(A + "blip").FirstOrDefault();
        string? relId = (string?)blip?.Attribute(R + "embed");
        if (relId is null || !relationships.TryGetValue(relId, out var rel) || (string?)rel.Attribute("TargetMode") == "External")
        { Warn("IMAGE_MISSING", "External or unresolved image omitted.", drawing); return; }
        var target = (string?)rel.Attribute("Target");
        string path;
        try { path = NormalizePart("word/" + target); }
        catch (InvalidDataException) { Warn("IMAGE_MISSING", "Invalid image path omitted.", drawing); return; }
        if (!parts.TryGetValue(path, out var bytes) || bytes.LongLength > options.MaxAssetBytes)
        { Warn("IMAGE_MISSING", "Image is missing or exceeds the asset limit.", drawing); return; }
        var (media, ext) = ImageType(bytes);
        if (media is null) { Warn("IMAGE_UNSUPPORTED", "Unsupported or unsafe image omitted.", drawing); return; }
        string filename = "assets/" + System.Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() + ext;
        assets.TryAdd(filename, new ConversionAsset(filename, media, bytes));
        var image = new XElement("img", new XAttribute("src", filename));
        var docPr = drawing.Descendants(WP + "docPr").FirstOrDefault();
        var description = (string?)docPr?.Attribute("descr");
        if (!string.IsNullOrWhiteSpace(description)) image.SetAttributeValue("alt", description);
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
        var rows = table.Elements(W + "tr").ToList();
        var thead = new XElement("thead");
        var tbody = new XElement("tbody");
        var tfoot = new XElement("tfoot");
        bool inferredHeader = rows.Count >= 2 && Cells(rows[0]).Count >= 2 &&
            Cells(rows[0]).All(BoldCell) && rows.Skip(1).SelectMany(Cells).Any(c => !BoldCell(c)) &&
            Cells(rows[0]).All(c => PlainText(c).Trim().Length is > 0 and <= 80);
        if (inferredHeader && rows[0].Element(W + "trPr")?.Element(W + "tblHeader") is null)
            Warn("TABLE_HEADER_INFERRED", "A uniformly bold, short first row distinct from data rows was treated as column headers.", rows[0]);
        bool footer = rows.Count >= 3 && Cells(rows[^1]).Any(c => Regex.IsMatch(PlainText(c).Trim(), @"^(total|sum|subtotal)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) &&
            Cells(rows[^1]).Any(BoldCell) && rows.Skip(1).SkipLast(1).SelectMany(Cells).Any(c => !BoldCell(c));
        if (footer) Warn("TABLE_FOOTER_INFERRED", "A visually distinct total row was treated as a footer.", rows[^1]);
        bool rowHeaders = rows.Count >= 2 && rows.All(r => Cells(r).Count >= 2) &&
            rows.Skip(inferredHeader ? 1 : 0).All(r => BoldCell(Cells(r)[0])) &&
            rows.Skip(inferredHeader ? 1 : 0).SelectMany(r => Cells(r).Skip(1)).Any(c => !BoldCell(c));
        if (rowHeaders) Warn("TABLE_ROW_HEADER_INFERRED", "Bold first-column cells distinct from data cells were treated as row headers.", table);
        bool inHeader = true;
        var vertical = new Dictionary<int, XElement>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = rows[rowIndex];
            bool header = inHeader && ((row.Element(W + "trPr")?.Element(W + "tblHeader") is { } h && Enabled(h)) || (rowIndex == 0 && inferredHeader));
            if (!header) inHeader = false;
            var tr = new XElement("tr");
            int col = 0;
            foreach (var cell in row.Elements(W + "tc"))
            {
                int span = Math.Max(1, Int((string?)cell.Element(W + "tcPr")?.Element(W + "gridSpan")?.Attribute(W + "val"), 1));
                var merge = cell.Element(W + "tcPr")?.Element(W + "vMerge");
                string? mergeValue = (string?)merge?.Attribute(W + "val");
                if (merge is not null && mergeValue != "restart" && vertical.TryGetValue(col, out var above))
                {
                    above.SetAttributeValue("rowspan", Int((string?)above.Attribute("rowspan"), 1) + 1);
                    if (!string.IsNullOrWhiteSpace(PlainText(cell)))
                    {
                        Warn("TABLE_MERGE_CONTENT", "Content in a continuation cell was preserved in the merged cell.", cell);
                        RenderBlocks(above, cell.Elements().Where(e => e.Name != W + "tcPr").ToList());
                    }
                    col += span;
                    continue;
                }
                if (merge is not null && mergeValue != "restart") Warn("TABLE_MERGE_INVALID", "Vertical merge has no matching preceding cell.", cell);
                var rowHeader = !header && rowHeaders && col == 0;
                var td = new XElement(header || rowHeader ? "th" : "td");
                if (header || rowHeader) td.SetAttributeValue("scope", header ? "col" : "row");
                if (span > 1) td.SetAttributeValue("colspan", span);
                if (merge is not null) vertical[col] = td; else vertical.Remove(col);
                RenderBlocks(td, cell.Elements().Where(e => e.Name != W + "tcPr").ToList());
                tr.Add(td);
                col += span;
            }
            (header ? thead : footer && rowIndex == rows.Count - 1 ? tfoot : tbody).Add(tr);
        }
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
        if (href.StartsWith('#')) return true;
        return Uri.TryCreate(href, UriKind.Absolute, out var uri) && uri.Scheme is "http" or "https" or "mailto";
    }
    private static bool Enabled(XElement e) => (string?)e.Attribute(W + "val") is not ("0" or "false" or "off");
    private static int Int(string? s, int fallback) => int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : fallback;
    private static string PlainText(XElement p) => string.Concat(p.Descendants(W + "t").Where(t => !t.Ancestors().Any(a => a.Name == W + "del" || a.Name == W + "moveFrom")).Select(t => t.Value));
    private void Warn(string code, string message, XElement? element = null) =>
        diagnostics.Add(new(code, DiagnosticSeverity.Warning, message, "word/document.xml", element is null ? null : "/" + string.Join("/", element.AncestorsAndSelf().Reverse().Select(e => e.Name.LocalName + "[" + (e.ElementsBeforeSelf(e.Name).Count() + 1) + "]"))));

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

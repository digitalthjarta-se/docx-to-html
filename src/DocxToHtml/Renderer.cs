using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

/// <summary>
/// Converts a WordprocessingML tree to semantic HTML. The class is split by concern into
/// partial files: blocks, lists, headings, styles, inline content, theme, images and tables.
/// </summary>
internal sealed partial class Renderer
{
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Office = "urn:schemas-microsoft-com:office:office";
    private const string MathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    private static readonly XNamespace Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace Diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

    private static readonly HashSet<XName> HiddenBookmarkContainers = [W + "del", W + "moveFrom", W + "txbxContent"];
    private static readonly HashSet<XName> OmittedElements =
        [W + "altChunk", W + "object", W + "pict", W + "txbxContent", Chart + "chart", Diagram + "relIds"];
    private static readonly HashSet<XName> HeaderFooterReferences = [W + "headerReference", W + "footerReference"];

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
    private Dictionary<string, XElement> relationships;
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
        relationships = LoadRelationships(mainPart);
        LoadStyles(RelatedXml("styles", folder + "styles.xml"));
        LoadStyleClasses();
        numbering = RelatedXml("numbering", folder + "numbering.xml");
        theme = RelatedXml("theme", folder + "theme/theme1.xml");
        LoadNotes(folder);
    }

    private Dictionary<string, XElement> LoadRelationships(string part)
    {
        var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
        var slash = part.LastIndexOf('/');
        var root = PartXml(part[..(slash + 1)] + "_rels/" + part[(slash + 1)..] + ".rels");
        if (root is null) return result;
        foreach (var relationship in root.Elements(Rel + "Relationship"))
            if ((string?)relationship.Attribute("Id") is { } id) result.TryAdd(id, relationship);
        return result;
    }

    private void LoadStyles(XElement? styleRoot)
    {
        if (styleRoot is null) return;
        var defaults = styleRoot.Element(W + "docDefaults");
        defaultParagraphProperties = defaults?.Element(W + "pPrDefault")?.Element(W + "pPr");
        defaultRunProperties = defaults?.Element(W + "rPrDefault")?.Element(W + "rPr");
        foreach (var style in styleRoot.Elements(W + "style")) RegisterStyle(style);
    }

    private void RegisterStyle(XElement style)
    {
        if ((string?)style.Attribute(W + "styleId") is not { } id) return;
        styles.TryAdd(id, style);
        if (IsDefaultParagraphStyle(style)) defaultParagraphStyle ??= id;
    }

    private static bool IsDefaultParagraphStyle(XElement style) =>
        (string?)style.Attribute(W + "type") == "paragraph" && (string?)style.Attribute(W + "default") is "1" or "true";

    private XElement? PartXml(string name) => parts.TryGetValue(name, out var bytes)
        ? Parse(bytes, options).Root : null;

    private XElement? RelatedXml(string kind, string fallback) =>
        RelatedPartName(kind, fallback) is { } name ? PartXml(name) : null;

    private string? RelatedPartName(string kind, string fallback)
    {
        var relationship = relationships.Values.FirstOrDefault(e => HasRelationshipType(e, kind));
        if (relationship is null) return fallback;
        if (IsExternal(relationship))
        {
            Warn("RELATIONSHIP_UNSUPPORTED", $"External {kind} part was ignored.");
            return null;
        }
        try { return ResolvePart(mainPart, (string?)relationship.Attribute("Target") ?? ""); }
        catch (InvalidDataException)
        {
            Warn("RELATIONSHIP_UNSUPPORTED", $"Invalid {kind} relationship was ignored.");
            return null;
        }
    }

    private bool TryResolvePart(string? target, out string path)
    {
        try
        {
            path = ResolvePart(mainPart, target ?? "");
            return true;
        }
        catch (InvalidDataException)
        {
            path = "";
            return false;
        }
    }

    public ConversionResult Convert(XElement root)
    {
        IndexSiblings(root);
        AssignBookmarkIds([root, .. noteParts.Select(n => n.Root)]);
        var body = DocumentBody(root);
        var blocks = BodyBlocks(body);
        bodyBlocks = blocks.ToHashSet();
        bodyHeadingRanks = FindHeadings(blocks).ToDictionary(pair => blocks[pair.Key], pair => pair.Value);
        var output = RenderBody(body, blocks);
        RenderNotes(output);
        RemoveEmptyElements(output);
        ValidateTableMappings();
        ReportUnmatchedStyleClasses();
        ReportOmittedContent(root);
        if (HasHeadersOrFooters(root)) Warn("HEADER_FOOTER_OMITTED", "Headers and footers are not converted.");
        return new ConversionResult(HtmlWriter.Write(output.Nodes()), output, assets.Values, diagnostics);
    }

    private void IndexSiblings(XElement root)
    {
        siblingIndexes[root] = 1;
        foreach (var parent in root.DescendantsAndSelf()) IndexChildren(parent);
    }

    private void IndexChildren(XElement parent)
    {
        var counts = new Dictionary<XName, int>();
        foreach (var child in parent.Elements())
        {
            int index = counts.GetValueOrDefault(child.Name) + 1;
            counts[child.Name] = index;
            siblingIndexes[child] = index;
        }
    }

    private void AssignBookmarkIds(IReadOnlyList<XElement> roots)
    {
        var referenced = ReferencedBookmarkText(roots);
        var names = roots.SelectMany(VisibleBookmarkNames).Distinct(StringComparer.Ordinal)
            .Where(name => !IsHiddenBookmark(name) || referenced.Contains(name, StringComparison.Ordinal)).ToList();
        foreach (var name in names.Where(IsPlainIdentifier))
        {
            bookmarkIds[name] = name;
            reservedIds.Add(name);
        }
        foreach (var name in names.Where(name => !bookmarkIds.ContainsKey(name)))
            bookmarkIds[name] = ReserveId("docx-b-" + ShortHash(name));
    }

    private static List<string> VisibleBookmarkNames(XElement root) => root.DescendantsAndSelf(W + "bookmarkStart")
        .Where(e => !e.Ancestors().Any(a => HiddenBookmarkContainers.Contains(a.Name)))
        .Select(e => (string?)e.Attribute(W + "name"))
        .Where(name => !string.IsNullOrEmpty(name)).Cast<string>()
        .Distinct(StringComparer.Ordinal).ToList();

    /// <summary>Word hides bookmarks whose names start with an underscore (_Hlk, _GoBack, _Toc, _Ref).</summary>
    private static bool IsHiddenBookmark(string name) => name.StartsWith('_');

    /// <summary>Hyperlink anchors and field instructions that may refer to a bookmark by name.</summary>
    private static string ReferencedBookmarkText(IEnumerable<XElement> roots) => string.Join("\n", roots.SelectMany(root =>
        root.DescendantsAndSelf().SelectMany(e => e.Name == W + "instrText" ? [e.Value] :
            new[] { (string?)e.Attribute(W + "anchor"), (string?)e.Attribute(W + "instr") }.OfType<string>())));

    private static bool IsPlainIdentifier(string name) => !name.Any(c => char.IsWhiteSpace(c) || char.IsControl(c));

    private static string ShortHash(string name) =>
        System.Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(name))).ToLowerInvariant()[..16];

    private string ReserveId(string id)
    {
        while (!reservedIds.Add(id)) id += "-x";
        return id;
    }

    private static XElement DocumentBody(XElement root)
    {
        if (root.Name != W + "document") return root;
        return root.Element(W + "body") ?? throw new InvalidDataException("Document has no body.");
    }

    private static List<XElement> BodyBlocks(XElement body) =>
        body.Name == W + "body" ? body.Elements().Where(e => e.Name != W + "sectPr").ToList() : [body];

    private static XElement? SectionBreak(XElement block) => block.Element(W + "pPr")?.Element(W + "sectPr");

    private XElement RenderBody(XElement body, List<XElement> blocks)
    {
        var output = new XElement("root");
        var finalSection = body.Element(W + "sectPr");
        if (blocks.Any(b => b.Name == W + "p" && SectionBreak(b) is not null)) RenderSections(output, blocks, finalSection);
        else if (finalSection?.Element(W + "type") is not null) output.Add(Section(blocks, finalSection, 1));
        else RenderBlocks(output, blocks);
        return output;
    }

    private void RenderSections(XElement output, List<XElement> blocks, XElement? finalSection)
    {
        var group = new List<XElement>();
        var sectionNumber = 1;
        foreach (var block in blocks)
        {
            group.Add(block);
            if (SectionBreak(block) is not { } properties) continue;
            output.Add(Section(group, properties, sectionNumber++));
            group.Clear();
        }
        if (group.Count > 0) output.Add(Section(group, finalSection, sectionNumber));
    }

    private XElement Section(List<XElement> blocks, XElement? properties, int number)
    {
        var section = new XElement("section", new XAttribute("data-docx-section", number));
        var kind = Val(properties?.Element(W + "type"));
        if (!string.IsNullOrEmpty(kind)) section.SetAttributeValue("data-docx-section-break", kind);
        RenderBlocks(section, blocks);
        return section;
    }

    private void ValidateTableMappings()
    {
        if (options.TableMappings?.Any(IsInvalidTableMapping) == true)
            throw new ArgumentException("A table mapping refers to a nonexistent table or has no value.", nameof(options));
    }

    private bool IsInvalidTableMapping(KeyValuePair<int, TableMapping> entry) =>
        entry.Key < 1 || entry.Key > tableCount || entry.Value is null;

    private void ReportOmittedContent(XElement root)
    {
        foreach (var omitted in root.Descendants().Where(IsOmittedContent))
            Warn("CONTENT_OMITTED", $"Unsupported {omitted.Name.LocalName} content omitted.", omitted);
    }

    private static bool IsOmittedContent(XElement element) => OmittedElements.Contains(element.Name) || IsTopLevelMath(element);

    private static bool IsTopLevelMath(XElement element) =>
        element.Name.NamespaceName == MathNamespace && !element.Ancestors().Any(a => a.Name.NamespaceName == MathNamespace);

    private bool HasHeadersOrFooters(XElement root) =>
        root.Descendants().Any(e => HeaderFooterReferences.Contains(e.Name)) ||
        relationships.Values.Any(e => HasRelationshipType(e, "header") || HasRelationshipType(e, "footer")) ||
        parts.Keys.Any(IsHeaderOrFooterPart);

    private static bool IsHeaderOrFooterPart(string name) =>
        name.StartsWith("word/header", StringComparison.OrdinalIgnoreCase) || name.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase);

    private void ChargeWork(long amount)
    {
        inferenceWork += amount;
        if (inferenceWork > options.MaxInferenceWork) throw new InvalidDataException("Inference work limit exceeded.");
    }

    private void Info(string code, string message) =>
        diagnostics.Add(new(code, DiagnosticSeverity.Info, message, mainPart));

    private void Warn(string code, string message, XElement? element = null) =>
        diagnostics.Add(new(code, DiagnosticSeverity.Warning, message, mainPart, element is null ? null : ElementPath(element)));

    private string ElementPath(XElement element) => "/" + string.Join("/", element.AncestorsAndSelf().Reverse()
        .Select(e => e.Name.LocalName + "[" + siblingIndexes.GetValueOrDefault(e, 1) + "]"));
}

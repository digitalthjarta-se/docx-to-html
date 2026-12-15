using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    /// <summary>The property layers that can contribute a run property, from most to least specific.</summary>
    private sealed record RunLayers(XElement? Direct, List<XElement> Character, List<XElement> ParagraphStyles, List<XElement> Table)
    {
        /// <summary>Style layers ordered from least to most specific: paragraph styles, then character styles.</summary>
        public IEnumerable<XElement> StylesInApplicationOrder =>
            Enumerable.Reverse(ParagraphStyles).Concat(Enumerable.Reverse(Character));
    }

    private static XElement? FirstProperty(IEnumerable<XElement?> groups, string name) =>
        groups.Select(group => group?.Element(W + name)).FirstOrDefault(property => property is not null);

    private XElement? EffectiveProperty(XElement p, string name) =>
        p.Element(W + "pPr")?.Element(W + name)
        ?? FirstProperty(StyleChain(ParagraphStyleId(p), p).Select(style => style.Element(W + "pPr")), name)
        ?? FirstProperty(TableStyleProperties(p, "pPr"), name)
        ?? defaultParagraphProperties?.Element(W + name);

    private XElement? NumberingProperty(XElement p, string name) =>
        p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + name)
        ?? FirstProperty(StyleChain(ParagraphStyleId(p), p).Select(style => style.Element(W + "pPr")?.Element(W + "numPr")), name)
        ?? defaultParagraphProperties?.Element(W + "numPr")?.Element(W + name);

    private string? ParagraphIndent(XElement p) =>
        IndentValue(p.Element(W + "pPr"))
        ?? StyleChain(ParagraphStyleId(p), p).Select(style => IndentValue(style.Element(W + "pPr"))).FirstOrDefault(value => value is not null)
        ?? IndentValue(defaultParagraphProperties);

    private static string? IndentValue(XElement? properties)
    {
        var indent = properties?.Element(W + "ind");
        return (string?)indent?.Attribute(W + "start") ?? (string?)indent?.Attribute(W + "left");
    }

    private string? ParagraphStyleId(XElement p) => Val(p.Element(W + "pPr")?.Element(W + "pStyle")) ?? defaultParagraphStyle;

    private List<XElement> StyleChain(string? id, XElement location)
    {
        if (id is null) return [];
        if (styleChains.TryGetValue(id, out var cached)) return cached;
        var chain = BuildStyleChain(id, location);
        styleChains[id] = chain;
        return chain;
    }

    private List<XElement> BuildStyleChain(string id, XElement location)
    {
        var chain = new List<XElement>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? current = id;
        while (current is not null && styles.TryGetValue(current, out var style))
        {
            ChargeWork(1);
            if (!seen.Add(current))
            {
                if (reportedStyleCycles.Add(current)) Warn("STYLE_CYCLE", "Style inheritance cycle detected.", location);
                return chain;
            }
            chain.Add(style);
            current = Val(style.Element(W + "basedOn"));
        }
        if (current is not null && chain.Count > 0) Warn("STYLE_MISSING", "Referenced base style is missing.", location);
        return chain;
    }

    private InlineSemanticStyle InlineStyleSemantic(XElement run, XElement paragraph)
    {
        var mappings = options.InlineStyleMappings;
        var id = Val(run.Element(W + "rPr")?.Element(W + "rStyle"));
        if (mappings is null || id is null) return InlineSemanticStyle.None;
        if (mappings.TryGetValue(id, out var direct)) return direct;
        foreach (var style in StyleChain(id, paragraph))
            if ((string?)style.Attribute(W + "styleId") is { } styleId && mappings.TryGetValue(styleId, out var inherited))
                return inherited;
        return InlineSemanticStyle.None;
    }

    private XElement? RunProperty(XElement? run, XElement paragraph, string name)
    {
        var properties = run?.Element(W + "rPr");
        var layers = new RunLayers(
            properties,
            StyleChain(Val(properties?.Element(W + "rStyle")), paragraph),
            StyleChain(ParagraphStyleId(paragraph), paragraph),
            TableStyleProperties(paragraph, "rPr"));
        if (name is "rFonts" or "lang") return MergedRunProperty(layers, name);
        if (properties?.Element(W + name) is { } direct) return direct;
        if (name is "b" or "i") return ToggledRunProperty(layers, name);
        return FirstProperty(layers.Character.Concat(layers.ParagraphStyles).Select(style => style.Element(W + "rPr")), name)
            ?? FirstProperty(layers.Table, name)
            ?? defaultRunProperties?.Element(W + name);
    }

    /// <summary>Attribute-wise merge of all layers, as Word does for fonts and languages.</summary>
    private XElement? MergedRunProperty(RunLayers layers, string name)
    {
        var sources = new[] { defaultRunProperties?.Element(W + name) }
            .Concat(Enumerable.Reverse(layers.Table).Select(properties => properties.Element(W + name)))
            .Concat(layers.StylesInApplicationOrder.Select(style => style.Element(W + "rPr")?.Element(W + name)))
            .Append(layers.Direct?.Element(W + name))
            .OfType<XElement>().ToList();
        if (sources.Count == 0) return null;
        var combined = new XElement(W + name);
        foreach (var layer in sources) MergeLayer(combined, layer, name);
        return combined;
    }

    private static void MergeLayer(XElement combined, XElement layer, string name)
    {
        if (name == "rFonts" && OverridesThemeFont(layer)) combined.SetAttributeValue(W + "asciiTheme", null);
        foreach (var attribute in layer.Attributes().Where(a => !a.IsNamespaceDeclaration))
            combined.SetAttributeValue(attribute.Name, attribute.Value);
    }

    private static bool OverridesThemeFont(XElement layer) =>
        layer.Attribute(W + "ascii") is not null && layer.Attribute(W + "asciiTheme") is null;

    /// <summary>Toggle properties (bold, italic) flip for every enabled style layer.</summary>
    private XElement? ToggledRunProperty(RunLayers layers, string name)
    {
        var defaultValue = defaultRunProperties?.Element(W + name);
        var toggles = Enumerable.Reverse(layers.Table).Select(properties => properties.Element(W + name))
            .Concat(layers.StylesInApplicationOrder.Select(style => style.Element(W + "rPr")?.Element(W + name)))
            .OfType<XElement>().ToList();
        if (defaultValue is null && toggles.Count == 0) return null;
        bool value = IsOn(defaultValue) ^ (toggles.Count(Enabled) % 2 == 1);
        return new XElement(W + name, new XAttribute(W + "val", value ? "1" : "0"));
    }

    private List<XElement> TableStyleProperties(XElement paragraph, string group)
    {
        var cell = paragraph.Ancestors(W + "tc").FirstOrDefault();
        if (cell is null) return [];
        if (tablePropertyCache.TryGetValue((cell, group), out var cached)) return cached;
        var result = CollectTableStyleProperties(cell, paragraph, group);
        tablePropertyCache[(cell, group)] = result;
        return result;
    }

    private List<XElement> CollectTableStyleProperties(XElement cell, XElement paragraph, string group)
    {
        var result = new List<XElement>();
        var row = cell.Parent;
        var table = row?.Parent;
        if (row?.Name != W + "tr" || table?.Name != W + "tbl") return result;
        var tableProperties = table!.Element(W + "tblPr");
        var look = new TableLook(tableProperties?.Element(W + "tblLook"));
        foreach (var style in StyleChain(Val(tableProperties?.Element(W + "tblStyle")), paragraph))
        {
            result.AddRange(style.Elements(W + "tblStylePr")
                .Where(conditional => look.Applies((string?)conditional.Attribute(W + "type"), row!, cell))
                .Select(conditional => conditional.Element(W + group)).OfType<XElement>());
            if (style.Element(W + group) is { } baseProperties) result.Add(baseProperties);
        }
        return result;
    }
}

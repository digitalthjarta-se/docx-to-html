using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private readonly Dictionary<string, string> styleClasses = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> normalizedStyleClasses = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> matchedStyleClassKeys = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Resolves the caller's style-name map against the document's styles, by display name or style ID.</summary>
    private void LoadStyleClasses()
    {
        if (options.StyleClassMappings is not { Count: > 0 } map) return;
        foreach (var (name, classes) in map) normalizedStyleClasses[StyleClassMap.Normalize(name)] = StyleClassMap.ClassList(classes);
        foreach (var (id, style) in styles)
        {
            var key = StyleClassKey(Val(style.Element(W + "name"))) ?? StyleClassKey(id);
            if (key is not null) styleClasses[id] = normalizedStyleClasses[key];
        }
    }

    private string? StyleClassKey(string? name)
    {
        if (name is null) return null;
        var key = StyleClassMap.Normalize(name);
        if (!normalizedStyleClasses.ContainsKey(key)) return null;
        matchedStyleClassKeys.Add(key);
        return key;
    }

    /// <summary>The mapped class for a style ID; IDs without a style definition are matched directly.</summary>
    private string? StyleClass(string? styleId)
    {
        if (styleId is null || normalizedStyleClasses.Count == 0) return null;
        if (styleClasses.TryGetValue(styleId, out var classes)) return classes;
        if (styles.ContainsKey(styleId)) return null;
        return StyleClassKey(styleId) is { } key ? normalizedStyleClasses[key] : null;
    }

    private void AddStyleClass(XElement element, string? styleId)
    {
        if (StyleClass(styleId) is { } classes) element.SetAttributeValue("class", classes);
    }

    private void ReportUnmatchedStyleClasses()
    {
        foreach (var (name, _) in options.StyleClassMappings ?? new Dictionary<string, string>())
            if (!matchedStyleClassKeys.Contains(StyleClassMap.Normalize(name)))
                Info("STYLE_CLASS_UNMATCHED", $"No style named \"{name}\" was found; its class mapping was not used.");
    }
}

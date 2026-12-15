using System.Text.Json;

namespace DocxToHtml;

/// <summary>
/// Maps Word style names to CSS class names. Keys match a style's display name or style ID,
/// ignoring case and whitespace, so "Heading 1", "heading 1" and "Heading1" are the same key.
/// </summary>
public static class StyleClassMap
{
    /// <summary>Parses a JSON object such as <c>{"Heading 1": "title", "Quote": "pull-quote wide"}</c>.</summary>
    public static IReadOnlyDictionary<string, string> Parse(string json)
    {
        Dictionary<string, string>? map;
        try { map = JsonSerializer.Deserialize<Dictionary<string, string>>(json); }
        catch (JsonException ex) { throw new ArgumentException("Style class map must be a JSON object of strings: " + ex.Message, nameof(json), ex); }
        if (map is null) throw new ArgumentException("Style class map must be a JSON object of strings.", nameof(json));
        Validate(map);
        return map;
    }

    internal static void Validate(IReadOnlyDictionary<string, string> map)
    {
        if (map.Keys.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("Style class mappings must have nonempty style names.");
        if (map.Values.Any(value => !IsValidClassList(value)))
            throw new ArgumentException("Style class mappings must have nonempty class names without control characters, quotes or angle brackets.");
        if (map.Keys.Select(Normalize).Distinct(StringComparer.OrdinalIgnoreCase).Count() != map.Count)
            throw new ArgumentException("Style class mappings contain the same style name twice (case and whitespace are ignored).");
    }

    /// <summary>The comparison form of a style name or ID: whitespace removed; compare ignoring case.</summary>
    internal static string Normalize(string name) => string.Concat(name.Where(c => !char.IsWhiteSpace(c)));

    /// <summary>Collapses whitespace between class names.</summary>
    internal static string ClassList(string value) => string.Join(' ', value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private static bool IsValidClassList(string? value) =>
        !string.IsNullOrWhiteSpace(value) && !value.Any(c => (char.IsControl(c) && !char.IsWhiteSpace(c)) || c is '"' or '\'' or '<' or '>' or '&');
}

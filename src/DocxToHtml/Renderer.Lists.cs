using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly Regex TypedMarker = new(@"^(?<marker>[•●▪◦*-]|(?<number>[0-9]{1,6})[.)])\s+",
        RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    private static readonly Regex DateLike = new(@"^(?:[1-9]|[12][0-9]|3[01])\.\s*(?:(?:0?[1-9]|1[0-2])\.\s*[0-9]{2,4}\b|(?:january|february|march|april|may|june|july|august|september|october|november|december)\b|\p{L}+\s+[0-9]{4}\b)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    private static readonly HashSet<string> SupportedNumberFormats =
        new(StringComparer.Ordinal) { "bullet", "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter" };

    private readonly record struct ListInfo(int Level, string Key, string Tag, int Start, int Strip, int? Indent, string? Type);

    private sealed class TypedListRun(int first, Match match, string? indent)
    {
        public int First { get; } = first;
        public List<Match> Matches { get; } = [match];
        public bool Ordered { get; } = IsOrdered(match);
        public string Suffix { get; } = MarkerSuffix(match);
        public string? Indent { get; } = indent;
        public int FirstNumber { get; } = IsOrdered(match) ? int.Parse(match.Groups["number"].Value, CultureInfo.InvariantCulture) : 0;
        public int NextNumber => FirstNumber + Matches.Count;
    }

    private ListInfo? ExplicitList(XElement p, bool report = true)
    {
        var numId = Val(NumberingProperty(p, "numId"));
        if (numId is null or "0") return null;
        int level = Int(Val(NumberingProperty(p, "ilvl")), 0);
        var (definition, levelOverride) = FindLevelDefinition(numId, level);
        if (definition is null)
        {
            Warn("NUMBERING_MISSING", "Numbering definition is missing; paragraph retained.", p);
            return null;
        }
        string format = Val(definition.Element(W + "numFmt")) ?? "decimal";
        if (report) ReportNumberingFidelity(p, definition, format, level);
        int start = Int(Val(levelOverride?.Element(W + "startOverride")), Int(Val(definition.Element(W + "start")), 1));
        if (definition.Element(W + "lvlRestart") is { } restart)
            listRestartLevels[numId + ":" + level] = Int(Val(restart), level);
        int indent = Int(ParagraphIndent(p), LevelIndent(definition));
        return new(level, numId + ":" + level, format == "bullet" ? "ul" : "ol", start, 0, indent > 0 ? indent : null, HtmlListType(format));
    }

    private (XElement? Level, XElement? Override) FindLevelDefinition(string numId, int level)
    {
        var instance = numbering?.Elements(W + "num").FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId);
        var abstractId = Val(instance?.Element(W + "abstractNumId"));
        var abstractNumbering = numbering?.Elements(W + "abstractNum").FirstOrDefault(n => (string?)n.Attribute(W + "abstractNumId") == abstractId);
        var levelOverride = instance?.Elements(W + "lvlOverride").FirstOrDefault(n => IsLevel(n, level));
        var definition = levelOverride?.Element(W + "lvl") ?? abstractNumbering?.Elements(W + "lvl").FirstOrDefault(n => IsLevel(n, level));
        return (definition, levelOverride);
    }

    private static bool IsLevel(XElement element, int level) => Int((string?)element.Attribute(W + "ilvl"), 0) == level;

    private static int LevelIndent(XElement definition)
    {
        var indent = definition.Element(W + "pPr")?.Element(W + "ind");
        return Int((string?)indent?.Attribute(W + "start") ?? (string?)indent?.Attribute(W + "left"), 0);
    }

    private static string? HtmlListType(string format) => format switch
    {
        "upperRoman" => "I",
        "lowerRoman" => "i",
        "upperLetter" => "A",
        "lowerLetter" => "a",
        _ => null
    };

    private void ReportNumberingFidelity(XElement p, XElement definition, string format, int level)
    {
        if (!SupportedNumberFormats.Contains(format))
            Warn("NUMBERING_FORMAT", $"Numbering format '{format}' may not be faithfully represented.", p);
        var marker = Val(definition.Element(W + "lvlText"));
        if (marker is not null && !IsStandardMarker(format, marker, level))
            Warn("NUMBERING_PATTERN", "The Word list marker pattern cannot be represented exactly without visual styling.", p);
    }

    private static bool IsStandardMarker(string format, string marker, int level) =>
        format == "bullet" ? marker is "•" or "·" : marker == $"%{level + 1}.";

    private int NextListNumber(ListInfo list)
    {
        if (list.Key.StartsWith("typed:", StringComparison.Ordinal)) return list.Start;
        ResetDeeperCounters(list);
        if (list.Tag != "ol") return list.Start;
        int start = listCounters.GetValueOrDefault(list.Key, list.Start);
        listCounters[list.Key] = start + 1;
        return start;
    }

    private void ResetDeeperCounters(ListInfo list)
    {
        var prefix = list.Key[..(list.Key.LastIndexOf(':') + 1)];
        foreach (var key in listCounters.Keys.Where(k => IsDeeperCounter(k, prefix, list.Level)).ToList())
            listCounters.Remove(key);
    }

    private bool IsDeeperCounter(string key, string prefix, int level)
    {
        if (!key.StartsWith(prefix, StringComparison.Ordinal) || Int(key[prefix.Length..], -1) <= level) return false;
        return !listRestartLevels.TryGetValue(key, out int restart) || (restart > 0 && level < restart);
    }

    private Dictionary<int, ListInfo> FindTypedLists(List<XElement> blocks, bool report = true)
    {
        var result = new Dictionary<int, ListInfo>();
        if (!options.InferTypedLists) return result;
        for (int i = 0; i + 1 < blocks.Count; i++)
        {
            if (TypedListRunAt(blocks, i) is not { } run) continue;
            AddTypedListEntries(result, run);
            if (report) ReportTypedList(blocks[i], run);
            i += run.Matches.Count - 1;
        }
        return result;
    }

    private TypedListRun? TypedListRunAt(List<XElement> blocks, int first)
    {
        if (!IsTypedListCandidate(blocks[first]) || MarkerMatch(blocks[first]) is not { } match) return null;
        var run = new TypedListRun(first, match, ParagraphIndent(blocks[first]));
        for (int j = first + 1; j < blocks.Count && IsTypedListCandidate(blocks[j]); j++)
        {
            var next = MarkerMatch(blocks[j]);
            if (next is null || !ContinuesTypedList(run, next, blocks[j])) break;
            run.Matches.Add(next);
        }
        return run.Matches.Count >= 2 ? run : null;
    }

    private bool IsTypedListCandidate(XElement block) =>
        block.Name == W + "p" && EffectiveProperty(block, "numPr") is null && HeadingLevel(block) is null;

    private static Match? MarkerMatch(XElement block)
    {
        string text = PlainText(block);
        if (DateLike.IsMatch(text)) return null;
        var match = TypedMarker.Match(text);
        return match.Success ? match : null;
    }

    private static bool IsOrdered(Match match) => match.Groups["number"].Success;

    private static string MarkerSuffix(Match match) =>
        IsOrdered(match) ? match.Groups["marker"].Value[^1..] : match.Groups["marker"].Value;

    private bool ContinuesTypedList(TypedListRun run, Match match, XElement block)
    {
        if (IsOrdered(match) != run.Ordered || ParagraphIndent(block) != run.Indent) return false;
        if (run.Ordered && !IsNumber(match, run.NextNumber)) return false;
        return MarkerSuffix(match) == run.Suffix;
    }

    private static bool IsNumber(Match match, int expected) =>
        int.TryParse(match.Groups["number"].Value, out var current) && current == expected;

    private static void AddTypedListEntries(Dictionary<int, ListInfo> result, TypedListRun run)
    {
        int? indent = Int(run.Indent, 0) is > 0 and var value ? value : null;
        int start = run.Ordered ? run.FirstNumber : 1;
        string tag = run.Ordered ? "ol" : "ul";
        for (int offset = 0; offset < run.Matches.Count; offset++)
            result[run.First + offset] = new(0, "typed:" + run.First, tag, start, run.Matches[offset].Length, indent, null);
    }

    private void ReportTypedList(XElement block, TypedListRun run)
    {
        Warn("LIST_INFERRED", "A consecutive sequence of compatible typed markers was interpreted as a list.", block);
        if (run.Ordered ? run.Suffix == ")" : run.Suffix != "•")
            Warn("NUMBERING_PATTERN", "The typed list marker cannot be represented exactly without visual styling.", block);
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

    private sealed class ListStack
    {
        private readonly record struct Level(int Depth, string Key, XElement List, XElement Item, int? Indent);

        private readonly List<Level> levels = [];

        public int? TopIndent => levels.Count == 0 ? null : levels[^1].Indent;

        public XElement CurrentItem => levels[^1].Item;

        public void Clear() => levels.Clear();

        public void PopIncompatible(int depth, string key)
        {
            while (levels.Count > 0 && IsIncompatible(levels[^1], depth, key)) levels.RemoveAt(levels.Count - 1);
        }

        private static bool IsIncompatible(Level top, int depth, string key) =>
            top.Depth > depth || (top.Depth == depth && top.Key != key);

        public bool CanContinue(int depth) => levels.Count > 0 && levels[^1].Depth >= depth;

        public bool SkipsLevel(int depth) => levels.Count == 0 ? depth > 0 : depth > levels[^1].Depth + 1;

        public XElement AddSibling(ListInfo list)
        {
            var top = levels[^1];
            var item = new XElement("li");
            top.List.Add(item);
            levels[^1] = new Level(list.Level, list.Key, top.List, item, list.Indent);
            return item;
        }

        public XElement OpenNested(XElement parent, XElement list, ListInfo info)
        {
            (levels.Count == 0 ? parent : levels[^1].Item).Add(list);
            var item = new XElement("li");
            list.Add(item);
            levels.Add(new Level(info.Level, info.Key, list, item, info.Indent));
            return item;
        }
    }
}

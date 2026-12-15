using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

/// <summary>
/// Numbered headings (1, 1.1, 1.2) are rendered as headings whose number is visible text.
/// Body text between them makes an ordered-list representation lose the hierarchy.
/// </summary>
internal sealed partial class Renderer
{
    private static readonly Regex LevelPlaceholder = new("%([1-9])", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private bool TryRenderNumberedHeading(BlockContext context, XElement block)
    {
        if (HeadingLevel(block) is null || ExplicitList(block, report: false) is not { } list) return false;
        int value = NextListNumber(list);
        var heading = Paragraph(block, true);
        if (HeadingNumberLabel(block, list, value) is { Length: > 0 } label)
            heading.AddFirst(new XElement("span", new XAttribute("data-docx-list-label", "true"), label), " ");
        context.Lists.Clear();
        context.Parent.Add(heading);
        return true;
    }

    private string? HeadingNumberLabel(XElement block, ListInfo list, int value)
    {
        var numId = list.Key[..list.Key.LastIndexOf(':')];
        var (definition, _) = FindLevelDefinition(numId, list.Level);
        if (definition is null || Val(definition.Element(W + "numFmt")) is "bullet" or "none") return null;
        var pattern = Val(definition.Element(W + "lvlText")) ?? $"%{list.Level + 1}.";
        bool legal = IsOn(definition.Element(W + "isLgl"));
        return LevelPlaceholder.Replace(pattern, match =>
        {
            int level = match.Groups[1].Value[0] - '1';
            int number = level == list.Level ? value : CurrentLevelNumber(numId, level);
            var format = legal ? "decimal" : Val(FindLevelDefinition(numId, level).Level?.Element(W + "numFmt")) ?? "decimal";
            return FormatNumber(number, format, block);
        }).Trim();
    }

    private int CurrentLevelNumber(string numId, int level)
    {
        if (listCounters.TryGetValue(numId + ":" + level, out int next)) return next - 1;
        var (definition, levelOverride) = FindLevelDefinition(numId, level);
        return Int(Val(levelOverride?.Element(W + "startOverride")), Int(Val(definition?.Element(W + "start")), 1));
    }

    private string FormatNumber(int number, string format, XElement block)
    {
        switch (format)
        {
            case "decimal": return number.ToString(CultureInfo.InvariantCulture);
            case "decimalZero": return number.ToString("00", CultureInfo.InvariantCulture);
            case "lowerLetter": return Letters(number);
            case "upperLetter": return Letters(number).ToUpperInvariant();
            case "lowerRoman": return Roman(number).ToLowerInvariant();
            case "upperRoman": return Roman(number);
            default:
                Warn("NUMBERING_FORMAT", $"Numbering format '{format}' may not be faithfully represented.", block);
                return number.ToString(CultureInfo.InvariantCulture);
        }
    }

    /// <summary>Word repeats the letter after z: a … z, aa … zz.</summary>
    private static string Letters(int number) =>
        number < 1 ? number.ToString(CultureInfo.InvariantCulture) : new string((char)('a' + (number - 1) % 26), (number - 1) / 26 + 1);

    private static string Roman(int number)
    {
        if (number is < 1 or > 3999) return number.ToString(CultureInfo.InvariantCulture);
        (int Value, string Symbol)[] numerals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")];
        var result = new StringBuilder();
        foreach (var (value, symbol) in numerals)
            for (; number >= value; number -= value) result.Append(symbol);
        return result.ToString();
    }
}

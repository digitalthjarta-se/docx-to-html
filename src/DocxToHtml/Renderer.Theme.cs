using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static DocxToHtml.Converter;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly Dictionary<string, string> ThemeColorAliases = new(StringComparer.Ordinal)
    {
        ["text1"] = "dk1", ["dark1"] = "dk1",
        ["text2"] = "dk2", ["dark2"] = "dk2",
        ["background1"] = "lt1", ["light1"] = "lt1",
        ["background2"] = "lt2", ["light2"] = "lt2",
        ["hyperlink"] = "hlink",
        ["followedHyperlink"] = "folHlink",
    };
    private static readonly HashSet<string> ThemeColorSlots = new(StringComparer.Ordinal)
    {
        "dk1", "dk2", "lt1", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"
    };
    private static readonly Regex HexColor = new(@"\A[0-9a-fA-F]{6}\z", RegexOptions.CultureInvariant);

    private string? ResolveFont(XElement? fonts, XElement source)
    {
        var themeName = (string?)fonts?.Attribute(W + "asciiTheme");
        if (themeName is null) return (string?)fonts?.Attribute(W + "ascii");
        var font = ThemeFont(themeName);
        if (!string.IsNullOrWhiteSpace(font)) return font;
        Warn("THEME_FONT_UNRESOLVED", "Theme font could not be resolved.", source);
        return (string?)fonts?.Attribute(W + "ascii");
    }

    private string? ThemeFont(string themeName)
    {
        var group = ThemeFontGroup(themeName);
        if (group is null) return null;
        var scheme = theme?.Element(A + "themeElements")?.Element(A + "fontScheme");
        return (string?)scheme?.Element(A + group)?.Element(A + "latin")?.Attribute("typeface");
    }

    private static string? ThemeFontGroup(string themeName)
    {
        if (themeName.StartsWith("major", StringComparison.OrdinalIgnoreCase)) return "majorFont";
        return themeName.StartsWith("minor", StringComparison.OrdinalIgnoreCase) ? "minorFont" : null;
    }

    private string? ResolveColor(XElement? color, XElement source)
    {
        if (color is null) return null;
        var fallback = (string?)color.Attribute(W + "val");
        var themeName = (string?)color.Attribute(W + "themeColor");
        if (themeName is null) return fallback;
        var (rgb, problem) = ResolveThemeColor(color, themeName);
        if (problem is null) return rgb;
        Warn("THEME_COLOR_UNRESOLVED", problem, source);
        return fallback;
    }

    private (string? Rgb, string? Problem) ResolveThemeColor(XElement color, string themeName)
    {
        var slot = ThemeColorAliases.GetValueOrDefault(themeName, themeName);
        if (!ThemeColorSlots.Contains(slot)) return (null, "Invalid theme color was ignored.");
        var rgb = ThemeRgb(slot);
        if (rgb is null || !HexColor.IsMatch(rgb)) return (null, "Theme color could not be resolved.");
        var tint = (string?)color.Attribute(W + "themeTint");
        var shade = (string?)color.Attribute(W + "themeShade");
        if (!IsOptionalHexByte(tint) || !IsOptionalHexByte(shade)) return (null, "Invalid theme color transform was ignored.");
        return (ColorTransform.Apply(rgb, Factor(tint), Factor(shade)), null);
    }

    private string? ThemeRgb(string slot)
    {
        var entry = theme?.Element(A + "themeElements")?.Element(A + "clrScheme")?.Element(A + slot);
        return (string?)entry?.Element(A + "srgbClr")?.Attribute("val") ?? (string?)entry?.Element(A + "sysClr")?.Attribute("lastClr");
    }

    private static bool IsOptionalHexByte(string? value) =>
        value is null || byte.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _);

    private static double Factor(string? value) =>
        value is null ? 1 : byte.Parse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
}

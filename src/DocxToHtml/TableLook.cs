using System.Globalization;
using System.Xml.Linq;
using static DocxToHtml.Converter;

namespace DocxToHtml;

/// <summary>Interprets a table's tblLook, which enables conditional table style formatting.</summary>
internal sealed class TableLook(XElement? look)
{
    private static readonly HashSet<string> ConditionalTypes = new(StringComparer.Ordinal) { "firstRow", "lastRow", "firstCol", "lastCol" };

    public bool Applies(string? type, XElement row, XElement cell) => type switch
    {
        "firstRow" => IsEnabled("firstRow", 0x20) && !row.ElementsBeforeSelf(W + "tr").Any(),
        "lastRow" => IsEnabled("lastRow", 0x40) && !row.ElementsAfterSelf(W + "tr").Any(),
        "firstCol" => IsEnabled("firstColumn", 0x80) && !cell.ElementsBeforeSelf(W + "tc").Any(),
        "lastCol" => IsEnabled("lastColumn", 0x100) && !cell.ElementsAfterSelf(W + "tc").Any(),
        _ => false
    };

    /// <summary>True when the conditional type is supported and the look states whether it applies.</summary>
    public bool CanResolve(string? type) =>
        type is not null && ConditionalTypes.Contains(type) && (Flag(AttributeName(type)) is not null || HasFlagMask);

    private bool HasFlagMask => look?.Attribute(W + "val") is not null;

    private string? Flag(string name) => (string?)look?.Attribute(W + name);

    private bool IsEnabled(string name, int mask)
    {
        var value = Flag(name);
        if (value is not null) return value is not ("0" or "false" or "off");
        return int.TryParse(Flag("val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int flags) && (flags & mask) != 0;
    }

    private static string AttributeName(string type) => type switch
    {
        "firstCol" => "firstColumn",
        "lastCol" => "lastColumn",
        _ => type
    };
}

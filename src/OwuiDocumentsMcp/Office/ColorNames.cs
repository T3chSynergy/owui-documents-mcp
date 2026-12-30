using System.Globalization;

namespace OwuiDocumentsMcp.Office;

/// <summary>Farben, wie ein Modell sie nennt: als Hexwert oder mit einem einfachen Namen.</summary>
internal static class ColorNames
{
    private static readonly Dictionary<string, string> Known = new(StringComparer.OrdinalIgnoreCase)
    {
        ["black"] = "000000",
        ["white"] = "FFFFFF",
        ["red"] = "FF0000",
        ["darkred"] = "C00000",
        ["orange"] = "ED7D31",
        ["yellow"] = "FFC000",
        ["green"] = "00B050",
        ["darkgreen"] = "385723",
        ["blue"] = "0070C0",
        ["darkblue"] = "002060",
        ["purple"] = "7030A0",
        ["gray"] = "7F7F7F",
        ["grey"] = "7F7F7F",
    };

    public static IEnumerable<string> All => Known.Keys;

    /// <summary>Sechs Stellen wie C00000, oder null, wenn der Text keine Farbe ist.</summary>
    public static string? Hex(string text)
    {
        var name = text.Trim();
        if (Known.TryGetValue(name, out var known))
        {
            return known;
        }

        var value = name.TrimStart('#');
        value = value.Length == 3 && name.StartsWith('#') ? string.Concat(value.Select(sign => new string(sign, 2))) : value;
        return value.Length == 6 && uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _) ? value.ToUpperInvariant() : null;
    }
}

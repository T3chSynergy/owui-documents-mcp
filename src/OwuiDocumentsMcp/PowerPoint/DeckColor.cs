using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Farben in Präsentationen: feste, oder solche aus dem Design, die mit ihm wechseln.</summary>
internal static class DeckColor
{
    private static readonly XNamespace A = Ns.A;

    /// <summary>Namen für das Modell und dafür die Namen von Office.</summary>
    private static readonly Dictionary<string, string> Design = new(StringComparer.OrdinalIgnoreCase)
    {
        ["background"] = "bg1",
        ["text"] = "tx1",
        ["background2"] = "bg2",
        ["text2"] = "tx2",
        ["accent1"] = "accent1",
        ["accent2"] = "accent2",
        ["accent3"] = "accent3",
        ["accent4"] = "accent4",
        ["accent5"] = "accent5",
        ["accent6"] = "accent6",
        ["link"] = "hlink",
        ["visited_link"] = "folHlink",
    };

    public static IEnumerable<string> DesignNames => Design.Keys;

    /// <summary>Der Name von Office zu einem Namen des Modells, z. B. bg1 zu background.</summary>
    public static string? Slot(string name) => Design.GetValueOrDefault(name.Trim()) ?? Design.Values.FirstOrDefault(slot => slot.Equals(name.Trim(), StringComparison.OrdinalIgnoreCase));

    /// <summary>Der Name für das Modell zu einem Namen von Office.</summary>
    public static string NameOf(string slot) => Design.FirstOrDefault(entry => entry.Value == slot).Key ?? slot;

    /// <summary>Das Element für eine Farbe, z. B. a:schemeClr für accent1 und a:srgbClr für C00000.</summary>
    public static XElement Element(string text, string place) =>
        Slot(text) is { } slot ? new XElement(A + "schemeClr", new XAttribute("val", slot))
        : ColorNames.Hex(text) is { } hex ? new XElement(A + "srgbClr", new XAttribute("val", hex))
        : throw new DocumentException($"{place}: '{text}' is not a color. Use a color of the design ({string.Join(", ", Design.Keys)}) or hex such as 'C00000'.");

    /// <summary>Beschreibt eine Farbe so, wie das Modell sie angeben kann. Null, wenn sie anders gespeichert ist.</summary>
    public static string? Describe(XElement? holder) => holder?.Elements().FirstOrDefault() is not { } node ? null : node.Name.LocalName switch
    {
        "srgbClr" => node.Get("val"),
        "schemeClr" => NameOf(node.Get("val") ?? "") + (node.HasElements ? " (changed)" : ""),
        _ => null,
    };

    public static string Hex(SKColor color) => string.Create(CultureInfo.InvariantCulture, $"{color.Red:X2}{color.Green:X2}{color.Blue:X2}");

    /// <summary>Wie hell das Auge eine Farbe sieht, von 0 bis 1.</summary>
    public static double Light(SKColor color)
    {
        static double Part(byte value) => value <= 10 ? value / 255.0 / 12.92 : Math.Pow(((value / 255.0) + 0.055) / 1.055, 2.4);
        return (0.2126 * Part(color.Red)) + (0.7152 * Part(color.Green)) + (0.0722 * Part(color.Blue));
    }

    /// <summary>Kontrast nach WCAG, von 1 bis 21. Ab 4,5 ist normaler Text gut lesbar, ab 3 großer.</summary>
    public static double Contrast(SKColor one, SKColor other)
    {
        var (first, second) = (Light(one) + 0.05, Light(other) + 0.05);
        return Math.Max(first, second) / Math.Min(first, second);
    }
}

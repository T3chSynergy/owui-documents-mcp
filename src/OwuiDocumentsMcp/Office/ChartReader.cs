using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Liest Diagramme aus Excel und PowerPoint.</summary>
internal static class ChartReader
{
    /// <summary>Die Diagrammgruppen der Zeichenfläche, z. B. Säulen und Linien in einem Kombidiagramm.</summary>
    public static IEnumerable<(string Kind, XElement Node)> Plots(XElement chart) =>
        chart.Descendants(Ns.C + "plotArea").Take(1).Elements()
            .Where(node => node.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
            .Select(node => (KindOf(node), node));

    /// <summary>Art des Diagramms, bei Kombinationen z. B. "column and line".</summary>
    public static string Kind(XElement chart)
    {
        var kinds = Plots(chart).Select(plot => plot.Kind).Distinct().ToList();
        return kinds.Count > 0 ? string.Join(" and ", kinds) : "unknown";
    }

    public static string Title(XElement chart) =>
        chart.Element(Ns.C + "chart")?.Element(Ns.C + "title")?.Element(Ns.C + "tx") is { } text
            ? text.Descendants(Ns.A + "t").TextOf() is { Length: > 0 } rich ? rich : text.Descendants(Ns.C + "v").TextOf()
            : "";

    private static string KindOf(XElement node)
    {
        var name = node.Name.LocalName[..^"Chart".Length].Replace("3D", "", StringComparison.Ordinal).ToLowerInvariant();
        if (name == "bar")
        {
            name = node.Element(Ns.C + "barDir")?.Get("val") == "bar" ? "bar" : "column";
        }

        return node.Element(Ns.C + "grouping")?.Get("val") is "stacked" or "percentStacked" ? "stacked " + name : name;
    }
}

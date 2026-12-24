using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;

namespace OwuiDocumentsMcp.Office;

/// <summary>Liest Diagramme aus Word, Excel und PowerPoint und schreibt ihre gespeicherten Werte.</summary>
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

    public static string SeriesName(XElement series) =>
        series.Element(Ns.C + "tx")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value ?? "series";

    /// <summary>Die gespeicherten Werte einer Datenquelle, Lücken als null.</summary>
    public static List<string?> Points(XElement? source)
    {
        // Rubriken können mehrere Ebenen haben. Die erste steht direkt an der Achse.
        var cache = source?.Descendants(Ns.C + "lvl").FirstOrDefault() ?? source;
        var points = cache?.Descendants(Ns.C + "pt").DistinctBy(point => point.Int("idx")).ToDictionary(point => point.Int("idx"), point => point.Element(Ns.C + "v")?.Value ?? "") ?? [];
        var count = Math.Max(source?.Descendants(Ns.C + "ptCount").FirstOrDefault().Int("val") ?? 0, points.Keys.DefaultIfEmpty(-1).Max() + 1);
        return [.. Enumerable.Range(0, Math.Clamp(count, 0, 10_000)).Select(index => points.GetValueOrDefault(index))];
    }

    /// <summary>Art, Titel, Rubriken und Werte eines Diagramms in lesbaren Zeilen.</summary>
    public static List<string> Describe(XElement chart)
    {
        const int most = 2_000;
        var title = Title(chart);
        var lines = new List<string> { $"{Kind(chart)} chart{(title.Length > 0 ? $" '{title}'" : "")}" };
        foreach (var (_, plot) in Plots(chart))
        {
            var series = plot.Elements(Ns.C + "ser").ToList();
            var categories = string.Join(", ", Shown(series.FirstOrDefault()?.Element(Ns.C + "cat")).Take(most));
            if (categories.Length > 0)
            {
                lines.Add($"  categories: {categories}");
            }

            foreach (var node in series)
            {
                var name = SeriesName(node);
                if (node.Element(Ns.C + "xVal") is { } x)
                {
                    lines.Add($"  {name} x: {string.Join(", ", Shown(x).Take(most))}");
                }

                lines.Add($"  {name}: {string.Join(", ", Shown(node.Element(Ns.C + "val") ?? node.Element(Ns.C + "yVal")).Take(most))}");
            }
        }

        return lines;
    }

    private static IEnumerable<string> Shown(XElement? source)
    {
        var isNumber = source?.Name.LocalName != "cat" || source.Element(Ns.C + "numRef") is not null;
        var format = source?.Name.LocalName == "cat" ? source.Descendants(Ns.C + "formatCode").FirstOrDefault()?.Value ?? "" : "";
        var isDate = format.Length > 0 && !format.Equals("General", StringComparison.OrdinalIgnoreCase) && NumberFormats.IsDate(format);
        return Points(source).Select(text =>
            text is null ? "-"
            : !isNumber || !double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? text
            : (isDate ? NumberFormats.ShowDate(number, format, date1904: false) : null) ?? WorkbookView.ShowNumber(number));
    }

    /// <summary>Setzt die gespeicherten Texte einer Datenquelle, etwa Rubriken oder den Namen einer Reihe.</summary>
    public static void SetTexts(XElement source, IReadOnlyList<string> texts)
    {
        var reference = source.Descendants(Ns.C + "f").FirstOrDefault()?.Value ?? "";
        source.RemoveNodes();
        source.Add(new XElement(
            Ns.C + "strRef",
            new XElement(Ns.C + "f", reference),
            new XElement(Ns.C + "strCache", Count(texts.Count), texts.Select((text, index) => Point(index, text)))));
    }

    /// <summary>Setzt die gespeicherten Zahlen einer Datenquelle. Ihr Zahlenformat bleibt.</summary>
    public static void SetNumbers(XElement source, IReadOnlyList<double?> numbers)
    {
        var reference = source.Descendants(Ns.C + "f").FirstOrDefault()?.Value ?? "";
        var format = source.Descendants(Ns.C + "formatCode").FirstOrDefault()?.Value ?? "General";
        source.RemoveNodes();
        source.Add(new XElement(
            Ns.C + "numRef",
            new XElement(Ns.C + "f", reference),
            new XElement(
                Ns.C + "numCache",
                new XElement(Ns.C + "formatCode", format),
                Count(numbers.Count),
                numbers.Select((number, index) => number is { } known ? Point(index, known.ToString("R", CultureInfo.InvariantCulture)) : null))));
    }

    private static XElement Count(int count) => new(Ns.C + "ptCount", new XAttribute("val", count));

    private static XElement Point(int index, string text) => new(Ns.C + "pt", new XAttribute("idx", index), new XElement(Ns.C + "v", text));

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

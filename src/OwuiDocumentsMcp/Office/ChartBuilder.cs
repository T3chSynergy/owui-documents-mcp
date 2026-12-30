using System.Globalization;
using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>
/// Eine Datenreihe. Die Bezüge zeigen auf Zellen. Die Werte selbst sind nur in PowerPoint nötig, damit das Diagramm
/// ohne Öffnen der eingebetteten Arbeitsmappe erscheint.
/// </summary>
internal sealed record ChartSeries(string NameReference, string ValuesReference, string? Name = null, IReadOnlyList<double?>? Values = null);

/// <summary>Baut bearbeitbare Diagramme für Excel und PowerPoint.</summary>
internal sealed class ChartBuilder
{
    public required string Type { get; init; }

    public string? Title { get; init; }

    public required string CategoriesReference { get; init; }

    public IReadOnlyList<string>? Categories { get; init; }

    public required IReadOnlyList<ChartSeries> Series { get; init; }

    public string? NumberFormat { get; init; }

    public bool ShowValues { get; init; }

    /// <summary>Schriftgröße in Hundertstel Punkt.</summary>
    public int? FontSize { get; init; }

    private bool IsRound => Type is "pie" or "doughnut";

    public XElement Build()
    {
        var title = string.IsNullOrWhiteSpace(Title)
            ? null
            : C("title", C("tx", C("rich", A("bodyPr"), A("p", A("r", A("rPr", At("lang", "de-DE")), A("t", Title))))), Value("overlay", 0));
        var legend = IsRound || Series.Count > 1 ? C("legend", Value("legendPos", "b"), Value("overlay", 0)) : null;
        var font = FontSize is { } size
            ? C("txPr", A("bodyPr"), A("p", A("pPr", A("defRPr", At("sz", size))), A("endParaRPr", At("lang", "de-DE"))))
            : null;
        return C(
            "chartSpace",
            new XAttribute(XNamespace.Xmlns + "c", Ns.C),
            new XAttribute(XNamespace.Xmlns + "a", Ns.A),
            new XAttribute(XNamespace.Xmlns + "r", Ns.R),
            Value("date1904", 0),
            Value("roundedCorners", 0),
            C(
                "chart",
                title,
                Value("autoTitleDeleted", title is null ? 1 : 0),
                C("plotArea", C("layout"), Plot(), Axes()),
                legend,
                Value("plotVisOnly", 1),
                Value("dispBlanksAs", "gap")),
            font);
    }

    private XElement Plot()
    {
        var series = Series.Select(SeriesNode).ToList();
        var labels = ShowValues ? Labels() : null;
        object[] axes = IsRound ? [] : [Value("axId", 1001), Value("axId", 1002)];
        return Type switch
        {
            "column" or "bar" or "stacked_column" => C(
                "barChart",
                Value("barDir", Type == "bar" ? "bar" : "col"),
                Value("grouping", Type == "stacked_column" ? "stacked" : "clustered"),
                Value("varyColors", 0),
                series,
                labels,
                Value("gapWidth", 60),
                Type == "stacked_column" ? Value("overlap", 100) : null,
                axes),
            "line" => C("lineChart", Value("grouping", "standard"), Value("varyColors", 0), series, labels, Value("marker", 1), axes),
            "area" => C("areaChart", Value("grouping", "standard"), Value("varyColors", 0), series, labels, axes),
            "scatter" => C("scatterChart", Value("scatterStyle", "lineMarker"), Value("varyColors", 0), series, labels, axes),
            "doughnut" => C("doughnutChart", Value("varyColors", 1), series, labels, Value("firstSliceAng", 0), Value("holeSize", 60)),
            _ => C("pieChart", Value("varyColors", 1), series, labels, Value("firstSliceAng", 0)),
        };
    }

    private XElement SeriesNode(ChartSeries series, int index)
    {
        var isScatter = Type == "scatter";
        return C(
            "ser",
            Value("idx", index),
            Value("order", index),
            C("tx", C("strRef", C("f", series.NameReference), series.Name is null ? null : TextCache([series.Name]))),
            // Punkte ohne Verbindungslinien
            isScatter ? C("spPr", A("ln", At("w", 19_050), A("noFill"))) : null,
            Type is "column" or "bar" or "stacked_column" ? Value("invertIfNegative", 0) : null,
            isScatter ? C("marker", Value("symbol", "circle"), Value("size", 7)) : null,
            isScatter
                ? C("xVal", C("numRef", C("f", CategoriesReference)))
                : C("cat", C("strRef", C("f", CategoriesReference), Categories is null ? null : TextCache(Categories))),
            C(isScatter ? "yVal" : "val", C("numRef", C("f", series.ValuesReference), series.Values is null ? null : NumberCache(series.Values))),
            Type is "line" or "scatter" ? Value("smooth", 0) : null);
    }

    private static XElement TextCache(IReadOnlyList<string> texts) =>
        C("strCache", Value("ptCount", texts.Count), texts.Select((text, index) => C("pt", At("idx", index), C("v", text))));

    private XElement NumberCache(IReadOnlyList<double?> numbers) =>
        C(
            "numCache",
            C("formatCode", NumberFormat ?? "General"),
            Value("ptCount", numbers.Count),
            numbers.Select((number, index) => number is { } known
                ? C("pt", At("idx", index), C("v", known.ToString("R", CultureInfo.InvariantCulture)))
                : null));

    private XElement Labels() =>
        C(
            "dLbls",
            NumberFormat is null ? null : C("numFmt", At("formatCode", NumberFormat), At("sourceLinked", 0)),
            Value("showLegendKey", 0),
            Value("showVal", 1),
            Value("showCatName", 0),
            Value("showSerName", 0),
            Value("showPercent", 0),
            Value("showBubbleSize", 0),
            IsRound ? Value("showLeaderLines", 1) : null);

    private IEnumerable<XElement> Axes()
    {
        if (IsRound)
        {
            yield break;
        }

        var isBar = Type == "bar";
        if (Type == "scatter")
        {
            yield return Axis("valAx", 1001, 1002, "b", grid: false, Value("crossBetween", "midCat"));
        }
        else
        {
            yield return Axis(
                "catAx",
                1001,
                1002,
                isBar ? "l" : "b",
                grid: false,
                Value("auto", 1),
                Value("lblAlgn", "ctr"),
                Value("lblOffset", 100),
                Value("noMultiLvlLbl", 0));
        }

        yield return Axis(
            "valAx", 1002, 1001, isBar ? "b" : "l", grid: true, Value("crossBetween", Type is "area" or "scatter" ? "midCat" : "between"));
    }

    private XElement Axis(string kind, int id, int cross, string place, bool grid, params object[] rest) =>
        C(
            kind,
            Value("axId", id),
            // Balkendiagramme zeigen die Reihenfolge der Daten von oben nach unten.
            C("scaling", Value("orientation", Type == "bar" && kind == "catAx" ? "maxMin" : "minMax")),
            Value("delete", 0),
            Value("axPos", place),
            grid ? C("majorGridlines", C("spPr", A("ln", A("solidFill", A("schemeClr", At("val", "tx1"), A("alpha", At("val", 15_000))))))) : null,
            C("numFmt", At("formatCode", kind == "valAx" ? NumberFormat ?? "General" : "General"), At("sourceLinked", kind == "valAx" && NumberFormat is not null ? 0 : 1)),
            Value("majorTickMark", "none"),
            Value("minorTickMark", "none"),
            // Am Rand statt an der Nulllinie, sonst stehen die Rubriken bei negativen Werten in den Säulen.
            Value("tickLblPos", kind == "catAx" ? "low" : "nextTo"),
            Value("crossAx", cross),
            Value("crosses", Type == "bar" && kind == "valAx" ? "max" : "autoZero"),
            rest);

    private static XElement C(string name, params object?[] content) => new(Ns.C + name, content);

    private static XElement A(string name, params object?[] content) => new(Ns.A + name, content);

    private static XAttribute At(string name, object value) => new(name, value);

    private static XElement Value(string name, object value) => new(Ns.C + name, new XAttribute("val", value));
}

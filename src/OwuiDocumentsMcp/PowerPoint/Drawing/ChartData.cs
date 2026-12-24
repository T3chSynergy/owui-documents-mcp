using System.Globalization;
using System.Xml.Linq;
using ExcelNumberFormat;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Eine Datenreihe mit den Werten, die PowerPoint im Diagramm zwischengespeichert hat.</summary>
internal sealed class ChartLine
{
    private const int MaxPoints = 2000;

    private readonly CultureInfo _culture;

    public ChartLine(XElement plot, XElement node, CultureInfo culture)
    {
        (Plot, Node, _culture) = (plot, node, culture);
        Name = string.Concat(node.Element(Ns.C + "tx")?.Descendants(Ns.C + "v").Take(1).Select(text => text.Value) ?? []);
        var values = node.Element(Ns.C + "val") ?? node.Element(Ns.C + "yVal");
        Format = Code(values);
        Values = Numbers(values);
        Across = Numbers(node.Element(Ns.C + "xVal"));
        Sizes = Numbers(node.Element(Ns.C + "bubbleSize"));
        var categories = node.Element(Ns.C + "cat");
        // Bei mehrstufigen Rubriken zählt die unterste Stufe.
        var source = categories?.Descendants(Ns.C + "lvl").FirstOrDefault() ?? categories;
        var isNumber = categories?.Descendants(Ns.C + "numCache").Any() == true;
        Categories = [.. Points(source).Select(text => isNumber && ToNumber(text) is { } number ? Show(number, Code(categories)) : text ?? "")];
    }

    /// <summary>Gruppe, zu der die Reihe gehört, z. B. c:barChart.</summary>
    public XElement Plot { get; }

    public XElement Node { get; }

    public int Index => Node.Element(Ns.C + "idx").Int("val");

    public string Name { get; }

    public string? Format { get; }

    public IReadOnlyList<double?> Values { get; }

    /// <summary>Werte der waagerechten Achse in Punktdiagrammen.</summary>
    public IReadOnlyList<double?> Across { get; }

    public IReadOnlyList<double?> Sizes { get; }

    public IReadOnlyList<string> Categories { get; }

    /// <summary>Eine Zahl in einem Zahlenformat von Excel.</summary>
    public string Show(double number, string? code)
    {
        if (string.IsNullOrEmpty(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase) || code.Equals("Standard", StringComparison.OrdinalIgnoreCase))
        {
            return Math.Round(number, 6).ToString("0.######", _culture);
        }

        try
        {
            var format = new NumberFormat(code);
            return format.IsValid ? format.Format(number, _culture) : number.ToString(_culture);
        }
        catch (Exception error) when (error is ArgumentException or FormatException or OverflowException or InvalidOperationException or IndexOutOfRangeException)
        {
            return number.ToString(_culture);
        }
    }

    private static string? Code(XElement? source) => source?.Descendants(Ns.C + "formatCode").FirstOrDefault()?.Value;

    private static double? ToNumber(string? text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && Math.Abs(number) < 1e100 ? number : null;

    private static List<double?> Numbers(XElement? source) => [.. Points(source).Select(ToNumber)];

    private static List<string?> Points(XElement? source)
    {
        var points = source?.Descendants(Ns.C + "pt").Take(MaxPoints).ToList() ?? [];
        var count = Math.Max(source?.Descendants(Ns.C + "ptCount").FirstOrDefault().Int("val") ?? 0, points.Select(point => point.Int("idx") + 1).DefaultIfEmpty().Max());
        var texts = new string?[Math.Clamp(count, 0, MaxPoints)];
        foreach (var point in points.Where(point => point.Int("idx") >= 0 && point.Int("idx") < texts.Length))
        {
            texts[point.Int("idx")] = point.Element(Ns.C + "v")?.Value;
        }

        return [.. texts];
    }
}

/// <summary>Einteilung einer Achse in runde Schritte.</summary>
internal sealed record Scale(double Low, double High, double Step)
{
    /// <summary>Lage eines Werts zwischen 0 und 1.</summary>
    public float At(double value) => (float)Math.Clamp((value - Low) / (High - Low), -10, 10);

    public IEnumerable<double> Marks()
    {
        var count = (int)Math.Min(Math.Floor(((High - Low) / Step) + 0.001), 200);
        return Enumerable.Range(0, count + 1).Select(index => Low + (index * Step));
    }

    /// <summary>Wählt Anfang, Ende und Schritt ähnlich wie PowerPoint, soweit das Diagramm sie nicht festlegt.</summary>
    /// <param name="axis">Die Achse, z. B. c:valAx.</param>
    /// <param name="values">Alle Werte an dieser Achse.</param>
    /// <param name="fromZero">Säulen und Flächen beginnen immer bei null.</param>
    /// <param name="steps">So viele Beschriftungen passen höchstens hin.</param>
    public static Scale For(XElement? axis, IReadOnlyCollection<double> values, bool fromZero, int steps)
    {
        static double? Number(XElement? node) =>
            double.TryParse(node?.Get("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && Math.Abs(number) < 1e100 ? number : null;

        var scaling = axis?.Element(Ns.C + "scaling");
        var (fixedLow, fixedHigh, fixedStep) = (Number(scaling?.Element(Ns.C + "min")), Number(scaling?.Element(Ns.C + "max")), Number(axis?.Element(Ns.C + "majorUnit")));
        var (least, most) = (values.DefaultIfEmpty(0).Min(), values.DefaultIfEmpty(1).Max());
        if (fromZero || (least >= 0 && most - least > most / 6) || (most <= 0 && most - least > -least / 6))
        {
            (least, most) = (Math.Min(least, 0), Math.Max(most, 0));
        }

        (least, most) = (fixedLow ?? least, fixedHigh ?? most);
        if (most - least < 1e-12 * Math.Max(Math.Abs(most), 1))
        {
            most = least + Math.Max(Math.Abs(least), 1);
        }

        var rough = (most - least) / Math.Max(steps, 1);
        var power = Math.Pow(10, Math.Floor(Math.Log10(rough)));
        var step = fixedStep is > 0 && (most - least) / fixedStep < 200 ? fixedStep.Value : new[] { 1, 2, 5, 10 }.Select(factor => factor * power).First(size => size >= rough * 0.999);
        // Säulen stoßen weder oben noch unten an den Rand.
        var room = (most - least) * 0.03;
        var low = fixedLow ?? (Math.Floor((least - (least < 0 ? room : -step * 1e-6)) / step) * step);
        var high = fixedHigh ?? (Math.Ceiling((most + (most > 0 ? room : 0)) / step) * step);
        return new Scale(low, high > low ? high : low + step, step);
    }
}

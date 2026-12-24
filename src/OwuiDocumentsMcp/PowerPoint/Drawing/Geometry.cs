using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Ein Teil des Umrisses einer Form.</summary>
/// <param name="Path">Verlauf in Punkt, ab der linken oberen Ecke der Form.</param>
/// <param name="Fill">norm, none oder eine Abstufung wie darkenLess.</param>
/// <param name="HasLine">Ob die Linie der Form auch diesen Teil umrandet.</param>
internal sealed record Outline(SKPath Path, string Fill, bool HasLine);

/// <summary>
/// Der Umriss einer Form. Office beschreibt alle Formen mit denselben kleinen Formeln (ECMA-376, 20.1.9). Die 187
/// vordefinierten stehen in shapes.xml, frei gezeichnete in der Präsentation.
/// </summary>
internal sealed class Geometry
{
    private const float EmuPerPoint = 12_700;
    private const double DegreesPerUnit = 1 / 60_000.0;
    private const double RadiansPerUnit = Math.PI / 180 / 60_000;
    private const int MaxSteps = 50_000;

    private static readonly Lazy<Dictionary<string, XElement>> Presets = new(() =>
        Xml.Parse(Resource.Read("shapes.xml")).Elements().ToDictionary(shape => shape.Get("name")!));

    private readonly Dictionary<string, double> _values = [];
    private readonly double _width;
    private readonly double _height;

    /// <param name="node">a:prstGeom, a:custGeom oder nichts für ein Rechteck.</param>
    /// <param name="width">Breite in Punkt.</param>
    /// <param name="height">Höhe in Punkt.</param>
    public Geometry(XElement? node, float width, float height)
    {
        (_width, _height) = (width * EmuPerPoint, height * EmuPerPoint);
        Prepare();
        var shape = node?.Name.LocalName == "custGeom" ? node : Presets.Value.GetValueOrDefault(node?.Get("prst") ?? "rect") ?? Presets.Value["rect"];
        foreach (var guide in new[] { shape.Element(Ns.A + "avLst"), node?.Element(Ns.A + "avLst"), shape.Element(Ns.A + "gdLst") }.SelectMany(list => list?.Elements() ?? []).Take(MaxSteps))
        {
            _values[guide.Get("name") ?? ""] = Calculate((guide.Get("fmla") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries));
        }

        Outlines = [.. (shape.Element(Ns.A + "pathLst")?.Elements() ?? []).Select(Draw)];
        TextArea = shape.Element(Ns.A + "rect") is { } area
            ? new SKRect(Points(area, "l"), Points(area, "t"), Points(area, "r"), Points(area, "b"))
            : new SKRect(0, 0, width, height);
    }

    public IReadOnlyList<Outline> Outlines { get; }

    /// <summary>Wo der Text der Form steht, noch ohne Innenabstand.</summary>
    public SKRect TextArea { get; }

    private float Points(XElement area, string side) => (float)(Value(area.Get(side)) / EmuPerPoint);

    private void Prepare()
    {
        var (shorter, longer) = (Math.Min(_width, _height), Math.Max(_width, _height));
        foreach (var (name, value) in new (string, double)[]
        {
            ("l", 0), ("t", 0), ("r", _width), ("b", _height), ("w", _width), ("h", _height), ("hc", _width / 2), ("vc", _height / 2), ("ss", shorter), ("ls", longer),
            ("cd2", 10_800_000), ("cd4", 5_400_000), ("cd8", 2_700_000), ("3cd4", 16_200_000), ("3cd8", 8_100_000), ("5cd8", 13_500_000), ("7cd8", 18_900_000),
        })
        {
            _values[name] = value;
        }

        foreach (var part in new[] { 2, 3, 4, 5, 6, 8, 10, 12, 16, 32 })
        {
            _values[$"wd{part}"] = _width / part;
            _values[$"hd{part}"] = _height / part;
            _values[$"ssd{part}"] = shorter / part;
        }
    }

    private double Value(string? text) =>
        text is null ? 0
        : _values.TryGetValue(text, out var known) ? known
        : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private double Calculate(string[] formula)
    {
        double At(int index) => Value(formula.ElementAtOrDefault(index));
        var (x, y, z) = (At(1), At(2), At(3));
        var result = formula.FirstOrDefault() switch
        {
            "*/" => z == 0 ? 0 : x * y / z,
            "+-" => x + y - z,
            "+/" => z == 0 ? 0 : (x + y) / z,
            "?:" => x > 0 ? y : z,
            "abs" => Math.Abs(x),
            "at2" => Math.Atan2(y, x) / RadiansPerUnit,
            "cat2" => x * Math.Cos(Math.Atan2(z, y)),
            "cos" => x * Math.Cos(y * RadiansPerUnit),
            "max" => Math.Max(x, y),
            "min" => Math.Min(x, y),
            "mod" => Math.Sqrt((x * x) + (y * y) + (z * z)),
            "pin" => y < x ? x : y > z ? z : y,
            "sat2" => x * Math.Sin(Math.Atan2(z, y)),
            "sin" => x * Math.Sin(y * RadiansPerUnit),
            "sqrt" => Math.Sqrt(Math.Max(x, 0)),
            "tan" => x * Math.Tan(y * RadiansPerUnit),
            _ => x,
        };
        return double.IsFinite(result) ? result : 0;
    }

    private Outline Draw(XElement node)
    {
        // Manche Formen rechnen in eigenen Einheiten, die auf die Größe der Form gestreckt werden.
        var (ownWidth, ownHeight) = (node.Long("w"), node.Long("h"));
        var (scaleX, scaleY) = (ownWidth > 0 ? _width / ownWidth : 1, ownHeight > 0 ? _height / ownHeight : 1);
        using var builder = new SKPathBuilder();
        var (x, y) = (0.0, 0.0);

        SKPoint Point(double left, double top) => new((float)(left * scaleX / EmuPerPoint), (float)(top * scaleY / EmuPerPoint));
        foreach (var step in node.Elements().Take(MaxSteps))
        {
            var points = step.Elements(Ns.A + "pt").Select(point => (X: Value(point.Get("x")), Y: Value(point.Get("y")))).ToList();
            var ends = points.ConvertAll(point => Point(point.X, point.Y));
            switch (step.Name.LocalName)
            {
                case "moveTo" when ends.Count == 1:
                    builder.MoveTo(ends[0]);
                    break;
                case "lnTo" when ends.Count == 1:
                    builder.LineTo(ends[0]);
                    break;
                case "cubicBezTo" when ends.Count == 3:
                    builder.CubicTo(ends[0], ends[1], ends[2]);
                    break;
                case "quadBezTo" when ends.Count == 2:
                    builder.QuadTo(ends[0], ends[1]);
                    break;
                case "arcTo":
                    (x, y) = Arc(step, x, y, builder, Point);
                    continue;
                case "close":
                    builder.Close();
                    continue;
                default:
                    continue;
            }

            (x, y) = points[^1];
        }

        return new Outline(builder.Detach(), node.Get("fill") ?? "norm", node.Flag("stroke", fallback: true));
    }

    /// <summary>Ein Ellipsenbogen ab dem letzten Punkt. Liefert seinen Endpunkt.</summary>
    private (double X, double Y) Arc(XElement step, double x, double y, SKPathBuilder builder, Func<double, double, SKPoint> point)
    {
        var (radiusX, radiusY) = (Math.Abs(Value(step.Get("wR"))), Math.Abs(Value(step.Get("hR"))));
        var start = Value(step.Get("stAng")) * DegreesPerUnit;
        var sweep = Math.Clamp(Value(step.Get("swAng")) * DegreesPerUnit, -360, 360);

        // Office misst den Winkel zum Punkt auf der Ellipse, Skia den auf dem Kreis, aus dem sie durch Strecken entsteht.
        double OnCircle(double angle)
        {
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            var found = Math.Atan2(radiusX * sin, radiusY * cos) * 180 / Math.PI;
            return found + (Math.Round((angle - found) / 360) * 360);
        }

        if (radiusX == 0 || radiusY == 0 || sweep == 0)
        {
            return (x, y);
        }

        var (first, last) = (OnCircle(start), OnCircle(start + sweep));
        var (sinStart, cosStart) = Math.SinCos(first * Math.PI / 180);
        var (centerX, centerY) = (x - (radiusX * cosStart), y - (radiusY * sinStart));
        var (corner, opposite) = (point(centerX - radiusX, centerY - radiusY), point(centerX + radiusX, centerY + radiusY));
        // Einen vollen Kreis zeichnet Skia nur in zwei Hälften.
        var half = (float)((last - first) / 2);
        builder.ArcTo(new SKRect(corner.X, corner.Y, opposite.X, opposite.Y), (float)first, half, false);
        builder.ArcTo(new SKRect(corner.X, corner.Y, opposite.X, opposite.Y), (float)first + half, half, false);
        var (sinEnd, cosEnd) = Math.SinCos(last * Math.PI / 180);
        return (centerX + (radiusX * cosEnd), centerY + (radiusY * sinEnd));
    }
}

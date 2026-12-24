using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>
/// Zeichnet Säulen-, Balken-, Linien-, Flächen-, Kreis-, Ring-, Punkt- und Blasendiagramme aus den gespeicherten Werten.
/// Die genaue Lage von Titel, Legende und Beschriftung wählt PowerPoint etwas anders.
/// </summary>
/// <param name="brush">Füllt Flächen und zieht Linien.</param>
/// <param name="fonts">Schriften des Servers.</param>
/// <param name="style">Aussehen von Text ohne eigene Angaben.</param>
/// <param name="part">Teil des Pakets mit dem Diagramm.</param>
/// <param name="culture">Sprache für Zahlen und Daten.</param>
internal sealed class ChartPainter(Brush brush, FontBook fonts, TextStyle style, string part, CultureInfo culture)
{
    private const float EmuPerPoint = 12_700;
    private const float Gap = 6;

    private static readonly SKColor Gray = new(0x86, 0x86, 0x86);
    private static readonly HashSet<string> Drawable =
        ["barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart", "ofPieChart", "doughnutChart", "scatterChart", "bubbleChart"];

    private readonly SKCanvas _canvas = brush.Canvas;
    private XElement? _texts;

    /// <summary>Zeichnet das Diagramm ab der linken oberen Ecke. Bei einer unbekannten Art geschieht nichts.</summary>
    public bool Draw(XElement root, SKSize size)
    {
        var chart = root.Element(Ns.C + "chart");
        var area = chart?.Element(Ns.C + "plotArea");
        var plots = area?.Elements().Where(node => Drawable.Contains(node.Name.LocalName)).ToList() ?? [];
        if (plots.Count == 0 || size.Width < 1 || size.Height < 1)
        {
            return false;
        }

        _texts = root.Element(Ns.C + "txPr");
        var lines = plots.SelectMany(plot => plot.Elements(Ns.C + "ser").Select(node => new ChartLine(plot, node, culture))).OrderBy(line => line.Node.Element(Ns.C + "order").Int("val")).Take(200).ToList();
        var whole = new SKRect(0, 0, size.Width, size.Height);
        Box(whole, root.Element(Ns.C + "spPr"));

        var rest = SKRect.Inflate(whole, -Gap, -Gap);
        rest = Title(chart!, lines, rest);
        rest = Legend(chart!.Element(Ns.C + "legend"), lines, rest, size);
        if (lines.Count == 0 || rest.Width < 10 || rest.Height < 10)
        {
            return true;
        }

        var place = Placed(area!, size);
        if (plots.Exists(plot => IsRound(plot)))
        {
            Round(lines.FindAll(line => IsRound(line.Plot)), place ?? rest);
        }
        else
        {
            Axes(area!, lines, place, rest);
        }

        return true;
    }

    private static bool IsRound(XElement plot) => plot.Name.LocalName is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart";

    private static bool Is(ChartLine line, string kind) => line.Plot.Name.LocalName.StartsWith(kind, StringComparison.Ordinal);

    /// <summary>Eine von Hand festgelegte Lage der Zeichenfläche.</summary>
    private static SKRect? Placed(XElement area, SKSize size)
    {
        var layout = area.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout");
        float? Share(string name) => float.TryParse(layout?.Element(Ns.C + name)?.Get("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var share) && share is >= 0 and <= 1 ? share : null;
        return layout?.Element(Ns.C + "layoutTarget")?.Get("val") == "inner" && Share("x") is { } x && Share("y") is { } y && Share("w") is > 0.05f and var w && Share("h") is > 0.05f and var h
            ? SKRect.Create(x * size.Width, y * size.Height, w * size.Width, h * size.Height)
            : null;
    }

    // Text

    /// <summary>Beschriftung mit dem Aussehen aus c:txPr, sonst dem des ganzen Diagramms.</summary>
    private TextFlow Flow(object content, XElement? look, float width = float.PositiveInfinity, bool isTitle = false)
    {
        var body = content as XElement ?? new XElement(Ns.A + "txBody", new XElement(Ns.A + "p", new XElement(Ns.A + "r", new XElement(Ns.A + "t", content))));
        var usual = Defaults(_texts);
        if (isTitle)
        {
            var size = usual?.Descendants(Ns.A + "defRPr").FirstOrDefault().Int("sz") is > 0 and var known ? known : 1800;
            usual = Defaults(new XElement("x", new XElement(Ns.A + "p", new XElement(Ns.A + "pPr", new XElement(Ns.A + "defRPr", new XAttribute("sz", (int)(size * 1.2)), new XAttribute("b", 1))))));
        }

        IReadOnlyList<XElement> lists = [.. new[] { Defaults(look), usual, Defaults(_texts) }.Concat(style.Lists).OfType<XElement>()];
        return new TextFlow(fonts, body, style with { Lists = lists }, width);
    }

    private static XElement? Defaults(XElement? look) =>
        look?.Descendants(Ns.A + "defRPr").FirstOrDefault() is { } properties ? new XElement(Ns.A + "lstStyle", new XElement(Ns.A + "lvl1pPr", properties)) : null;

    private void Write(TextFlow text, float left, float top) => text.Draw(_canvas, SKRect.Create(left, top, text.Width, text.Height));

    private void WriteTurned(TextFlow text, float middleX, float middleY, float degrees)
    {
        using var _ = new SKAutoCanvasRestore(_canvas);
        _canvas.Translate(middleX, middleY);
        _canvas.RotateDegrees(degrees);
        Write(text, -text.Width / 2, -text.Height / 2);
    }

    /// <summary>Fläche und Rahmen, soweit angegeben.</summary>
    private void Box(SKRect area, XElement? look)
    {
        using var path = Path(builder => builder.AddRect(area));
        brush.Fill(path, Brush.FillIn(look), area, style.Theme, part);
        using var line = look?.Element(Ns.A + "ln") is { } node ? Brush.Line([node], style.Theme) : null;
        if (line is not null)
        {
            _canvas.DrawPath(path, line);
        }
    }

    private static SKPath Path(Action<SKPathBuilder> build)
    {
        using var builder = new SKPathBuilder();
        build(builder);
        return builder.Detach();
    }

    private SKRect Title(XElement chart, List<ChartLine> lines, SKRect rest)
    {
        var title = chart.Element(Ns.C + "title");
        var rich = title?.Element(Ns.C + "tx")?.Element(Ns.C + "rich");
        // Ohne eigenen Text steht dort der Name der einzigen Reihe oder ein Platzhalter, den jemand vergessen hat.
        var usual = lines.Count == 1 ? lines[0].Name : culture.Name == "de-DE" ? "Diagrammtitel" : "Chart Title";
        var name = title is null ? null : title.Element(Ns.C + "tx")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value ?? usual;
        var content = rich is null ? (object?)name : rich;
        if (content is null or "")
        {
            return rest;
        }

        var text = Flow(content, rich ?? title!.Element(Ns.C + "txPr"), rest.Width, isTitle: true);
        Write(text, rest.MidX - (text.Width / 2), rest.Top);
        return title!.Element(Ns.C + "overlay").Flag("val") ? rest : new SKRect(rest.Left, rest.Top + text.Height + Gap, rest.Right, rest.Bottom);
    }

    // Farben

    private SKColor Usual(int index)
    {
        var color = style.Theme.Named($"accent{(index % 6) + 1}");
        return index < 6 ? color : Brush.Mix(color, SKColors.Black, 0.4f);
    }

    /// <summary>Füllt eine Säule, ein Kreisstück oder eine Fläche in der Farbe der Reihe oder des einzelnen Punkts.</summary>
    private void Fill(SKPath path, SKRect area, ChartLine line, int? point, bool varies)
    {
        var own = point is null ? null : line.Node.Elements(Ns.C + "dPt").FirstOrDefault(node => node.Element(Ns.C + "idx").Int("val") == point)?.Element(Ns.C + "spPr");
        var look = line.Node.Element(Ns.C + "spPr");
        if ((Brush.FillIn(own) ?? Brush.FillIn(look)) is { } fill)
        {
            brush.Fill(path, fill, area, style.Theme, part);
        }
        else
        {
            using var paint = new SKPaint { Color = Usual(varies && point is { } index ? index : line.Index), IsAntialias = true };
            _canvas.DrawPath(path, paint);
        }

        using var border = (own?.Element(Ns.A + "ln") ?? look?.Element(Ns.A + "ln")) is { } node ? Brush.Line([node], style.Theme) : null;
        if (border is not null)
        {
            _canvas.DrawPath(path, border);
        }
    }

    private SKColor ColorOf(ChartLine line, int? point = null)
    {
        var look = line.Node.Element(Ns.C + "spPr");
        var own = point is null ? null : line.Node.Elements(Ns.C + "dPt").FirstOrDefault(node => node.Element(Ns.C + "idx").Int("val") == point)?.Element(Ns.C + "spPr");
        var isStroke = Is(line, "line") || Is(line, "scatter");
        var marker = line.Node.Element(Ns.C + "marker")?.Element(Ns.C + "spPr");
        return new[] { Brush.FillIn(own), isStroke ? Brush.FillIn(look?.Element(Ns.A + "ln")) : null, isStroke ? Brush.FillIn(marker) : Brush.FillIn(look) }
            .Select(fill => Brush.Color(fill, style.Theme)).FirstOrDefault(color => color is { Alpha: > 0 }) ?? Usual(point ?? line.Index);
    }

    // Legende

    private SKRect Legend(XElement? legend, List<ChartLine> lines, SKRect rest, SKSize size)
    {
        if (legend is null || lines.Count == 0)
        {
            return rest;
        }

        var hidden = legend.Elements(Ns.C + "legendEntry").Where(node => node.Element(Ns.C + "delete").Flag("val", fallback: node.Element(Ns.C + "delete") is not null)).Select(node => node.Element(Ns.C + "idx").Int("val")).ToHashSet();
        var entries = lines.Count == 1 && Varies(lines[0])
            ? lines[0].Categories.Select((name, index) => (Name: name, Color: ColorOf(lines[0], index), Line: lines[0]))
            : lines.Select(line => (line.Name, Color: ColorOf(line), Line: line));
        var look = legend.Element(Ns.C + "txPr");
        var side = legend.Element(Ns.C + "legendPos")?.Get("val") ?? "r";
        var isRow = side is "b" or "t";
        var items = entries.Where((_, index) => !hidden.Contains(index)).Take(60).Select(entry => (entry.Color, entry.Line, Text: Flow(entry.Name, look, isRow ? rest.Width / 2 : size.Width * 0.35f))).ToList();
        if (items.Count == 0)
        {
            return rest;
        }

        var height = items.Max(item => item.Text.Height);
        var sign = items.Exists(item => Is(item.Line, "line") || Is(item.Line, "scatter")) ? height * 1.6f : height * 0.5f;
        var rows = new List<List<int>> { new() };
        var used = 0f;
        for (var index = 0; index < items.Count; index++)
        {
            var width = sign + 4 + items[index].Text.Width + 14;
            if (!isRow || used + width > rest.Width)
            {
                if (rows[^1].Count > 0)
                {
                    rows.Add([]);
                    used = 0;
                }
            }

            rows[^1].Add(index);
            used += width;
        }

        float Width(List<int> row) => row.Sum(index => sign + 4 + items[index].Text.Width + 14) - 14;
        var total = new SKSize(rows.Max(Width), rows.Count * height);
        var (left, top) = side switch
        {
            "b" => (rest.MidX, rest.Bottom - total.Height),
            "t" => (rest.MidX, rest.Top),
            "l" => (rest.Left, rest.MidY - (total.Height / 2)),
            "tr" => (rest.Right - total.Width, rest.Top),
            _ => (rest.Right - total.Width, rest.MidY - (total.Height / 2)),
        };
        foreach (var (number, row) in rows.Index())
        {
            var x = isRow ? left - (Width(row) / 2) : left;
            foreach (var (color, line, text) in row.Select(index => items[index]))
            {
                var middle = top + (number * height) + (height / 2);
                using var paint = new SKPaint { Color = color, IsAntialias = true, StrokeWidth = 2 };
                if (Is(line, "line") || Is(line, "scatter"))
                {
                    if (HasStroke(line))
                    {
                        _canvas.DrawLine(x, middle, x + sign, middle, paint);
                    }

                    if (HasMarkers(line))
                    {
                        _canvas.DrawCircle(x + (sign / 2), middle, height * 0.17f, paint);
                    }
                }
                else
                {
                    var half = height * 0.22f;
                    _canvas.DrawRect(new SKRect(x + (sign / 2) - half, middle - half, x + (sign / 2) + half, middle + half), paint);
                }

                Write(text, x + sign + 4, top + (number * height));
                x += sign + 4 + text.Width + 14;
            }
        }

        return legend.Element(Ns.C + "overlay").Flag("val")
            ? rest
            : side switch
            {
                "b" => new SKRect(rest.Left, rest.Top, rest.Right, rest.Bottom - total.Height - Gap),
                "t" => new SKRect(rest.Left, rest.Top + total.Height + Gap, rest.Right, rest.Bottom),
                "l" => new SKRect(rest.Left + total.Width + (2 * Gap), rest.Top, rest.Right, rest.Bottom),
                _ => new SKRect(rest.Left, rest.Top, rest.Right - total.Width - (2 * Gap), rest.Bottom),
            };
    }

    /// <summary>Ob jeder Punkt der Reihe eine eigene Farbe bekommt, z. B. im Kreisdiagramm.</summary>
    private static bool Varies(ChartLine line) => line.Plot.Element(Ns.C + "varyColors") is { } node ? node.Flag("val", fallback: true) : IsRound(line.Plot);

    private static bool HasStroke(ChartLine line) =>
        Brush.FillIn(line.Node.Element(Ns.C + "spPr")?.Element(Ns.A + "ln"))?.Name.LocalName != "noFill"
        && !(Is(line, "scatter") && line.Plot.Element(Ns.C + "scatterStyle")?.Get("val") is "marker" or "none");

    private static bool HasMarkers(ChartLine line) => line.Node.Element(Ns.C + "marker")?.Element(Ns.C + "symbol")?.Get("val") is { } symbol
        ? symbol != "none"
        : Is(line, "scatter") || (Is(line, "line") && line.Plot.Element(Ns.C + "marker").Flag("val", fallback: line.Plot.Element(Ns.C + "marker") is not null));

    // Beschriftung der Werte

    private string? Label(ChartLine line, int point, double value, double total)
    {
        var labels = line.Node.Element(Ns.C + "dLbls") ?? line.Plot.Element(Ns.C + "dLbls");
        var own = labels?.Elements(Ns.C + "dLbl").FirstOrDefault(node => node.Element(Ns.C + "idx").Int("val") == point);
        if (labels is null || own?.Element(Ns.C + "delete") is not null || labels.Element(Ns.C + "delete").Flag("val"))
        {
            return null;
        }

        bool Shows(string name) => (own?.Element(Ns.C + name) ?? labels.Element(Ns.C + name)).Flag("val");
        var format = (own?.Element(Ns.C + "numFmt") ?? labels.Element(Ns.C + "numFmt")) is { } node && !node.Flag("sourceLinked") ? node.Get("formatCode") : null;
        string?[] texts =
        [
            Shows("showSerName") ? line.Name : null,
            Shows("showCatName") ? line.Categories.ElementAtOrDefault(point) : null,
            Shows("showVal") ? line.Show(value, format ?? line.Format) : null,
            Shows("showPercent") && total != 0 ? line.Show(value / total, format is not null && format.Contains('%', StringComparison.Ordinal) ? format : "0%") : null,
        ];
        return string.Join(labels.Element(Ns.C + "separator")?.Value ?? "; ", texts.Where(text => !string.IsNullOrEmpty(text))) is { Length: > 0 } result ? result : null;
    }

    private static XElement? LabelLook(ChartLine line) => (line.Node.Element(Ns.C + "dLbls") ?? line.Plot.Element(Ns.C + "dLbls"))?.Element(Ns.C + "txPr");

    private static string? LabelPlace(ChartLine line) => (line.Node.Element(Ns.C + "dLbls") ?? line.Plot.Element(Ns.C + "dLbls"))?.Element(Ns.C + "dLblPos")?.Get("val");

    // Kreis und Ring

    private void Round(List<ChartLine> lines, SKRect area)
    {
        var isRing = Is(lines[0], "doughnut");
        var needsRim = !isRing && LabelPlace(lines[0]) is "outEnd";
        var radius = Math.Min(area.Width, area.Height) / 2 * (needsRim ? 0.8f : 0.96f);
        var center = new SKPoint(area.MidX, area.MidY);
        var hole = isRing ? radius * Math.Clamp(lines[0].Plot.Element(Ns.C + "holeSize").Int("val", 50), 10, 90) / 100 : 0;
        // Ein Kreisdiagramm zeigt nur seine erste Reihe, ein Ringdiagramm alle.
        var rings = isRing ? lines : lines[..1];
        var width = (radius - hole) / rings.Count;
        foreach (var (number, line) in rings.Index())
        {
            var (inner, outer) = (hole + (number * width), hole + ((number + 1) * width));
            var total = line.Values.Sum(value => Math.Abs(value ?? 0));
            var angle = line.Plot.Element(Ns.C + "firstSliceAng").Int("val") - 90f;
            var labels = new List<(TextFlow Text, SKPoint At)>();
            foreach (var (point, value) in line.Values.Index())
            {
                var sweep = total == 0 ? 0 : (float)(Math.Abs(value ?? 0) / total * 360);
                if (sweep <= 0)
                {
                    continue;
                }

                using var path = Slice(center, inner, outer, angle, Math.Min(sweep, 359.99f));
                Fill(path, SKRect.Create(center.X - outer, center.Y - outer, 2 * outer, 2 * outer), line, point, varies: true);
                if (Label(line, point, value!.Value, total) is { } label)
                {
                    var text = Flow(label, LabelLook(line), radius);
                    var isSmall = !isRing && sweep < 25;
                    var distance = needsRim || isSmall ? outer + (text.Height * 0.6f) : isRing ? (inner + outer) / 2 : outer * 0.65f;
                    var (sin, cos) = MathF.SinCos((angle + (sweep / 2)) * MathF.PI / 180);
                    labels.Add((text, new SKPoint(center.X + (cos * (distance + (needsRim || isSmall ? text.Width / 2 * Math.Abs(cos) : 0))), center.Y + (sin * distance))));
                }

                angle += sweep;
            }

            labels.ForEach(label => Write(label.Text, label.At.X - (label.Text.Width / 2), label.At.Y - (label.Text.Height / 2)));
        }
    }

    private static SKPath Slice(SKPoint center, float inner, float outer, float angle, float sweep) => Path(builder =>
    {
        SKRect Circle(float radius) => new(center.X - radius, center.Y - radius, center.X + radius, center.Y + radius);
        if (inner > 0)
        {
            builder.ArcTo(Circle(inner), angle + sweep, -sweep, true);
        }
        else
        {
            builder.MoveTo(center);
        }

        builder.ArcTo(Circle(outer), angle, sweep, false);
        builder.Close();
    });

    // Diagramme mit Achsen

    private void Axes(XElement area, List<ChartLine> lines, SKRect? place, SKRect rest)
    {
        var axes = area.Elements().Where(node => node.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToDictionary(node => node.Element(Ns.C + "axId")?.Get("val") ?? "", node => node);
        XElement? Axis(ChartLine line, bool isValue)
        {
            var own = line.Plot.Elements(Ns.C + "axId").Select(node => axes.GetValueOrDefault(node.Get("val") ?? "")).OfType<XElement>().ToList();
            // Punktdiagramme haben zwei Wertachsen, die waagerechte steht zuerst.
            return isValue ? own.LastOrDefault(node => node.Name.LocalName == "valAx") : own.FirstOrDefault(node => node.Name.LocalName != "valAx") ?? own.FirstOrDefault();
        }

        var isLying = lines.Exists(line => Is(line, "bar") && line.Plot.Element(Ns.C + "barDir")?.Get("val") == "bar");
        var isScatter = lines.TrueForAll(line => Is(line, "scatter") || Is(line, "bubble"));
        lines = isScatter ? lines : lines.FindAll(line => !Is(line, "scatter") && !Is(line, "bubble"));
        var count = Math.Max(lines.Max(line => Math.Max(line.Values.Count, line.Categories.Count)), 1);
        var names = lines.Select(line => line.Categories).FirstOrDefault(list => list.Count > 0) ?? [.. Enumerable.Range(1, count).Select(number => number.ToString(culture))];

        var groups = lines.GroupBy(line => Axis(line, isValue: true)).Select(group => new ValueAxis(group.Key, [.. group])).ToList();
        var bottom = Axis(lines[0], isValue: false);
        foreach (var group in groups)
        {
            group.Stack(count);
            var size = Flow("0", group.Node?.Element(Ns.C + "txPr")).Height;
            group.Scale = Scale.For(group.Node, group.Reach, group.Lines.Exists(line => Is(line, "bar") || Is(line, "area")), (int)Math.Clamp((isLying ? rest.Width / 5 : rest.Height * 0.8f) / size, 2, 10));
            if (group.IsPercent)
            {
                group.Scale = group.Scale with { Low = Math.Max(group.Scale.Low, -1), High = Math.Min(group.Scale.High, 1) };
            }
        }

        var across = isScatter
            ? Scale.For(bottom, [.. lines.SelectMany(line => line.Across.Count > 0 ? line.Across.OfType<double>() : Enumerable.Range(1, line.Values.Count).Select(number => (double)number))], fromZero: false, (int)Math.Clamp(rest.Width / 50, 2, 10))
            : null;
        var nameTexts = across is null
            ? names.Take(count).ToList()
            : across.Marks().Select(mark => lines[0].Show(mark, FormatOf(bottom, lines[0].Node.Element(Ns.C + "xVal")?.Descendants(Ns.C + "formatCode").FirstOrDefault()?.Value))).ToList();
        var plot = place ?? Frame(rest, groups, bottom, nameTexts, isLying, across is not null);
        Box(plot, area.Element(Ns.C + "spPr"));

        var grid = new Grid(plot, count, isLying, across, IsTurned(bottom), IsTurned(groups[0].Node))
        {
            StartsAtEdge = count > 1 && !lines.Exists(line => Is(line, "bar")) && groups[0].Node?.Element(Ns.C + "crossBetween")?.Get("val") == "midCat",
        };
        foreach (var (index, group) in groups.Index())
        {
            ValueMarks(grid, group, index);
        }

        NameMarks(grid, bottom, nameTexts, groups[0].Scale);
        using (new SKAutoCanvasRestore(_canvas))
        {
            // Bei festen Grenzen dürfen Werte außerhalb nicht über den Rand laufen.
            _canvas.ClipRect(SKRect.Inflate(plot, 4, 4));
            foreach (var group in groups)
            {
                Areas(grid, group, count);
                Bars(grid, group, count);
                Strokes(grid, group);
            }
        }

        groups.ForEach(group => Labels(grid, group));
        AxisTitles(plot, groups, bottom, isLying);
    }

    private static bool IsTurned(XElement? axis) => axis?.Element(Ns.C + "scaling")?.Element(Ns.C + "orientation")?.Get("val") == "maxMin";

    private static bool IsShown(XElement? axis) => axis is not null && !axis.Element(Ns.C + "delete").Flag("val") && axis.Element(Ns.C + "tickLblPos")?.Get("val") != "none";

    private static string? FormatOf(XElement? axis, string? source) =>
        axis?.Element(Ns.C + "numFmt") is { } node && !(node.Flag("sourceLinked") && source is not null) ? node.Get("formatCode") : source;

    private static string ValueText(ValueAxis axis, double value) =>
        axis.Lines[0].Show(value, axis.IsPercent ? "0%" : FormatOf(axis.Node, axis.Lines[0].Format));

    /// <summary>Platz für die Zeichenfläche, wenn Beschriftungen und Titel der Achsen abgezogen sind.</summary>
    private SKRect Frame(SKRect rest, List<ValueAxis> groups, XElement? bottom, List<string> names, bool isLying, bool isScatter)
    {
        var (left, top, right, low) = (rest.Left, rest.Top + 4, rest.Right - 4, rest.Bottom);
        foreach (var (index, group) in groups.Index().Where(entry => IsShown(entry.Item.Node)))
        {
            var texts = group.Scale.Marks().Select(mark => Flow(ValueText(group, mark), group.Node!.Element(Ns.C + "txPr"))).ToList();
            var title = AxisTitle(group.Node)?.Height + 2 ?? 0;
            if (isLying)
            {
                low -= texts.Max(text => text.Height) + title + 2;
                right -= texts[^1].Width / 2;
            }
            else if (index == 0)
            {
                left += texts.Max(text => text.Width) + title + Gap;
            }
            else
            {
                right -= texts.Max(text => text.Width) + title + Gap;
            }
        }

        if (IsShown(bottom))
        {
            var look = bottom!.Element(Ns.C + "txPr");
            var title = AxisTitle(bottom)?.Height + 2 ?? 0;
            if (isLying)
            {
                left += names.Select(name => Flow(name, look, rest.Width * 0.35f).Width).DefaultIfEmpty().Max() + title + Gap;
            }
            else
            {
                var band = (right - left) / Math.Max(names.Count, 1);
                var isSlanted = !isScatter && IsSlanted(names, look, band);
                low -= (isSlanted
                    ? Math.Min(names.Max(name => Flow(name, look).Width) * 0.71f, rest.Height * 0.4f) + 6
                    : names.Select(name => Flow(name, look, isScatter ? float.PositiveInfinity : band).Height).DefaultIfEmpty().Max()) + title + 4;
            }
        }

        return new SKRect(left, top, Math.Max(right, left + 10), Math.Max(low, top + 10));
    }

    /// <summary>Lange Rubriken stehen schräg, wenn ein Wort nicht in seine Spalte passt.</summary>
    private bool IsSlanted(List<string> names, XElement? look, float band) =>
        names.Exists(name => name.Split(' ', '-').Any(word => word.Length > 0 && Flow(word, look).Width > band));

    private TextFlow? AxisTitle(XElement? axis) =>
        axis?.Element(Ns.C + "title")?.Element(Ns.C + "tx")?.Element(Ns.C + "rich") is { } rich && !axis.Element(Ns.C + "delete").Flag("val") ? Flow(rich, rich) : null;

    private void AxisTitles(SKRect plot, List<ValueAxis> groups, XElement? bottom, bool isLying)
    {
        var (below, beside) = isLying ? (groups[0].Node, bottom) : (bottom, groups[0].Node);
        if (AxisTitle(below) is { } low)
        {
            Write(low, plot.MidX - (low.Width / 2), _lowest + 2);
        }

        if (AxisTitle(beside) is { } side)
        {
            WriteTurned(side, _leftmost - (side.Height / 2) - 2, plot.MidY, -90);
        }

        if (!isLying && groups.Count > 1 && AxisTitle(groups[1].Node) is { } other)
        {
            WriteTurned(other, _rightmost + (other.Height / 2) + 2, plot.MidY, -90);
        }
    }

    // Äußerste Kanten der Beschriftungen, daran schließen die Titel der Achsen an.
    private float _lowest;
    private float _leftmost;
    private float _rightmost;

    private void Line(XElement? look, SKPoint from, SKPoint to, bool isUsual = true)
    {
        using var paint = look?.Element(Ns.A + "ln") is { } node && Brush.FillIn(node) is not null
            ? Brush.Line([node], style.Theme)
            : isUsual ? new SKPaint { Color = Gray, StrokeWidth = 0.75f, IsAntialias = true } : null;
        if (paint is not null)
        {
            _canvas.DrawLine(from, to, paint);
        }
    }

    private void ValueMarks(Grid grid, ValueAxis axis, int index)
    {
        var plot = grid.Plot;
        if (index == 0)
        {
            (_lowest, _leftmost, _rightmost) = (plot.Bottom, plot.Left, plot.Right);
        }

        var lines = axis.Node?.Element(Ns.C + "majorGridlines");
        foreach (var mark in axis.Scale.Marks())
        {
            var at = grid.Value(axis.Scale.At(mark));
            if (lines is not null)
            {
                Line(lines.Element(Ns.C + "spPr"), grid.IsLying ? new(at, plot.Top) : new(plot.Left, at), grid.IsLying ? new(at, plot.Bottom) : new(plot.Right, at));
            }

            if (!IsShown(axis.Node))
            {
                continue;
            }

            var text = Flow(ValueText(axis, mark), axis.Node!.Element(Ns.C + "txPr"));
            if (grid.IsLying)
            {
                Write(text, at - (text.Width / 2), plot.Bottom + 2);
                _lowest = Math.Max(_lowest, plot.Bottom + 2 + text.Height);
            }
            else if (index == 0)
            {
                Write(text, plot.Left - text.Width - Gap, at - (text.Height / 2));
                _leftmost = Math.Min(_leftmost, plot.Left - text.Width - Gap);
            }
            else
            {
                Write(text, plot.Right + Gap, at - (text.Height / 2));
                _rightmost = Math.Max(_rightmost, plot.Right + Gap + text.Width);
            }
        }

        if (axis.Node is not null && !axis.Node.Element(Ns.C + "delete").Flag("val"))
        {
            var x = index == 0 ? plot.Left : plot.Right;
            Line(axis.Node.Element(Ns.C + "spPr"), grid.IsLying ? new(plot.Left, plot.Bottom) : new(x, plot.Top), grid.IsLying ? new(plot.Right, plot.Bottom) : new(x, plot.Bottom));
        }
    }

    private void NameMarks(Grid grid, XElement? axis, List<string> names, Scale scale)
    {
        var plot = grid.Plot;
        var zero = grid.Value(Math.Clamp(scale.At(0), 0, 1));
        // Neben der Nulllinie laufen Beschriftungen bei negativen Werten in die Säulen, so wie in PowerPoint auch.
        var foot = axis?.Element(Ns.C + "tickLblPos")?.Get("val") is "low" or "high" ? (grid.IsLying ? plot.Left : plot.Bottom) : zero;
        if (axis is null || axis.Element(Ns.C + "delete").Flag("val"))
        {
            return;
        }

        Line(axis.Element(Ns.C + "spPr"), grid.IsLying ? new(zero, plot.Top) : new(plot.Left, zero), grid.IsLying ? new(zero, plot.Bottom) : new(plot.Right, zero));
        if (!IsShown(axis))
        {
            return;
        }

        var look = axis.Element(Ns.C + "txPr");
        var band = grid.Band;
        var isSlanted = !grid.IsLying && grid.Across is null && IsSlanted(names, look, band);
        var height = Flow("0", look).Height;
        // Zu eng stehende Beschriftungen lässt auch PowerPoint aus.
        var every = grid.Across is not null ? 1 : Math.Max((int)Math.Ceiling(height / Math.Max(band, 0.1f)), 1);
        var marks = grid.Across?.Marks().ToList();
        for (var index = 0; index < names.Count; index += every)
        {
            var at = marks is null ? grid.Name(index) : grid.Along(marks[index]);
            if (grid.IsLying)
            {
                var side = Flow(names[index], look, (plot.Right - plot.Left) * 0.6f);
                Write(side, foot - side.Width - Gap, at - (side.Height / 2));
                _leftmost = Math.Min(_leftmost, foot - side.Width - Gap);
            }
            else if (isSlanted)
            {
                var text = Flow(names[index], look);
                using var _ = new SKAutoCanvasRestore(_canvas);
                _canvas.Translate(at, foot + 4);
                _canvas.RotateDegrees(-45);
                Write(text, -text.Width, 0);
                _lowest = Math.Max(_lowest, foot + 8 + (text.Width * 0.71f));
            }
            else
            {
                var text = Flow(names[index], look, marks is null ? band * every : float.PositiveInfinity);
                Write(text, at - (text.Width / 2), foot + 3);
                _lowest = Math.Max(_lowest, foot + 3 + text.Height);
            }
        }
    }

    private void Areas(Grid grid, ValueAxis axis, int count)
    {
        foreach (var line in axis.Lines.Where(line => Is(line, "area")))
        {
            var spans = axis.Spans[line];
            using var path = Path(builder => builder.AddPoly(
                [.. Enumerable.Range(0, count).Select(index => grid.Point(index, axis.Scale.At(spans[index].To))), .. Enumerable.Range(0, count).Reverse().Select(index => grid.Point(index, axis.Scale.At(spans[index].From)))]));
            Fill(path, grid.Plot, line, null, varies: false);
            foreach (var (index, (from, to)) in spans.Index())
            {
                axis.Places[(line, index)] = SKRect.Create(grid.Point(index, axis.Scale.At((from + to) / 2)), SKSize.Empty);
            }
        }
    }

    private void Bars(Grid grid, ValueAxis axis, int count)
    {
        var bars = axis.Lines.FindAll(line => Is(line, "bar"));
        if (bars.Count == 0)
        {
            return;
        }

        var plot = bars[0].Plot;
        var isStacked = ValueAxis.IsStacked(bars[0]);
        var columns = isStacked ? 1 : bars.Count;
        var overlap = isStacked ? 0 : Math.Clamp(plot.Element(Ns.C + "overlap").Int("val"), -100, 100) / 100f;
        var gap = Math.Clamp(plot.Element(Ns.C + "gapWidth").Int("val", 150), 0, 500) / 100f;
        var width = grid.Band / (columns - ((columns - 1) * overlap) + gap);
        foreach (var (number, line) in bars.Index())
        {
            var varies = bars.Count == 1 && Varies(line) && plot.Element(Ns.C + "varyColors") is not null;
            for (var index = 0; index < count; index++)
            {
                var (from, to) = axis.Spans[line][index];
                if (from == to)
                {
                    continue;
                }

                var side = (isStacked ? 0 : number) * width * (1 - overlap);
                var start = grid.Name(index) + ((grid.IsNameTurned != grid.IsLying ? -1 : 1) * (side + (width / 2) - ((grid.Band - (gap * width)) / 2))) - (width / 2);
                var (low, high) = (grid.Value(axis.Scale.At(from)), grid.Value(axis.Scale.At(to)));
                var bar = grid.IsLying
                    ? new SKRect(Math.Min(low, high), start, Math.Max(low, high), start + width)
                    : new SKRect(start, Math.Min(low, high), start + width, Math.Max(low, high));
                axis.Places[(line, index)] = bar;
                using var path = Path(builder => builder.AddRect(bar));
                Fill(path, bar, line, index, varies);
            }
        }
    }

    private void Strokes(Grid grid, ValueAxis axis)
    {
        foreach (var line in axis.Lines.Where(line => Is(line, "line") || Is(line, "scatter") || Is(line, "bubble")))
        {
            var points = new List<(int Index, SKPoint At)>();
            for (var index = 0; index < line.Values.Count; index++)
            {
                if (line.Values[index] is not { } value)
                {
                    continue;
                }

                var height = axis.Scale.At(Is(line, "line") ? axis.Spans[line][index].To : value);
                points.Add((index, grid.Across is null ? grid.Point(index, height) : new SKPoint(grid.Along(line.Across.ElementAtOrDefault(index) ?? index + 1), grid.Value(height))));
            }

            if (Is(line, "bubble"))
            {
                var largest = line.Sizes.Select(size => Math.Abs(size ?? 0)).DefaultIfEmpty(1).Max();
                foreach (var (index, at) in points)
                {
                    var radius = Math.Min(grid.Plot.Width, grid.Plot.Height) / 8 * (float)Math.Sqrt(largest == 0 ? 1 : Math.Abs(line.Sizes.ElementAtOrDefault(index) ?? 0) / largest);
                    using var path = Path(builder => builder.AddCircle(at.X, at.Y, radius));
                    Fill(path, path.Bounds, line, index, varies: false);
                    axis.Places[(line, index)] = path.Bounds;
                }

                continue;
            }

            var color = ColorOf(line);
            var node = line.Node.Element(Ns.C + "spPr")?.Element(Ns.A + "ln");
            using var stroke = HasStroke(line) ? (node is not null && Brush.FillIn(node) is not null ? Brush.Line([node], style.Theme) : new SKPaint { Color = color, StrokeWidth = Math.Clamp(node.Long("w", 28_575) / EmuPerPoint, 0.5f, 50), IsStroke = true, IsAntialias = true, StrokeJoin = SKStrokeJoin.Round }) : null;
            if (stroke is not null)
            {
                using var path = Path(builder =>
                {
                    foreach (var (number, (index, at)) in points.Index())
                    {
                        // Fehlende Werte lassen eine Lücke.
                        if (number == 0 || (points[number - 1].Index != index - 1 && Is(line, "line")))
                        {
                            builder.MoveTo(at);
                        }
                        else
                        {
                            builder.LineTo(at);
                        }
                    }
                });
                _canvas.DrawPath(path, stroke);
            }

            var size = Math.Clamp(line.Node.Element(Ns.C + "marker")?.Element(Ns.C + "size").Int("val", 5) ?? 5, 2, 72) / 2f;
            var isSquare = line.Node.Element(Ns.C + "marker")?.Element(Ns.C + "symbol")?.Get("val") == "square";
            using var fill = new SKPaint { Color = Brush.Color(Brush.FillIn(line.Node.Element(Ns.C + "marker")?.Element(Ns.C + "spPr")), style.Theme) ?? color, IsAntialias = true };
            foreach (var (index, at) in points)
            {
                axis.Places[(line, index)] = SKRect.Create(at.X - size, at.Y - size, 2 * size, 2 * size);
                if (HasMarkers(line) && isSquare)
                {
                    _canvas.DrawRect(axis.Places[(line, index)], fill);
                }
                else if (HasMarkers(line))
                {
                    _canvas.DrawCircle(at, size, fill);
                }
            }
        }
    }

    private void Labels(Grid grid, ValueAxis axis)
    {
        foreach (var ((line, index), area) in axis.Places)
        {
            var value = line.Values.ElementAtOrDefault(index) ?? 0;
            if (Label(line, index, value, 0) is not { } label)
            {
                continue;
            }

            var text = Flow(label, LabelLook(line));
            var isBar = Is(line, "bar");
            var place = LabelPlace(line) ?? (isBar ? (ValueAxis.IsStacked(line) ? "ctr" : "outEnd") : Is(line, "bubble") || Is(line, "area") ? "ctr" : "t");
            var isDown = value < 0;
            var (x, y) = (area.MidX, area.MidY);
            if (place is "outEnd" or "t" or "r" or "b" or "l" || !isBar)
            {
                (x, y) = place switch
                {
                    "ctr" => (x, y),
                    "outEnd" when grid.IsLying => (isDown ? area.Left - (text.Width / 2) - 3 : area.Right + (text.Width / 2) + 3, y),
                    "r" => (area.Right + (text.Width / 2) + 3, y),
                    "l" => (area.Left - (text.Width / 2) - 3, y),
                    "b" => (x, area.Bottom + (text.Height / 2) + 1),
                    _ => (x, isDown && isBar ? area.Bottom + (text.Height / 2) + 1 : area.Top - (text.Height / 2) - 1),
                };
            }
            else if (place is "inEnd" or "inBase")
            {
                var isStart = (place == "inBase") != isDown;
                (x, y) = grid.IsLying
                    ? (isStart ? area.Left + (text.Width / 2) + 3 : area.Right - (text.Width / 2) - 3, y)
                    : (x, isStart ? area.Bottom - (text.Height / 2) - 1 : area.Top + (text.Height / 2) + 1);
            }

            Write(text, x - (text.Width / 2), y - (text.Height / 2));
        }
    }

    /// <summary>Rechnet Rubriken und Werte in Punkte der Zeichenfläche um.</summary>
    private sealed record Grid(SKRect Plot, int Count, bool IsLying, Scale? Across, bool IsNameTurned, bool IsValueTurned)
    {
        /// <summary>Ob die erste Rubrik am Rand der Zeichenfläche steht und nicht in der Mitte ihrer Spalte.</summary>
        public bool StartsAtEdge { get; init; }

        public float Band => (IsLying ? Plot.Height : Plot.Width) / (StartsAtEdge ? Count - 1 : Count);

        /// <summary>Lage eines Werts (0 bis 1) auf der Wertachse.</summary>
        public float Value(float share)
        {
            share = IsValueTurned ? 1 - share : share;
            return IsLying ? Plot.Left + (share * Plot.Width) : Plot.Bottom - (share * Plot.Height);
        }

        /// <summary>Mitte einer Rubrik. Balkendiagramme beginnen unten.</summary>
        public float Name(int index)
        {
            var at = (index + (StartsAtEdge ? 0 : 0.5f)) * Band;
            return IsLying ? (IsNameTurned ? Plot.Top + at : Plot.Bottom - at) : IsNameTurned ? Plot.Right - at : Plot.Left + at;
        }

        public float Along(double value) => Plot.Left + ((IsNameTurned ? 1 - Across!.At(value) : Across!.At(value)) * Plot.Width);

        public SKPoint Point(int index, float share) => IsLying ? new(Value(share), Name(index)) : new(Name(index), Value(share));
    }

    /// <summary>Eine Wertachse mit ihren Reihen.</summary>
    private sealed class ValueAxis(XElement? node, List<ChartLine> lines)
    {
        public XElement? Node => node;

        public List<ChartLine> Lines => lines;

        public Scale Scale { get; set; } = new(0, 1, 1);

        public bool IsPercent => lines.Exists(line => Grouping(line) == "percentStacked");

        /// <summary>Anfang und Ende jedes Werts. Gestapelte Werte beginnen dort, wo der vorige endet.</summary>
        public Dictionary<ChartLine, (double From, double To)[]> Spans { get; } = [];

        /// <summary>Wo ein Wert gezeichnet wurde.</summary>
        public Dictionary<(ChartLine Line, int Index), SKRect> Places { get; } = [];

        public IReadOnlyCollection<double> Reach { get; private set; } = [];

        private static string? Grouping(ChartLine line) => line.Plot.Element(Ns.C + "grouping")?.Get("val");

        public static bool IsStacked(ChartLine line) => Grouping(line) is "stacked" or "percentStacked";

        public void Stack(int count)
        {
            foreach (var plot in lines.GroupBy(line => line.Plot))
            {
                var isStacked = IsStacked(plot.First());
                var (above, below) = (new double[count], new double[count]);
                var totals = Enumerable.Range(0, count).Select(index => plot.Sum(line => Math.Abs(line.Values.ElementAtOrDefault(index) ?? 0))).ToList();
                foreach (var line in plot)
                {
                    Spans[line] = [.. Enumerable.Range(0, count).Select(index =>
                    {
                        var value = line.Values.ElementAtOrDefault(index) ?? 0;
                        value = Grouping(line) == "percentStacked" ? (totals[index] == 0 ? 0 : value / totals[index]) : value;
                        if (!isStacked)
                        {
                            return (0, value);
                        }

                        var stack = value < 0 ? below : above;
                        stack[index] += value;
                        return (stack[index] - value, stack[index]);
                    })];
                }
            }

            Reach = [.. lines.SelectMany(line => IsStacked(line) ? Spans[line].Select(span => span.To) : line.Values.OfType<double>())];
        }
    }
}

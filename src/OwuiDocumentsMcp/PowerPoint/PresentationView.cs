using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Zeigt einem Sprachmodell eine Präsentation: Folien mit Layout, Lage der Formen, Textebenen, Tabellen, Diagrammdaten
/// und Notizen.
/// </summary>
internal sealed class PresentationView(OfficeFile file)
{
    private readonly Presentation _deck = new(file.Package);
    private HashSet<string> _twice = []; // Namen, die auf der gezeigten Folie mehrfach vorkommen.

    private Package Package => file.Package;

    public string Overview()
    {
        var slides = _deck.Slides;
        var lines = new List<string>
        {
            $"Presentation {file.Name}: {slides.Count} slides, {Box.Cm(_deck.Width)} × {Box.Cm(_deck.Height)} cm",
        };
        if (file.HasMacros)
        {
            lines.Add("Contains VBA macros (not shown, and not carried over into new files).");
        }

        var tokens = _deck.Tokens();
        if (tokens.Count > 0)
        {
            lines.Add($"Template placeholders: {string.Join(", ", tokens.Select(entry => $"{{{{{entry.Key}}}}} on slide {entry.Value}"))}");
        }

        lines.Add("Slides:");
        foreach (var (index, slide) in slides.Index())
        {
            var shapes = _deck.Shapes(slide).ToList();
            var extras = new List<string>();
            void Add(bool isThere, string name)
            {
                if (isThere)
                {
                    extras.Add(name);
                }
            }

            Add(shapes.Any(shape => Kind(shape) == "chart"), "chart");
            Add(shapes.Any(shape => Kind(shape) == "table"), "table");
            Add(shapes.Any(shape => Kind(shape) == "picture"), "image");
            Add(Notes(slide).Length > 0, "notes");
            Add(IsHidden(slide), "hidden");
            var title = shapes.Find(shape => shape.IsTitle) is { } found ? OneLine(Shape.PlainText(found.Text)) : "";
            lines.Add($"  {index + 1}. {(title.Length > 0 ? title : "(no title)")} [layout \"{_deck.LayoutOf(slide)?.Name}\"]"
                + (extras.Count > 0 ? $" ({string.Join(", ", extras)})" : ""));
        }

        lines.Add("Layouts for new slides, with their placeholders:");
        foreach (var layout in _deck.Layouts)
        {
            var slots = layout.Placeholders.Where(shape => !shape.IsFurniture).Select(shape =>
            {
                var box = _deck.Position(shape, layout);
                return $"idx {shape.Index} {shape.Type} \"{shape.Name}\" {Box.Cm(box.Width)}×{Box.Cm(box.Height)} cm";
            }).ToList();
            lines.Add($"  {(_deck.MasterCount > 1 ? $"master {layout.MasterNumber}, " : "")}\"{layout.Name}\": "
                + (slots.Count > 0 ? string.Join("; ", slots) : "no placeholders"));
        }

        return string.Join('\n', lines);
    }

    public string Read(string? wanted, int limit)
    {
        var slides = _deck.Slides;
        if (slides.Count == 0)
        {
            return "The presentation has no slides.";
        }

        var numbers = _deck.Select(wanted);
        var texts = new List<string>();
        var size = 0;
        foreach (var (index, number) in numbers.Index())
        {
            var slide = slides[number - 1];
            var layout = _deck.LayoutOf(slide);
            var lines = new List<string> { $"## Slide {number} of {slides.Count} (layout \"{layout?.Name}\"{(IsHidden(slide) ? ", hidden" : "")})" };
            _twice = Package.Tree(slide).Descendants(Ns.P + "cNvPr").GroupBy(node => node.Get("name")?.Trim() ?? "", StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1).Select(group => group.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
            lines.AddRange(_deck.Shapes(slide).SelectMany(shape => ShapeLines(shape, slide, layout, "  ")));
            if (Notes(slide) is { Length: > 0 } notes)
            {
                lines.Add("  Notes:");
                lines.AddRange(notes.Split('\n').Select(line => "    " + line));
            }

            lines.AddRange(Comments(slide).Select(comment => $"  Comment: {comment}"));
            var text = string.Join('\n', lines);
            if (texts.Count > 0 && size + text.Length > limit)
            {
                var rest = string.IsNullOrWhiteSpace(wanted) ? $"{number}-{slides.Count}" : string.Join(',', numbers.Skip(index));
                texts.Add($"[Stopped because of the length. Continue with slides='{rest}']");
                break;
            }

            texts.Add(text.Length > limit ? text[..limit] : text);
            size += text.Length;
        }

        return string.Join("\n\n", texts);
    }

    private bool IsHidden(string slide) => !Package.Tree(slide).Flag("show", fallback: true);

    private string Notes(string slide) =>
        _deck.NotesOf(slide) is { } part ? Shape.PlainText(_deck.Shapes(part).FirstOrDefault(shape => shape.Type == "body")?.Text).Trim() : "";

    private List<string> Comments(string slide) =>
    [
        .. Package.Relations(slide).Where(relation => relation.Kind == "comments" && Package.Contains(relation.Target))
            .SelectMany(relation => Package.Tree(relation.Target).Elements())
            .Select(node => OneLine(string.Join(' ', node.Descendants().Where(text => text.Name.LocalName is "text" or "t" && !text.HasElements).Select(text => text.Value))))
            .Where(text => text.Length > 0),
    ];

    private static string OneLine(string text) => string.Join(' ', text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    /// <summary>Art einer Form in Worten.</summary>
    internal static string Kind(Shape shape)
    {
        var data = shape.Node.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        return shape.Node.Name.LocalName switch
        {
            "pic" => "picture",
            "grpSp" => "group",
            "cxnSp" => "line",
            "graphicFrame" when data?.Element(Ns.A + "tbl") is not null => "table",
            "graphicFrame" when data?.Element(Ns.C + "chart") is not null => "chart",
            "graphicFrame" when data?.Element(Ns.Dgm + "relIds") is not null => "SmartArt",
            "graphicFrame" when data?.Descendants(Ns.P + "oleObj").Any() == true => "embedded object",
            "sp" when shape.Node.Descendants(Ns.P + "cNvSpPr").FirstOrDefault().Flag("txBox") => "text box",
            "sp" when shape.Node.Element(Ns.P + "spPr")?.Element(Ns.A + "custGeom") is not null => "freeform",
            "sp" => "auto shape",
            _ => "shape",
        };
    }

    private IEnumerable<string> ShapeLines(Shape shape, string slide, Layout? layout, string indent)
    {
        var kind = Kind(shape);
        var role = shape.Type is { } type ? $"placeholder {type} idx {shape.Index}" : kind;
        role += kind == "group" ? "" : string.Concat(Media.NamesIn(Package, slide, shape.Node).Select(image => " " + image));
        var box = _deck.Position(shape, layout);
        var id = _twice.Contains(shape.Name.Trim()) || shape.Name.Length == 0 ? $"id {shape.Id}, " : ""; // Damit create_pptx die richtige Form ändert.
        var head = $"{indent}- \"{shape.Name}\" ({id}{role}, at {Box.Cm(box.Left)}/{Box.Cm(box.Top)} cm, {Box.Cm(box.Width)} × {Box.Cm(box.Height)} cm)";
        if (kind == "group")
        {
            return Shape.In(shape.Node).SelectMany(child => ShapeLines(child, slide, layout, indent + "  ")).Prepend(head + ":");
        }

        var data = shape.Node.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        var body = kind switch
        {
            "chart" => Chart(slide, data!),
            "table" => Table(data!.Element(Ns.A + "tbl")!, slide),
            "SmartArt" => SmartArt(slide, data!),
            _ => Paragraphs(shape.Text, slide),
        };
        if (body.Count == 0 && shape.Description.Length > 0)
        {
            body = [$"description: {shape.Description}"];
        }

        return body.Select(line => $"{indent}    {line}").Prepend(head + (body.Count > 0 ? ":" : ""));
    }

    private List<string> Paragraphs(XElement? body, string part)
    {
        var lines = new List<string>();
        foreach (var paragraph in body?.Elements(Ns.A + "p") ?? [])
        {
            var text = Text(paragraph, part);
            if (!string.IsNullOrWhiteSpace(text))
            {
                lines.Add(new string(' ', 2 * Math.Clamp(paragraph.Element(Ns.A + "pPr").Int("lvl"), 0, 8)) + text);
            }
        }

        return lines;
    }

    private string Text(XElement paragraph, string part)
    {
        var (text, marked, target) = (new StringBuilder(), new MarkedText(), (string?)null);
        foreach (var node in paragraph.Elements())
        {
            switch (node.Name.LocalName)
            {
                case "r":
                    var properties = node.Element(Ns.A + "rPr");
                    var link = Package.Relation(part, properties?.Element(Ns.A + "hlinkClick")?.Get(Ns.R + "id")) is { IsExternal: true } relation ? relation.Target : null;
                    if (link != target)
                    {
                        Flush(link is null ? ' ' : '[');
                        text.Append(link is null ? "" : "[");
                        target = link;
                    }

                    marked.Write((node.Element(Ns.A + "t")?.Value ?? "").Replace('\n', ' '), Look(properties));
                    break;
                case "br":
                    Flush(' ');
                    target = null;
                    text.Append(" / ");
                    break;
                case "fld":
                    Flush('{');
                    target = null;
                    text.Append(CultureInfo.InvariantCulture, $"{{{node.Get("type") ?? "field"}: {node.Element(Ns.A + "t")?.Value}}}");
                    break;
            }
        }

        Flush(' ');
        return text.ToString();

        void Flush(char next)
        {
            text.Append(marked.Take(text.Length > 0 ? text[^1] : ' ', target is null ? next : ']'));
            text.Append(target is null ? "" : $"]({target})");
        }
    }

    /// <summary>Fett, kursiv und durchgestrichen als Buchstaben b, i und s.</summary>
    internal static string Look(XElement? properties) =>
        $"{(properties.Flag("b") ? "b" : "")}{(properties.Flag("i") ? "i" : "")}{(properties?.Get("strike") is null or "noStrike" ? "" : "s")}";

    private List<string> Table(XElement table, string part) =>
    [
        .. table.Elements(Ns.A + "tr").Select(row => "| " + string.Join(" | ", row.Elements(Ns.A + "tc").Select(cell =>
            cell.Flag("hMerge") || cell.Flag("vMerge")
                ? "^"
                : string.Join(" / ", Paragraphs(cell.Element(Ns.A + "txBody"), part)).Replace("|", "\\|", StringComparison.Ordinal))) + " |"),
    ];

    private List<string> Chart(string slide, XElement data)
    {
        if (Package.Relation(slide, data.Element(Ns.C + "chart")?.Get(Ns.R + "id")) is not { } relation || !Package.Contains(relation.Target))
        {
            return [];
        }

        static IEnumerable<string> Points(XElement? source)
        {
            var points = source?.Descendants(Ns.C + "pt").DistinctBy(point => point.Int("idx")).ToDictionary(point => point.Int("idx"), point => point.Element(Ns.C + "v")?.Value ?? "") ?? [];
            var count = Math.Max(source?.Descendants(Ns.C + "ptCount").FirstOrDefault().Int("val") ?? 0, points.Keys.DefaultIfEmpty(-1).Max() + 1);
            return Enumerable.Range(0, Math.Min(count, 2000)).Select(index => points.GetValueOrDefault(index, "-"));
        }

        static string Number(string text) =>
            double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? WorkbookView.ShowNumber(number) : text;

        var chart = Package.Tree(relation.Target);
        var title = ChartReader.Title(chart);
        var lines = new List<string> { $"{ChartReader.Kind(chart)} chart{(title.Length > 0 ? $" '{title}'" : "")}" };
        foreach (var (_, plot) in ChartReader.Plots(chart))
        {
            var series = plot.Elements(Ns.C + "ser").ToList();
            var categories = string.Join(", ", Points(series.FirstOrDefault()?.Element(Ns.C + "cat")));
            if (categories.Length > 0)
            {
                lines.Add($"  categories: {categories}");
            }

            foreach (var node in series)
            {
                var name = node.Element(Ns.C + "tx")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value ?? "series";
                if (node.Element(Ns.C + "xVal") is { } x)
                {
                    lines.Add($"  {name} x: {string.Join(", ", Points(x).Select(Number))}");
                }

                lines.Add($"  {name}: {string.Join(", ", Points(node.Element(Ns.C + "val") ?? node.Element(Ns.C + "yVal")).Select(Number))}");
            }
        }

        return lines;
    }

    private List<string> SmartArt(string slide, XElement data) =>
        Package.Relation(slide, data.Element(Ns.Dgm + "relIds")?.Get(Ns.R + "dm")) is { } relation && Package.Contains(relation.Target)
            ? [.. Package.Tree(relation.Target).Descendants(Ns.A + "p").Select(p => p.Descendants(Ns.A + "t").TextOf()).Where(text => !string.IsNullOrWhiteSpace(text))]
            : [];
}

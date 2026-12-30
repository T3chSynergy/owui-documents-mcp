using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Lage und Größe in EMU.</summary>
internal readonly record struct Box(long Left, long Top, long Width, long Height)
{
    private const double EmuPerCm = 360_000;

    public static string Cm(long emu) => (emu / EmuPerCm).ToString("0.0", CultureInfo.InvariantCulture);

    public static Box? Of(XElement? transform)
    {
        var (offset, size) = (transform?.Element(Ns.A + "off"), transform?.Element(Ns.A + "ext"));
        return offset is null || size is null ? null : new Box(offset.Long("x"), offset.Long("y"), size.Long("cx"), size.Long("cy"));
    }
}

/// <summary>Eine Form auf einer Folie, einem Layout oder einem Master.</summary>
internal sealed record Shape(XElement Node)
{
    private static readonly HashSet<string> Names = ["sp", "pic", "graphicFrame", "grpSp", "cxnSp"];

    private XElement? Properties => Node.Elements().FirstOrDefault(node => node.Name.LocalName.StartsWith("nv", StringComparison.Ordinal));

    private XElement? Common => Properties?.Element(Ns.P + "cNvPr");

    public int Id => Common.Int("id");

    public string Name => Common?.Get("name") ?? "";

    public string Description => Common?.Get("descr") ?? "";

    public XElement? Placeholder => Properties?.Element(Ns.P + "nvPr")?.Element(Ns.P + "ph");

    /// <summary>Art des Platzhalters wie title, body oder pic. Allgemeine Inhaltsplatzhalter heißen obj.</summary>
    public string? Type => Placeholder is null ? null : Placeholder.Get("type") ?? "obj";

    public int Index => Placeholder.Int("idx");

    public bool IsTitle => Type is "title" or "ctrTitle";

    /// <summary>Datum, Fußzeile und Foliennummer.</summary>
    public bool IsFurniture => Type is "dt" or "ftr" or "sldNum";

    public XElement? Text => Node.Element(Node.Name.Namespace + "txBody");

    /// <summary>Lage, Umriss, Füllung und Linie.</summary>
    public XElement? Format => Node.Element(Node.Name.Namespace + "spPr");

    public bool IsHidden => Common.Flag("hidden");

    /// <summary>Ein Platzhalter, in den noch niemand etwas geschrieben hat.</summary>
    public bool IsEmptyPlaceholder =>
        Placeholder is not null && Node.Name.LocalName == "sp" && Text?.Descendants().Any(node => node.Name == Ns.A + "fld" || (node.Name == Ns.A + "t" && node.Value.Length > 0)) != true;

    public Box? OwnBox => Box.Of(
        Node.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm") ?? Node.Element(Ns.P + "xfrm") ?? Node.Element(Ns.P + "grpSpPr")?.Element(Ns.A + "xfrm"));

    /// <summary>Formen in einem p:spTree oder p:grpSp, in der Reihenfolge des Stapels.</summary>
    public static IEnumerable<Shape> In(XElement? tree)
    {
        foreach (var node in tree?.Elements() ?? [])
        {
            if (node.Name.Namespace == Ns.P && Names.Contains(node.Name.LocalName))
            {
                yield return new Shape(node);
            }
            else if (node.Name == Ns.Mc + "AlternateContent")
            {
                foreach (var shape in In(node.Element(Ns.Mc + "Choice")))
                {
                    yield return shape;
                }
            }
        }
    }

    public static string PlainText(XElement? body) =>
        string.Join('\n', body?.Elements(Ns.A + "p").Select(p => p.Descendants(Ns.A + "t").TextOf()) ?? []);
}

/// <summary>Ein Folienlayout mit seinem Master.</summary>
internal sealed record Layout(string Part, string Master, int MasterNumber, XElement Root)
{
    public string Name => Root.Element(Ns.P + "cSld")?.Get("name") ?? "";

    public string? Type => Root.Get("type");

    public IReadOnlyList<Shape> Placeholders { get; } =
        [.. Shape.In(Root.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree")).Where(shape => shape.Placeholder is not null)];
}

/// <summary>Eintrag einer Folie in der Präsentation und der Teil der Datei, auf den er zeigt.</summary>
internal sealed record Entry(XElement Node, string Part);

/// <summary>Die Teile einer Präsentation, die Lesen und Schreiben gemeinsam brauchen.</summary>
internal sealed class Presentation
{
    public Presentation(Package package)
    {
        Package = package;
        Main = package.MainPart()!;
        Root = package.Tree(Main);
        var size = Root.Element(Ns.P + "sldSz");
        (Width, Height) = (size.Long("cx", 12_192_000), size.Long("cy", 6_858_000));

        var masters = (Root.Element(Ns.P + "sldMasterIdLst")?.Elements() ?? []).Select(node => Target(Main, node)).OfType<string>().ToList();
        Layouts =
        [
            .. masters.SelectMany((master, index) => (package.Tree(master).Element(Ns.P + "sldLayoutIdLst")?.Elements() ?? [])
                .Select(node => Target(master, node)).OfType<string>().Select(part => new Layout(part, master, index + 1, package.Tree(part)))),
        ];
        MasterCount = masters.Count;
    }

    public Package Package { get; }

    public string Main { get; }

    public XElement Root { get; }

    public long Width { get; private set; }

    public long Height { get; }

    public int MasterCount { get; }

    public IReadOnlyList<Layout> Layouts { get; }

    /// <summary>Teilenamen der Folien in ihrer Reihenfolge.</summary>
    public IReadOnlyList<string> Slides => SlideEntries().ConvertAll(entry => entry.Part);

    /// <summary>Die Folien mit ihrem Eintrag in der Präsentation.</summary>
    public List<Entry> SlideEntries() =>
    [
        .. (Root.Element(Ns.P + "sldIdLst")?.Elements() ?? []).Select(node => (Node: node, Part: Target(Main, node)))
            .Where(entry => entry.Part is not null).Select(entry => new Entry(entry.Node, entry.Part!)),
    ];

    /// <summary>Nummern der Folien zu einer Auswahl wie "3", "2-5" oder "1,4-6". Ohne Auswahl sind es alle.</summary>
    public List<int> Select(string? wanted) =>
        string.IsNullOrWhiteSpace(wanted) ? [.. Enumerable.Range(1, Slides.Count)] : Selection.Parse(wanted, Slides.Count, "slides", "slides");

    /// <summary>Trägt die neue Breite der Folien ein. Was darauf steht, bleibt, wo es ist.</summary>
    public void Resize(long width)
    {
        Width = width;
        if (Root.Element(Ns.P + "sldSz") is { } size)
        {
            size.Set("cx", width);
            // PowerPoint nennt so nur Folien, die auf den Punkt so groß sind.
            size.Set("type", (width, Height) == (9_144_000, 6_858_000) ? "screen4x3" : null);
        }
    }

    private string? Target(string part, XElement node) =>
        Package.Relation(part, node.Get(Ns.R + "id")) is { IsExternal: false } relation && Package.Contains(relation.Target) ? relation.Target : null;

    public static XElement? Tree(XElement root) => root.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree");

    public IEnumerable<Shape> Shapes(string part) => Shape.In(Tree(Package.Tree(part)));

    public Layout? LayoutOf(string slide) =>
        Package.Related(slide, "slideLayout").FirstOrDefault() is { } part ? Layouts.FirstOrDefault(layout => layout.Part == part) : null;

    public string? NotesOf(string slide) => Package.Related(slide, "notesSlide").FirstOrDefault();

    /// <summary>Lage einer Form. Platzhalter ohne eigene Angabe erben sie vom Layout oder vom Master.</summary>
    public Box Position(Shape shape, Layout? layout)
    {
        if (shape.OwnBox is { } own)
        {
            return own;
        }

        if (shape.Placeholder is null || layout is null)
        {
            return default;
        }

        return layout.Placeholders.FirstOrDefault(other => other.Index == shape.Index && other.OwnBox is not null)?.OwnBox
            ?? MasterPlaceholder(shape.Type!, layout)?.OwnBox ?? default;
    }

    public Shape? MasterPlaceholder(string type, Layout layout)
    {
        var wanted = type switch
        {
            "ctrTitle" or "title" => "title",
            "dt" or "ftr" or "sldNum" => type,
            _ => "body",
        };
        return Shapes(layout.Master).FirstOrDefault(shape => shape.Type == wanted);
    }

    /// <summary>{{Platzhalter}} mit der Folie, auf der sie zuerst vorkommen.</summary>
    public Dictionary<string, int> Tokens()
    {
        var found = new Dictionary<string, int>();
        foreach (var (index, slide) in Slides.Index())
        {
            foreach (var paragraph in new[] { slide, NotesOf(slide) }.OfType<string>().SelectMany(part => Package.Tree(part).Descendants(Ns.A + "p")))
            {
                foreach (var token in Placeholders.Tokens(paragraph.Descendants(Ns.A + "t").TextOf()))
                {
                    found.TryAdd(token, index + 1);
                }
            }
        }

        return found;
    }
}

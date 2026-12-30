using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Erstellt Folien auf den Layouts einer Vorlage und füllt vorbereitete Folien.</summary>
internal sealed partial class PresentationEditor
{
    private const string ContentTypes = "application/vnd.openxmlformats-officedocument.presentationml";
    private const int EmuPerPoint = 12_700;

    /// <summary>Abstand vor einer neuen Gruppe von Zeilen: eine Zeile hoch, in Tausendstel Prozent.</summary>
    private const int GroupGap = 100_000;

    /// <summary>"Mittlere Formatvorlage 2 – Akzent 1", die Voreinstellung von PowerPoint für Tabellen.</summary>
    private const string DefaultTableStyle = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

    private static readonly string[] PresentationOrder =
    [
        "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz", "notesSz", "smartTags", "embeddedFontLst",
        "custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst",
    ];

    private static readonly string[] ParagraphOrder =
    [
        "lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar",
        "buBlip", "tabLst", "defRPr", "extLst",
    ];

    private static readonly string[] BodyOrder = ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"];

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private readonly Presentation _deck;
    private readonly IReadOnlyDictionary<string, byte[]> _images;
    private readonly string _language;
    private readonly bool _isBlank;

    /// <param name="package">Die Vorlage. Ohne sie entsteht eine neue Präsentation.</param>
    /// <param name="images">Bilder, die der Aufruf nennt.</param>
    /// <param name="language">Sprache des Dokuments.</param>
    /// <param name="isNarrow">Ob eine neue Präsentation das Format 4:3 bekommt statt 16:9.</param>
    public PresentationEditor(Package? package, IReadOnlyDictionary<string, byte[]>? images = null, string language = "de-DE", bool isNarrow = false)
    {
        _isBlank = package is null;
        _deck = new Presentation(package ?? Blank(isNarrow));
        _images = images ?? new Dictionary<string, byte[]>();
        _language = language;
    }

    /// <summary>
    /// Die leere Grunddatei. Für 4:3 rücken die Platzhalter in der Breite zusammen, die Höhe ist in beiden Formaten
    /// dieselbe. Schriftgrößen bleiben deshalb gleich.
    /// </summary>
    private static Package Blank(bool isNarrow)
    {
        var package = Package.Load(Resource.Read("blank.pptx"));
        if (!isNarrow)
        {
            return package;
        }

        const long width = 9_144_000;
        var deck = new Presentation(package);
        foreach (var transform in deck.Layouts.SelectMany(layout => new[] { layout.Part, layout.Master }).Distinct().SelectMany(part => package.Tree(part).Descendants(A + "xfrm")))
        {
            foreach (var (node, name) in new[] { (transform.Element(A + "off"), "x"), (transform.Element(A + "ext"), "cx") })
            {
                node?.Set(name, node.Long(name) * width / deck.Width);
            }
        }

        var size = deck.Root.Element(P + "sldSz")!;
        size.Set("cx", width);
        size.Set("type", "screen4x3");
        return package;
    }

    private Package Package => _deck.Package;

    internal Presentation Deck => _deck;

    internal string Language => _language;

    /// <summary>Ein Bild, das der Aufruf über seine Datei-ID nennt.</summary>
    internal byte[] Image(string id) => _images[id];

    /// <summary>Ob im Text ein Schaubild als Codeblock steht. Dafür gibt es ein eigenes Argument.</summary>
    internal static bool HasDiagramBlock(string text) => DiagramBlock().IsMatch(text);

    /// <summary>Der Text, den ein SVG zeichnet, gekürzt. Leer, wenn es keinen enthält oder Mermaid ist.</summary>
    internal static string TextIn(string code)
    {
        if (!code.Contains("<svg", StringComparison.OrdinalIgnoreCase))
        {
            return "";
        }

        var texts = SvgText().Matches(code).Select(match => string.Join(' ', System.Net.WebUtility.HtmlDecode(Tag().Replace(match.Groups[1].Value, " ")).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)))
            .Where(text => text.Any(char.IsLetterOrDigit)).ToList();
        return string.Join(", ", texts.Take(3).Select(text => $"\"{(text.Length > 40 ? text[..40] + "…" : text)}\"")) + (texts.Count > 3 ? " …" : "");
    }

    public int SlideCount => _deck.Slides.Count;

    public bool HasPlaceholders => _deck.Tokens().Count > 0;

    public List<string> Warnings { get; } = [];

    /// <summary>Was der Server von sich aus angepasst hat und was das Modell noch wissen sollte.</summary>
    public List<string> Notes { get; } = [];

    // Vorbereitete Folien

    /// <summary>Entfernt alle Folien, behält aber Master, Layouts und Design.</summary>
    public void Clear()
    {
        _deck.Root.Descendants().Where(node => node.Name.LocalName == "sectionLst").Select(node => node.Parent!).ToList().ForEach(node => node.Remove());
        new SlideArrangement(_deck).Apply([], []);
        _deck.Root.Elements(P + "sldIdLst").Remove();
    }

    /// <summary>Merkt sich die vorhandenen Folien, solange ihre Nummern noch gelten.</summary>
    public SlideArrangement Arrangement() => new(_deck);

    private IEnumerable<XElement> TextRoots() =>
        _deck.Slides.SelectMany(slide => new[] { slide, _deck.NotesOf(slide) }).OfType<string>().Select(Package.Tree);

    private static List<XElement> TextNodes(XElement paragraph) => [.. paragraph.Descendants(A + "t")];

    public void Fill(Values values)
    {
        foreach (var root in TextRoots())
        {
            foreach (var row in root.Descendants(A + "tr").ToList())
            {
                RepeatRow(row, values);
            }

            foreach (var paragraph in root.Descendants(A + "p").ToList())
            {
                FillParagraph(paragraph, values, null);
            }
        }
    }

    private static void RepeatRow(XElement row, Values values)
    {
        var tokens = row.Descendants(A + "p").SelectMany(paragraph => Placeholders.Tokens(TextNodes(paragraph).TextOf()));
        if (values.ListFor(tokens) is not var (name, entries))
        {
            return;
        }

        for (var index = 0; index < entries.Count; index++)
        {
            var copy = new XElement(row);
            copy.Elements(A + "extLst").Remove(); // Enthält eine Nummer, die eindeutig bleiben muss.
            row.AddBeforeSelf(copy);
            foreach (var paragraph in copy.Descendants(A + "p").ToList())
            {
                FillParagraph(paragraph, values, new RowItem(name, index, entries[index]));
            }
        }

        row.Remove();
    }

    private static void FillParagraph(XElement paragraph, Values values, RowItem? item)
    {
        var nodes = TextNodes(paragraph);
        var text = nodes.TextOf();
        var tokens = Placeholders.Tokens(text);
        if (tokens.Count == 0)
        {
            return;
        }

        if (tokens.Count == 1 && Placeholders.IsAlone(text) && values.TryFind(tokens[0], item, out var value)
            && value is string lines && lines.Trim().Contains('\n', StringComparison.Ordinal))
        {
            Multiply(paragraph, SlideLine.Split(lines));
        }
        else if (Placeholders.Substitute(nodes, values, item))
        {
            nodes.ForEach(SplitLines);
        }
    }

    /// <summary>Ein Absatz je Zeile, alle im Format des vorbereiteten.</summary>
    private static void Multiply(XElement paragraph, List<SlideLine> lines)
    {
        foreach (var line in lines)
        {
            var copy = new XElement(paragraph);
            var nodes = TextNodes(copy);
            nodes[0].Value = Bold().Replace(line.Text, "$1");
            nodes.Skip(1).ToList().ForEach(node => node.Parent!.Remove());
            if (line.Level > 0)
            {
                var properties = Properties(copy);
                properties.Set("lvl", Math.Min(properties.Int("lvl") + line.Level, 8));
            }

            SetGap(copy, line.StartsGroup);
            paragraph.AddBeforeSelf(copy);
        }

        paragraph.Remove();
    }

    public Dictionary<string, int> Replace(IReadOnlyDictionary<string, string> replacements)
    {
        var counts = replacements.Keys.ToDictionary(key => key, _ => 0);
        foreach (var paragraph in TextRoots().SelectMany(root => root.Descendants(A + "p")).ToList())
        {
            var nodes = TextNodes(paragraph);
            if (Placeholders.ReplaceLiterals(nodes, replacements, counts))
            {
                nodes.ForEach(SplitLines);
            }
        }

        return counts;
    }

    /// <summary>Ein Zeilenumbruch ist in PowerPoint ein Element zwischen zwei Textabschnitten.</summary>
    private static void SplitLines(XElement node)
    {
        var text = Xml.Clean(node.Value);
        var run = node.Parent!;
        if (!text.Contains('\n', StringComparison.Ordinal) || run.Name != A + "r")
        {
            node.Value = text;
            return;
        }

        foreach (var (index, piece) in text.Split('\n').Index())
        {
            if (index > 0)
            {
                run.AddBeforeSelf(new XElement(A + "br", run.Element(A + "rPr")));
            }

            var copy = new XElement(run);
            copy.Element(A + "t")!.Value = piece;
            run.AddBeforeSelf(copy);
        }

        run.Remove();
    }

    // Neue Folien

    /// <param name="input">Der Inhalt der Folie.</param>
    /// <param name="number">Ihre Nummer in der fertigen Präsentation.</param>
    /// <returns>Ihr Eintrag in der Präsentation, vorerst am Ende.</returns>
    public (string Part, XElement Entry) Add(SlideInput input, int number)
    {
        var parts = new List<string>();
        void Part(bool isGiven, string name)
        {
            if (isGiven)
            {
                parts.Add(name);
            }
        }

        Part(!string.IsNullOrWhiteSpace(input.Content), "content");
        Part(!string.IsNullOrWhiteSpace(input.ContentRight), "content_right");
        Part(input.Table is { Count: > 0 }, "table");
        Part(input.Chart is not null, "chart");
        Part(!string.IsNullOrWhiteSpace(input.Image), "image");
        Part(!string.IsNullOrWhiteSpace(input.Diagram), "diagram");
        if (parts.Count > 2)
        {
            throw new DocumentException(
                $"Slide {number} has {string.Join(", ", parts)}. A slide takes at most two of content, content_right, table, chart, image and diagram. "
                + "Split it into several slides.");
        }

        if (HasDiagramBlock(input.Content + "\n" + input.ContentRight))
        {
            throw new DocumentException($"Slide {number}: pass the Mermaid or SVG code in `diagram`, not in content.");
        }

        var layout = ChooseLayout(input, parts.Count, number);
        var (slide, entry) = NewSlide(layout, number);
        FillPlaceholders(slide, input.Placeholders);
        FillTitle(slide, input.Title);
        var slots = Slots(slide.Placeholders.Where(shape => !slide.Filled.Contains(shape)), layout);
        FillSubtitle(slide, input.Subtitle, slots, parts.Count);

        foreach (var (name, (shape, box)) in parts.Zip(Boxes(slide, slots, parts)))
        {
            switch (name)
            {
                case "content" or "content_right":
                    var target = shape ?? TextBox(slide, box);
                    Write(slide, target, SlideLine.Split((name == "content" ? input.Content : input.ContentRight)!));
                    break;
                case "table":
                    AddTable(slide, box, input.Table!);
                    break;
                case "chart":
                    AddChart(slide, box, input.Chart!);
                    break;
                case "diagram":
                    // Ein kleines Diagramm soll nicht die ganze Folie füllen, seine Schrift wäre sonst riesig.
                    AddImage(slide, box, Diagram.Draw(input.Diagram!, _language), input.Title ?? "", input.Diagram!.TrimStart().StartsWith('<') ? double.MaxValue : 2);
                    break;
                default:
                    AddImage(slide, box, _images[input.Image!], input.Title ?? "");
                    break;
            }
        }

        slide.Placeholders.Where(shape => !slide.Filled.Contains(shape)).ToList().ForEach(shape => shape.Node.Remove());
        AddFurniture(slide);
        if (!string.IsNullOrWhiteSpace(input.Notes))
        {
            AddNotes(slide, input.Notes);
        }

        return (slide.Part, entry);
    }

    /// <summary>Eine Folie, an der sich etwas ändert.</summary>
    /// <param name="Number">Ihre Nummer in der neuen Datei.</param>
    /// <param name="Part">Der Teil der Folie.</param>
    /// <param name="Layout">Ihr Layout.</param>
    /// <param name="Tree">Ihre Formen.</param>
    /// <param name="Placeholders">Ihre Platzhalter.</param>
    /// <param name="Template">Ihre Nummer in der Vorlage, wenn es sie dort schon gab.</param>
    internal sealed record SlideState(int Number, string Part, Layout Layout, XElement Tree, List<Shape> Placeholders, int? Template = null)
    {
        /// <summary>Wie Meldungen die Folie nennen: mit der Nummer in der neuen Datei und, wenn sie abweicht, auch mit der aus der Vorlage.</summary>
        public string Label => LabelOf(Number, Template);

        /// <summary>Löscht, verschiebt oder ergänzt derselbe Aufruf Folien, hat eine Folie danach eine andere Nummer. Das Modell kennt nur die alte.</summary>
        public static string LabelOf(int number, int? template) =>
            template is { } old && old != number ? $"Slide {number} (slide {old} of the template)" : $"Slide {number}";

        /// <summary>Platzhalter mit Inhalt. Die übrigen verschwinden am Ende.</summary>
        public HashSet<Shape> Filled { get; } = [];

        public int NextId() => Tree.Descendants(P + "cNvPr").Select(node => node.Int("id")).Append(1).Max() + 1;
    }

    private static object[] TreeStart() =>
    [
        new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
        new XElement(P + "grpSpPr"),
    ];

    private static XElement SlideRoot(string name, XElement tree) =>
        new(
            P + name,
            new XAttribute(XNamespace.Xmlns + "a", A),
            new XAttribute(XNamespace.Xmlns + "r", Ns.R),
            new XAttribute(XNamespace.Xmlns + "p", P),
            new XElement(P + "cSld", tree),
            new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));

    private (SlideState Slide, XElement Entry) NewSlide(Layout layout, int number)
    {
        var tree = new XElement(P + "spTree", TreeStart());
        var placeholders = new List<Shape>();
        foreach (var source in layout.Placeholders.Where(shape => !shape.IsFurniture))
        {
            var node = new XElement(
                P + "sp",
                new XElement(
                    P + "nvSpPr",
                    new XElement(P + "cNvPr", new XAttribute("id", placeholders.Count + 2), new XAttribute("name", source.Name)),
                    new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", 1))),
                    new XElement(P + "nvPr", new XElement(P + "ph", source.Placeholder!.Attributes().Where(a => a.Name.LocalName is "type" or "orient" or "sz" or "idx")))),
                new XElement(P + "spPr"),
                TakesText(source) ? EmptyText() : null);
            tree.Add(node);
            placeholders.Add(new Shape(node));
        }

        var part = Package.FreeName("ppt/slides/slide{0}.xml");
        Package.Add(part, SlideRoot("sld", tree), ContentTypes + ".slide+xml");
        Package.Relate(part, "slideLayout", layout.Part);
        return (new SlideState(number, part, layout, tree, placeholders), AddEntry(part));
    }

    /// <summary>Verdoppelt eine Folie. Ihren Platz bekommt sie wie eine neue.</summary>
    public (string Part, XElement Entry) Copy(string slide)
    {
        var part = new SlideCopies(Package).Copy(slide);
        return (part, AddEntry(part));
    }

    private XElement AddEntry(string part)
    {
        var list = _deck.Root.Ensure(P + "sldIdLst", PresentationOrder);
        // Nummern von Folien beginnen laut Schema bei 256.
        var id = list.Elements().Select(node => node.Long("id")).Append(255).Max() + 1;
        _deck.Root.Declare("r", Ns.R);
        var entry = new XElement(P + "sldId", new XAttribute("id", id), new XAttribute(Ns.R + "id", Package.Relate(_deck.Main, "slide", part)));
        list.Add(entry);
        return entry;
    }

    private static bool TakesText(Shape shape) => shape.Type is "title" or "ctrTitle" or "subTitle" or "body" or "obj";

    private static XElement EmptyText() => new(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p"));

    private Layout ChooseLayout(SlideInput input, int parts, int number)
    {
        var layouts = _deck.Layouts;
        if (layouts.Count == 0)
        {
            throw new DocumentException("The template has no slide layouts.");
        }

        if (!string.IsNullOrWhiteSpace(input.Layout))
        {
            var wanted = input.Layout.Trim();
            return layouts.FirstOrDefault(layout => layout.Name.Trim().Equals(wanted, StringComparison.OrdinalIgnoreCase))
                ?? throw new DocumentException(
                    $"Slide {number}: there is no layout '{wanted}'. Layouts: {string.Join(", ", layouts.Select(layout => $"\"{layout.Name}\""))}");
        }

        Layout? ByType(params string[] types) =>
            types.Select(type => layouts.FirstOrDefault(layout => layout.Type == type)).FirstOrDefault(layout => layout is not null);

        Layout? BySlots(int count) =>
            layouts.FirstOrDefault(layout => layout.Placeholders.Any(shape => shape.IsTitle) && Slots(layout.Placeholders, layout).Count == count);

        return parts switch
        {
            0 => (number == 1 ? ByType("title", "secHead") : ByType("secHead", "title")) ?? BySlots(0) ?? layouts[0],
            1 => ByType("obj", "tx") ?? BySlots(1) ?? ByType("titleOnly") ?? layouts[^1],
            _ => ByType("twoObj") ?? BySlots(2) ?? ByType("titleOnly", "obj") ?? layouts[^1],
        };
    }

    /// <summary>Platzhalter für den eigentlichen Inhalt, von links nach rechts. Kleine sind Beschriftungen.</summary>
    internal List<Shape> Slots(IEnumerable<Shape> placeholders, Layout layout)
    {
        var found = placeholders
            .Where(shape => !shape.IsTitle && !shape.IsFurniture && shape.Type != "subTitle" && shape.Placeholder!.Get("orient") != "vert")
            .Select(shape => (Shape: shape, Box: _deck.Position(shape, layout))).ToList();
        var largest = found.Select(entry => (double)entry.Box.Width * entry.Box.Height).DefaultIfEmpty().Max();
        return
        [
            .. found.Where(entry => (double)entry.Box.Width * entry.Box.Height * 3 >= largest)
                .OrderBy(entry => entry.Box.Left).ThenBy(entry => entry.Box.Top).Select(entry => entry.Shape),
        ];
    }

    private void FillPlaceholders(SlideState slide, Dictionary<string, string>? texts)
    {
        foreach (var (key, text) in texts ?? [])
        {
            var wanted = key.Trim();
            var shape = slide.Placeholders.Find(shape => shape.Index.ToString(CultureInfo.InvariantCulture) == wanted)
                ?? slide.Placeholders.Find(shape => shape.Name.Trim().Equals(wanted, StringComparison.OrdinalIgnoreCase))
                ?? throw new DocumentException(
                    $"{slide.Label}: layout '{slide.Layout.Name}' has no placeholder '{key}'. It has: "
                    + string.Join(", ", slide.Placeholders.Select(shape => $"{shape.Index} (\"{shape.Name}\")")));
            Write(slide, shape, SlideLine.Split(text));
        }
    }

    private void FillTitle(SlideState slide, string? title)
    {
        if (string.IsNullOrWhiteSpace(title))
        {
            return;
        }

        if (slide.Placeholders.Find(shape => shape.IsTitle && !slide.Filled.Contains(shape)) is { } target)
        {
            Runs(slide, target.Text!.Element(A + "p")!, string.Join(' ', title.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
            slide.Filled.Add(target);
        }
        else
        {
            Warnings.Add($"{slide.Label}: layout \"{slide.Layout.Name}\" has no free title placeholder, so the title is missing.");
        }
    }

    private void FillSubtitle(SlideState slide, string? subtitle, List<Shape> slots, int parts)
    {
        if (string.IsNullOrWhiteSpace(subtitle))
        {
            return;
        }

        var target = slide.Placeholders.Find(shape => shape.Type == "subTitle" && !slide.Filled.Contains(shape));
        if (target is null && parts == 0 && slots.Find(TakesText) is { } slot)
        {
            target = slot;
            slots.Remove(slot);
        }

        if (target is null)
        {
            Warnings.Add($"{slide.Label}: the layout has no place for the subtitle.");
            return;
        }

        Write(slide, target, [new SlideLine(subtitle, 0, LineKind.AsPrepared)]);
    }

    /// <summary>Verteilt die Inhalte auf die Platzhalter des Layouts oder, wenn es zu wenige hat, auf die freie Fläche.</summary>
    private List<(Shape? Shape, Box Box)> Boxes(SlideState slide, List<Shape> slots, List<string> parts)
    {
        if (slots.Count >= parts.Count)
        {
            var free = slots.ToList();
            return
            [
                .. parts.Select(part =>
                {
                    var isText = part is "content" or "content_right";
                    var wanted = part switch { "table" => "tbl", "chart" => "chart", "image" or "diagram" => "pic", _ => "" };
                    var shape = (isText ? free.Find(TakesText) : free.Find(slot => slot.Type == wanted) ?? free.Find(slot => slot.Type == "obj")) ?? free[0];
                    free.Remove(shape);
                    return (isText && TakesText(shape) ? shape : null, _deck.Position(shape, slide.Layout));
                }),
            ];
        }

        var area = new Box(_deck.Width / 20, _deck.Height / 5, _deck.Width * 9 / 10, _deck.Height * 7 / 10);
        if (slots.Count > 0)
        {
            area = _deck.Position(slots[0], slide.Layout);
        }
        else if (slide.Placeholders.Find(shape => shape.IsTitle) is { } title
            && _deck.Position(title, slide.Layout) is { Width: > 0 } box && box.Top + box.Height < _deck.Height / 2)
        {
            var top = box.Top + box.Height + (_deck.Height / 40);
            area = new Box(box.Left, top, box.Width, _deck.Height - top - (_deck.Height / 9));
        }

        var gap = _deck.Width / 40;
        var width = (area.Width - (gap * (parts.Count - 1))) / Math.Max(parts.Count, 1);
        return [.. parts.Select((_, index) => ((Shape?)null, area with { Left = area.Left + (index * (width + gap)), Width = width }))];
    }

    // Text

    internal static XElement Properties(XElement paragraph)
    {
        if (paragraph.Element(A + "pPr") is { } found)
        {
            return found;
        }

        var properties = new XElement(A + "pPr");
        paragraph.AddFirst(properties);
        return properties;
    }

    internal void Runs(SlideState slide, XElement paragraph, string text, int? size = null) =>
        new DrawingText(Package, slide.Part, _language).Runs(paragraph, text, size);

    /// <param name="slide">Die Folie.</param>
    /// <param name="shape">Platzhalter oder Textfeld.</param>
    /// <param name="lines">Der neue Text.</param>
    /// <param name="fits">Ob zu langer Text gleich verkleinert wird. Ohne das ruft der Aufrufer <see cref="Fit"/> selbst, sobald Größe und Schrift feststehen.</param>
    internal void Write(SlideState slide, Shape shape, List<SlideLine> lines, bool fits = true)
    {
        if (shape.Text is not { } body)
        {
            throw new DocumentException($"{slide.Label}: the placeholder '{shape.Name}' takes no text.");
        }

        var isBox = shape.Placeholder is null;
        body.Elements(A + "p").Remove();
        foreach (var line in lines)
        {
            var paragraph = new XElement(A + "p");
            body.Add(paragraph);
            var properties = Properties(paragraph);
            if (line.Level > 0)
            {
                properties.Set("lvl", line.Level);
            }

            // Textfelder kennen anders als Platzhalter keine vorbereiteten Aufzählungen.
            if (line.Kind == LineKind.Plain && shape.Type is "obj" or "body")
            {
                properties.Set("marL", 0);
                properties.Set("indent", 0);
                properties.Add(new XElement(A + "buNone"));
            }
            else if (line.Kind == LineKind.Number || (isBox && line.Kind == LineKind.Bullet))
            {
                AddBullet(properties, line, needsIndent: isBox);
            }

            SetGap(paragraph, line.StartsGroup);
            Runs(slide, paragraph, line.Text);
        }

        if (lines.Count == 0)
        {
            body.Add(new XElement(A + "p"));
        }

        slide.Filled.Add(shape);
        if (fits && (shape.Type is "obj" or "body" or null))
        {
            Fit(slide, shape, body, lines);
        }
    }

    /// <summary>
    /// Abstand vor einem Absatz, der nach einer Leerzeile eine neue Gruppe beginnt. Er steht am Absatz selbst und nicht als
    /// leerer Absatz davor, damit spätere Änderungen am Text keine leeren Zeilen vorfinden.
    /// </summary>
    internal static void SetGap(XElement paragraph, bool startsGroup)
    {
        var own = paragraph.Element(A + "pPr")?.Element(A + "spcBef");
        var isGap = own?.Element(A + "spcPct").Int("val") == GroupGap;
        if (startsGroup && !isGap)
        {
            own?.Remove();
            Properties(paragraph).Place(new XElement(A + "spcBef", new XElement(A + "spcPct", new XAttribute("val", GroupGap))), ParagraphOrder);
        }
        else if (!startsGroup && isGap)
        {
            // Die Zeile übernahm das Aussehen einer anderen, die eine Gruppe begann.
            own!.Remove();
        }
    }

    /// <summary>Gibt einem Absatz ein Aufzählungszeichen oder eine Nummer.</summary>
    internal static void AddBullet(XElement properties, SlideLine line, bool needsIndent)
    {
        if (needsIndent)
        {
            properties.Set("marL", 285_750 * (line.Level + 1));
            properties.Set("indent", -285_750);
        }

        properties.Elements().Where(node => node.Name.LocalName is "buNone" or "buFont" or "buFontTx" or "buChar" or "buAutoNum" or "buBlip").Remove();
        var isNumber = line.Kind == LineKind.Number;
        properties.Place(new XElement(A + "buFont", new XAttribute("typeface", isNumber ? "+mj-lt" : "Arial")), ParagraphOrder);
        properties.Place(
            isNumber ? new XElement(A + "buAutoNum", new XAttribute("type", "arabicPeriod")) : new XElement(A + "buChar", new XAttribute("char", "•")), ParagraphOrder);
    }

    /// <summary>Verkleinert langen Text wie PowerPoint selbst, das dies erst tut, wenn jemand den Text bearbeitet.</summary>
    internal void Fit(SlideState slide, Shape shape, XElement body, List<SlideLine> lines)
    {
        var properties = body.Element(A + "bodyPr")!;
        var box = _deck.Position(shape, slide.Layout);
        var height = Math.Max((box.Height / (double)EmuPerPoint) - 10, 20);
        var needed = HeightOf(slide, shape, lines);
        if (needed <= height || properties.Element(A + "spAutoFit") is not null)
        {
            properties.Element(A + "normAutofit")?.RemoveAttributes();
            return;
        }

        var scale = Math.Sqrt(height / needed);
        if (scale < 0.6)
        {
            Warnings.Add($"{slide.Label}: the text is too long for its box ({lines.Count} lines). Shorten or split it.");
        }

        properties.Elements().Where(node => node.Name.LocalName is "noAutofit" or "normAutofit").Remove();
        properties.Place(new XElement(A + "normAutofit", new XAttribute("fontScale", Math.Max((int)(scale * 100), 50) * 1000)), BodyOrder);
    }

    /// <summary>Geschätzte Höhe des Textes in Punkt.</summary>
    internal double HeightOf(SlideState slide, Shape shape, List<SlideLine> lines) =>
        HeightOf(lines, FontSize(slide, shape), _deck.Position(shape, slide.Layout).Width);

    /// <summary>Geschätzte Höhe eines Textes in Punkt.</summary>
    /// <param name="lines">Der Text.</param>
    /// <param name="size">Schriftgröße in Punkt.</param>
    /// <param name="frame">Breite des Feldes in EMU.</param>
    internal static double HeightOf(List<SlideLine> lines, double size, long frame)
    {
        var width = Math.Max((frame / (double)EmuPerPoint) - 20, 50);
        var rows = lines.Sum(line => Math.Ceiling(Math.Max(line.Text.Length, 1) * size * 0.5 / Math.Max(width - (line.Level * 25), 50)));
        return ((rows + lines.Count(line => line.StartsGroup)) * size * 1.2) + (lines.Count * size * 0.25);
    }

    /// <summary>Schriftgröße im Text selbst, sonst die der ersten Ebene laut Layout oder Master.</summary>
    private double FontSize(SlideState slide, Shape shape)
    {
        if (shape.Text?.Descendants(A + "r").Select(run => run.Element(A + "rPr").Int("sz")).DefaultIfEmpty().Max() is { } own and > 0)
        {
            return own / 100.0;
        }

        IEnumerable<XElement?> sources = shape.Placeholder is null
            ? []
            : [slide.Layout.Placeholders.FirstOrDefault(other => other.Index == shape.Index)?.Text, Package.Tree(slide.Layout.Master).Descendants(P + "bodyStyle").FirstOrDefault()];
        var size = sources.OfType<XElement>().SelectMany(source => source.Descendants(A + "lvl1pPr"))
            .Select(level => level.Element(A + "defRPr").Int("sz")).FirstOrDefault(value => value > 0);
        return size > 0 ? size / 100.0 : 18;
    }

    internal static Shape TextBox(SlideState slide, Box box)
    {
        var id = slide.NextId();
        var node = new XElement(
            P + "sp",
            new XElement(
                P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"TextBox {id - 1}")),
                new XElement(P + "cNvSpPr", new XAttribute("txBox", 1)),
                new XElement(P + "nvPr")),
            ShapeProperties(box),
            new XElement(P + "txBody", new XElement(A + "bodyPr", new XAttribute("wrap", "square")), new XElement(A + "lstStyle"), new XElement(A + "p")));
        slide.Tree.Add(node);
        return new Shape(node);
    }

    internal static object[] Transform(Box box) =>
    [
        new XElement(A + "off", new XAttribute("x", box.Left), new XAttribute("y", box.Top)),
        new XElement(A + "ext", new XAttribute("cx", box.Width), new XAttribute("cy", box.Height)),
    ];

    private static XElement ShapeProperties(Box box) =>
        new(
            P + "spPr",
            new XElement(A + "xfrm", Transform(box)),
            new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")));

    // Tabellen, Diagramme und Bilder

    private static void AddFrame(SlideState slide, Box box, string name, XElement content, params XAttribute[] locks)
    {
        var id = slide.NextId();
        slide.Tree.Add(new XElement(
            P + "graphicFrame",
            new XElement(
                P + "nvGraphicFramePr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{name} {id - 1}")),
                new XElement(P + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noGrp", 1), locks)),
                new XElement(P + "nvPr")),
            new XElement(P + "xfrm", Transform(box)),
            new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", content.Name.NamespaceName == A.NamespaceName ? A.NamespaceName.Replace("/main", "/table", StringComparison.Ordinal) : content.Name.NamespaceName), content))));
    }

    /// <param name="slide">Die Folie.</param>
    /// <param name="box">Der Rahmen der Tabelle.</param>
    /// <param name="rows">Die Zeilen, die erste ist die Kopfzeile.</param>
    /// <param name="judgesSize">Ob eine Tabelle, die für ihren Rahmen zu viele Zeilen hat, eine Warnung auslöst. Auf einer vorhandenen Folie misst der Aufrufer selbst nach.</param>
    internal void AddTable(SlideState slide, Box box, List<List<object?>> rows, bool judgesSize = true)
    {
        var columns = rows.Max(row => row.Count);
        if (columns == 0)
        {
            throw new DocumentException($"{slide.Label}: the table has no cells.");
        }

        var size = TableFontSize(rows.Count);
        var rowHeight = Math.Min(box.Height / rows.Count, 411_480);
        if (judgesSize && (TableHeight(rows.Count, size) > box.Height || columns > 10))
        {
            Warnings.Add($"{slide.Label}: the table is large ({rows.Count} × {columns}). Consider splitting it.");
        }

        var texts = rows.Select(row => Enumerable.Range(0, columns).Select(column => Placeholders.AsText(row.ElementAtOrDefault(column))).ToList()).ToList();
        var lengths = Enumerable.Range(0, columns).Select(column => texts.Max(row => Math.Min(row[column].Length, 40)) + 4).ToList();
        var widths = lengths.Select(length => box.Width * length / lengths.Sum()).ToList();
        var isNumeric = Enumerable.Range(0, columns).Select(column =>
            rows.Skip(1).Select(row => row.ElementAtOrDefault(column)).Where(value => value is not null).ToList() is { Count: > 0 } values && values.TrueForAll(IsNumber)).ToList();

        XElement Cell(string text, int column)
        {
            var paragraph = new XElement(A + "p", isNumeric[column] ? new XElement(A + "pPr", new XAttribute("algn", "r")) : null);
            Runs(slide, paragraph, text.ReplaceLineEndings("<br>"), size);
            paragraph.Add(new XElement(A + "endParaRPr", new XAttribute("lang", _language), new XAttribute("sz", size * 100)));
            return new XElement(A + "tc", new XElement(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), paragraph), new XElement(A + "tcPr"));
        }

        var style = Package.Related(_deck.Main, "tableStyles").Select(part => Package.Tree(part).Get("def")).FirstOrDefault(id => !string.IsNullOrEmpty(id));
        var table = new XElement(
            A + "tbl",
            new XElement(A + "tblPr", new XAttribute("firstRow", 1), new XAttribute("bandRow", 1), new XElement(A + "tableStyleId", style ?? DefaultTableStyle)),
            new XElement(A + "tblGrid", widths.Select(width => new XElement(A + "gridCol", new XAttribute("w", width)))),
            texts.Select(row => new XElement(A + "tr", new XAttribute("h", rowHeight), row.Select(Cell))));
        AddFrame(slide, box with { Width = widths.Sum(), Height = rowHeight * rows.Count }, "Table", table);
    }

    /// <summary>Je mehr Zeilen, desto kleiner die Schrift einer neuen Tabelle, in Punkt.</summary>
    internal static int TableFontSize(int rows) => rows <= 9 ? 14 : rows <= 13 ? 12 : 10;

    /// <summary>So hoch wird eine Tabelle mindestens, wenn jede Zelle eine Zeile Text enthält.</summary>
    internal static long TableHeight(int rows, double fontSize) => (long)(rows * fontSize * 1.9 * EmuPerPoint);

    private static bool IsNumber(object? value) => value is not bool && (value is IFormattable || NumberText().IsMatch(value?.ToString() ?? ""));

    internal void AddChart(SlideState slide, Box box, SlideChart input)
    {
        if (input.Categories.Count == 0)
        {
            throw new DocumentException($"{slide.Label}: the chart has no categories. Pass the labels in chart.categories, such as [\"Q1\", \"Q2\"], and one value for each in chart.series.");
        }

        if (input.Series.Count == 0)
        {
            // Kleine Modelle schicken hier öfter ein leeres Objekt. Das Beispiel zeigt die Form mit so vielen Werten, wie es Kategorien gibt.
            var values = string.Join(", ", Enumerable.Range(1, Math.Min(input.Categories.Count, 4))) + (input.Categories.Count > 4 ? ", …" : "");
            throw new DocumentException($"{slide.Label}: the chart has no values, chart.series is empty. Pass one list of numbers for each series under its name, "
                + $"with one number per category: {{\"Name of the series\": [{values}]}}.");
        }

        foreach (var (name, values) in input.Series.Where(entry => entry.Value.Count != input.Categories.Count))
        {
            throw new DocumentException($"{slide.Label}: series '{name}' has {values.Count} values for {input.Categories.Count} categories.");
        }

        // PowerPoint öffnet diese Arbeitsmappe über "Daten bearbeiten".
        const string sheet = "Sheet1";
        var last = input.Categories.Count + 1;
        var workbook = new WorkbookEditor(null);
        // Der Apostroph hält Beschriftungen wie "2025" oder "=x" als Text.
        List<List<object?>> rows =
        [
            [null, .. input.Series.Keys.Select(name => "'" + name)],
            .. input.Categories.Select((category, index) => (List<object?>)["'" + category, .. input.Series.Values.Select(values => (object?)values[index])]),
        ];
        workbook.Apply([new SheetInput { Name = sheet, Rows = rows, Header = false }]);

        var chart = new ChartBuilder
        {
            Type = input.Type,
            Title = input.Title is null ? null : Xml.Clean(input.Title),
            CategoriesReference = $"{sheet}!$A$2:$A${last}",
            Categories = [.. input.Categories.Select(Xml.Clean)],
            Series =
            [
                .. input.Series.Select((entry, index) =>
                {
                    var column = CellRef.ColumnName(index + 2);
                    return new ChartSeries($"{sheet}!${column}$1", $"{sheet}!${column}$2:${column}${last}", Xml.Clean(entry.Key), entry.Value);
                }),
            ],
            NumberFormat = input.NumberFormat,
            ShowValues = input.Type is "pie" or "doughnut" || input.Categories.Count * input.Series.Count <= 12,
            FontSize = 1200,
        }.Build();

        var chartPart = Package.FreeName("ppt/charts/chart{0}.xml");
        Package.Add(chartPart, chart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        var dataPart = Package.FreeName("ppt/embeddings/Microsoft_Excel_Worksheet{0}.xlsx");
        Package.Add(dataPart, workbook.Save(), OfficeKind.Xlsx.MimeType());
        chart.Add(new XElement(
            Ns.C + "externalData",
            new XAttribute(Ns.R + "id", Package.Relate(chartPart, "package", dataPart)),
            new XElement(Ns.C + "autoUpdate", new XAttribute("val", 0))));
        AddFrame(slide, box, "Chart", new XElement(
            Ns.C + "chart", new XAttribute(XNamespace.Xmlns + "c", Ns.C), new XAttribute(Ns.R + "id", Package.Relate(slide.Part, "chart", chartPart))));
    }

    internal void AddImage(SlideState slide, Box box, byte[] data, string description, double maxScale = double.MaxValue)
    {
        var info = ImageInfo.Read(data);
        var scale = Math.Min(maxScale, Math.Min(box.Width / (double)info.WidthEmu, box.Height / (double)info.HeightEmu));
        var (width, height) = ((long)(info.WidthEmu * scale), (long)(info.HeightEmu * scale));
        var part = Package.FreeName($"ppt/media/image{{0}}.{info.Extension}");
        Package.Add(part, data, info.MimeType);
        var id = slide.NextId();
        slide.Tree.Add(new XElement(
            P + "pic",
            new XElement(
                P + "nvPicPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"Picture {id - 1}"), new XAttribute("descr", Xml.Clean(description))),
                new XElement(P + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", 1))),
                new XElement(P + "nvPr")),
            new XElement(
                P + "blipFill",
                new XElement(A + "blip", new XAttribute(Ns.R + "embed", Package.Relate(slide.Part, "image", part))),
                new XElement(A + "stretch", new XElement(A + "fillRect"))),
            ShapeProperties(new Box(box.Left + ((box.Width - width) / 2), box.Top + ((box.Height - height) / 2), width, height))));
    }

    /// <summary>Foliennummer und Fußzeile des Layouts, wie PowerPoint sie auf neue Folien übernimmt.</summary>
    private static void AddFurniture(SlideState slide)
    {
        foreach (var shape in slide.Layout.Placeholders)
        {
            if (shape.Type == "sldNum" || (shape.Type == "ftr" && Shape.PlainText(shape.Text).Trim().Length > 0))
            {
                var copy = new XElement(shape.Node);
                copy.Descendants(P + "cNvPr").First().Set("id", slide.NextId());
                slide.Tree.Add(copy);
            }
        }
    }

    // Notizen

    private void AddNotes(SlideState slide, string text)
    {
        var master = NotesMaster();
        var shapes = _deck.Shapes(master).ToList();
        var tree = new XElement(P + "spTree", TreeStart());
        XElement Placeholder(string type, int id, string name, XElement? body, params string[] locks) => new(
            P + "sp",
            new XElement(
                P + "nvSpPr",
                new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", name)),
                new XElement(P + "cNvSpPr", new XElement(A + "spLocks", locks.Select(name => new XAttribute(name, 1)))),
                new XElement(P + "nvPr", new XElement(
                    P + "ph", new XAttribute("type", type), shapes.Find(shape => shape.Type == type)?.Placeholder?.Attribute("idx")))),
            new XElement(P + "spPr"),
            body);

        var body = new XElement(
            P + "txBody",
            new XElement(A + "bodyPr"),
            new XElement(A + "lstStyle"),
            Xml.Clean(text).Trim().Split('\n').Select(line => new XElement(
                A + "p", line.Length == 0 ? null : new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", _language)), new XElement(A + "t", line)))));
        tree.Add(
            Placeholder("sldImg", 2, "Slide Image Placeholder 1", null, "noGrp", "noRot", "noChangeAspect"),
            Placeholder("body", 3, "Notes Placeholder 2", body, "noGrp"));

        var part = Package.FreeName("ppt/notesSlides/notesSlide{0}.xml");
        Package.Add(part, SlideRoot("notes", tree), ContentTypes + ".notesSlide+xml");
        Package.Relate(part, "notesMaster", master);
        Package.Relate(part, "slide", slide.Part);
        Package.Relate(slide.Part, "notesSlide", part);
    }

    /// <summary>Der Notizenmaster. Viele Vorlagen haben noch keinen, dann kommt er aus der leeren Grunddatei.</summary>
    private string NotesMaster()
    {
        if (Package.Related(_deck.Main, "notesMaster").FirstOrDefault() is { } found)
        {
            return found;
        }

        var blank = Package.Load(Resource.Read("blank.pptx"));
        var source = blank.Related(blank.MainPart()!, "notesMaster")[0];
        var part = Package.FreeName("ppt/notesMasters/notesMaster{0}.xml");
        Package.Add(part, blank.Read(source), ContentTypes + ".notesMaster+xml");
        var theme = Package.FreeName("ppt/theme/theme{0}.xml");
        Package.Add(theme, blank.Read(blank.Related(source, "theme")[0]), "application/vnd.openxmlformats-officedocument.theme+xml");
        Package.Relate(part, "theme", theme);
        _deck.Root.Declare("r", Ns.R);
        _deck.Root.Ensure(P + "notesMasterIdLst", PresentationOrder)
            .Add(new XElement(P + "notesMasterId", new XAttribute(Ns.R + "id", Package.Relate(_deck.Main, "notesMaster", part))));
        return part;
    }

    public byte[] Save(string? title)
    {
        Package.UpdateProperties(title, _isBlank);
        return Package.Save();
    }

    [GeneratedRegex(@"^\s*```\s*(mermaid|svg)\b", RegexOptions.Multiline | RegexOptions.IgnoreCase)]
    private static partial Regex DiagramBlock();

    [GeneratedRegex(@"<text\b[^>]*>(.*?)</text\s*>", RegexOptions.Singleline | RegexOptions.IgnoreCase)]
    private static partial Regex SvgText();

    [GeneratedRegex("<[^>]*>")]
    private static partial Regex Tag();

    [GeneratedRegex(@"\*\*(.+?)\*\*")]
    private static partial Regex Bold();

    [GeneratedRegex(@"^\s*(?:[-+−]?[\d.,\s]*\d[.,\s]*[%€$£]?|[-–])\s*$")]
    private static partial Regex NumberText();
}

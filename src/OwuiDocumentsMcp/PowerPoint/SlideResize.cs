using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Bringt eine Präsentation in ein anderes Folienformat. Die Höhe bleibt, nur die Breite ändert sich: So passen
/// Schriftgrößen und Abstände von oben nach unten weiter. Texte, Tabellen und Diagramme werden schmaler oder breiter,
/// Bilder, Logos und Kreise behalten ihre Proportionen.
/// </summary>
internal sealed class SlideResize(Presentation deck)
{
    /// <summary>Einträge, die Form, Bild, Gruppe oder Rahmen auf einer Folie sind, auch in der Zeichnung eines SmartArt.</summary>
    private static readonly HashSet<string> Names = ["sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart"];

    /// <summary>Formen, die auch als Quadrat meist eine Fläche für Inhalt sind und sich strecken lassen.</summary>
    private static readonly HashSet<string> Areas =
    [
        "rect", "roundRect", "round1Rect", "round2SameRect", "round2DiagRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect", "line", "straightConnector1",
    ];

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    /// <summary>Zeichnungen von SmartArt, die schon umgerechnet sind.</summary>
    private readonly HashSet<string> _drawings = new(StringComparer.OrdinalIgnoreCase);

    private Package Package => deck.Package;

    /// <summary>Bilder, die bis an den Rand reichen und dafür beschnitten sind, mit dem Teil der Datei, in dem sie stehen.</summary>
    public List<(string Part, string Name)> Cropped { get; } = [];

    /// <param name="width">Die neue Breite der Folien.</param>
    public void Apply(long width)
    {
        var map = new Map(new Box(0, 0, deck.Width, deck.Height), new Box(0, 0, width, deck.Height));

        // Von vorn nach hinten: Folien erben Lagen vom Layout und Layouts vom Master, gebraucht wird jeweils die alte.
        foreach (var part in deck.Slides.Distinct().ToList())
        {
            Arrange(part, deck.LayoutOf(part), map);
        }

        foreach (var layout in deck.Layouts.DistinctBy(layout => layout.Part))
        {
            Arrange(layout.Part, layout, map);
        }

        var masters = deck.Layouts.Select(layout => layout.Master).Distinct().ToList();
        foreach (var master in masters)
        {
            Arrange(master, null, map);
        }

        // Ein Hintergrundbild kann auch im Design stehen, das sich mehrere Master teilen können.
        foreach (var theme in masters.SelectMany(master => Package.Related(master, "theme")).Distinct())
        {
            foreach (var fill in Package.Tree(theme).Descendants(A + "bgFillStyleLst").Elements(A + "blipFill"))
            {
                Trim(fill, map.ScaleX);
            }
        }

        ResizeNotes(width / (double)deck.Height);
        MoveGuides(deck.Root, map.ScaleX);
        deck.Resize(width);
    }

    private void Arrange(string part, Layout? layout, Map map)
    {
        var root = Package.Tree(part);
        if (root.Element(P + "cSld")?.Element(P + "bg")?.Element(P + "bgPr")?.Element(A + "blipFill") is { } fill && Trim(fill, map.ScaleX))
        {
            Cropped.Add((part, "background"));
        }

        if (Presentation.Tree(root) is { } tree)
        {
            Arrange(part, tree, layout, map, isSheet: true);
        }

        MoveGuides(root, map.ScaleX);
    }

    /// <summary>Rechnet die Elemente einer Folie, einer Gruppe oder der Zeichnung eines SmartArt um.</summary>
    /// <param name="part">Der Teil der Datei.</param>
    /// <param name="tree">Das Element, in dem sie stehen.</param>
    /// <param name="layout">Das Layout, von dem Platzhalter ihre Lage erben.</param>
    /// <param name="map">Die Fläche vorher und nachher.</param>
    /// <param name="isSheet">Ob es eine ganze Folie ist. Nur dort können Elemente bis an den Rand reichen.</param>
    private void Arrange(string part, XElement tree, Layout? layout, Map map, bool isSheet)
    {
        var isPattern = isSheet && !deck.Slides.Contains(part);
        var items = Items(tree).Select(entry => new Item(entry.Node, entry.Others, layout, deck)).Where(item => item.Old.Width > 0 || item.Old.Height > 0).ToList();
        foreach (var item in items.Where(item => !item.KeepsShape && item.CanHold(map.Old)))
        {
            // Der Rahmen um ein Bild bleibt so, wie er um das Bild passt. Im Master ist eine Fläche mit etwas darauf meist
            // ein Logo. Und ein Platzhalter für ein Bild wird so groß wie das Bild, das auf den Folien darin steht.
            var on = items.FindAll(other => other != item && other.CanHold(map.Old) && Contains(item.Old, other.Old, map.Old.Height / 150));
            item.KeepsShape = (!item.HasText && on.Exists(other => other.KeepsShape && other.Size > 0.8 * item.Size))
                || (isPattern && new Shape(item.Node).Type == "pic")
                || (isPattern && !item.IsPlaceholder && on.Count > 0 && item.Old.Width < map.Old.Width / 3 && item.Old.Height < map.Old.Height / 4);
        }

        var done = new List<Item>();

        // Was auf einer Karte oder einem Bild liegt, soll dort bleiben. Deshalb zuerst die großen Elemente.
        foreach (var item in items.OrderByDescending(item => item.Size).ToList())
        {
            var ground = done.LastOrDefault(other => other.CanHold(map.Old) && LiesOn(item.Old, other.Old)) is { } holder ? new Map(holder.Old, holder.New) : map;
            var (spansWidth, spansHeight) = (isSheet && item.Spans(map.Old).Width, isSheet && item.Spans(map.Old).Height);
            var reachesEdges = spansWidth || (spansHeight && item.Touches(map.Old));
            item.Ground = ground;
            item.New = !reachesEdges && item.KeepsShape ? ground.Keep(item.Old) : ground.Stretch(item.Old);
            Write(part, item, map);
            done.Add(item);
        }

        foreach (var line in done.Where(item => item.Node.Name.LocalName == "cxnSp"))
        {
            Attach(line, done);
        }
    }

    private void Write(string part, Item item, Map map)
    {
        var (before, after) = (item.Turned(item.Old), item.Turned(item.New));
        var (scaleX, scaleY) = (Ratio(after.Width, before.Width), Ratio(after.Height, before.Height));

        // Ein Platzhalter, der seine Lage erbt, soll sie weiter erben.
        if (item.HasPlace || item.New != map.Stretch(item.Old))
        {
            foreach (var node in item.Others.Prepend(item.Node))
            {
                if (TransformOf(node) is { } own)
                {
                    Set(own, after);
                }
                else if (node == item.Node && node.Name.Namespace == P && node.Name.LocalName is "sp" or "pic")
                {
                    ShapeChanges.Place(new Shape(node), after);
                }
            }
        }

        // SmartArt gibt für den Text einer Form eine eigene Fläche an.
        if (item.Node.Elements().FirstOrDefault(node => node.Name.LocalName == "txXfrm") is { } text && Box.Of(text) is { } inner)
        {
            Set(text, new Map(item.Old, item.New).Stretch(inner));
        }

        if (Math.Abs(scaleX - scaleY) > 0.001 && item.Node.Name.LocalName is "sp" or "pic")
        {
            foreach (var fill in item.Others.Prepend(item.Node).SelectMany(node => new[] { node.Element(node.Name.Namespace + "blipFill"), node.Element(node.Name.Namespace + "spPr")?.Element(A + "blipFill") }).OfType<XElement>())
            {
                if (Trim(fill, scaleX / scaleY))
                {
                    Cropped.Add((part, item.Name));
                }
            }
        }

        switch (item.Node.Name.LocalName)
        {
            case "grpSp" when !item.IsDrawing:
                ArrangeGroup(part, item, (scaleX, scaleY));
                break;
            case "graphicFrame":
                ResizeContent(part, item.Node, before, after);
                break;
        }
    }

    /// <summary>Der Inhalt einer Gruppe hat eigene Maße. Sie wachsen und schrumpfen mit, damit sich darin nichts verzerrt.</summary>
    private void ArrangeGroup(string part, Item item, (double X, double Y) scale)
    {
        if (TransformOf(item.Node) is not { } transform || (transform.Element(A + "chOff"), transform.Element(A + "chExt")) is not ({ } origin, { } extent))
        {
            Arrange(part, item.Node, null, new Map(item.Old, item.New), isSheet: false);
            return;
        }

        var old = new Box(origin.Long("x"), origin.Long("y"), extent.Long("cx"), extent.Long("cy"));
        if (old.Width <= 0 || old.Height <= 0)
        {
            return;
        }

        var now = old with { Width = Scaled(old.Width, scale.X), Height = Scaled(old.Height, scale.Y) };
        extent.Set("cx", now.Width);
        extent.Set("cy", now.Height);
        Arrange(part, item.Node, null, new Map(old, now), isSheet: false);
    }

    /// <summary>Tabelle, SmartArt oder eingebettetes Objekt. Ein Diagramm richtet sich von selbst nach seinem Rahmen.</summary>
    private void ResizeContent(string part, XElement node, Box before, Box after)
    {
        var data = node.Element(A + "graphic")?.Element(A + "graphicData");
        var (scaleX, scaleY) = (Ratio(after.Width, before.Width), Ratio(after.Height, before.Height));
        foreach (var column in data?.Element(A + "tbl")?.Element(A + "tblGrid")?.Elements(A + "gridCol") ?? [])
        {
            column.Set("w", Scaled(column.Long("w"), scaleX));
        }

        foreach (var row in data?.Element(A + "tbl")?.Elements(A + "tr") ?? [])
        {
            row.Set("h", Scaled(row.Long("h"), scaleY));
        }

        foreach (var transform in data?.Descendants(P + "pic").Select(TransformOf).OfType<XElement>() ?? [])
        {
            Set(transform, after);
        }

        if (data is null || SmartArt.In(Package, part, data)?.DrawingPart() is not { } drawing || Package.Tree(drawing).Elements().FirstOrDefault(child => child.Name.LocalName == "spTree") is not { } tree)
        {
            return;
        }

        // Dieselbe Zeichnung kann zu zwei Folien gehören, wenn eine die Kopie der anderen ist. Einmal genügt.
        if (_drawings.Add(drawing))
        {
            Arrange(drawing, tree, null, new Map(before with { Left = 0, Top = 0 }, after with { Left = 0, Top = 0 }), isSheet: false);
            foreach (var look in scaleX < 1 ? tree.Descendants().Where(child => child.Name.LocalName is "rPr" or "endParaRPr" && child.Attribute("sz") is not null) : [])
            {
                // SmartArt wählt seine Schriftgröße selbst nach dem Platz.
                look.Set("sz", Math.Max((int)(look.Int("sz") * scaleX / 100), 5) * 100);
            }
        }
    }

    /// <summary>Linien, die an Formen hängen, enden wieder dort, auch wenn die Form ihre Proportionen behalten hat.</summary>
    private static void Attach(Item line, List<Item> items)
    {
        var links = line.Node.Descendants(P + "cNvCxnSpPr").Elements().Where(node => node.Name.LocalName is "stCxn" or "endCxn").ToDictionary(node => node.Name.LocalName, node => node.Int("id"));
        if (links.Count == 0 || line.Before is not { } old || Box.Of(old) is not { } box || TransformOf(line.Node) is not { } transform)
        {
            return;
        }

        var (start, end) = ShapeChanges.Ends(old, box);
        ShapeChanges.Pull(line.Node, transform, Moved("stCxn", start), Moved("endCxn", end));

        (double X, double Y) Moved(string link, (double X, double Y) point) =>
            (links.TryGetValue(link, out var id) && items.Find(item => item.Id == id) is { } target ? new Map(target.Old, target.New) : line.Ground).Point(point);
    }

    /// <summary>Auf der Notizseite ist die Folie als Bild zu sehen, das jetzt andere Proportionen hat.</summary>
    private void ResizeNotes(double ratio)
    {
        var notes = deck.Slides.Select(deck.NotesOf).OfType<string>().Concat(Package.Related(deck.Main, "notesMaster")).Distinct().ToList();
        foreach (var transform in notes.SelectMany(deck.Shapes).Where(shape => shape.Type == "sldImg").Select(shape => TransformOf(shape.Node)).OfType<XElement>())
        {
            if (Box.Of(transform) is { Width: > 0, Height: > 0 } box)
            {
                // Größer als bisher darf es nicht werden, sonst reicht es über das Blatt oder in die Notizen hinein.
                var (width, height) = box.Width > box.Height * ratio ? (Scaled(box.Height, ratio), box.Height) : (box.Width, Scaled(box.Width, 1 / ratio));
                Set(transform, new Box(box.Left + ((box.Width - width) / 2), box.Top + ((box.Height - height) / 2), width, height));
            }
        }
    }

    /// <summary>Senkrechte Führungslinien wandern mit.</summary>
    private static void MoveGuides(XElement root, double scale)
    {
        foreach (var guide in root.Descendants().Where(node => node.Name.LocalName == "guide" && node.Get("orient") != "horz" && node.Attribute("pos") is not null))
        {
            guide.Set("pos", (long)Math.Round(guide.Long("pos") * scale));
        }
    }

    /// <summary>
    /// Beschneidet ein Bild, dessen Fläche andere Proportionen bekommt, statt es zu verzerren. Was schon abgeschnitten
    /// war, bleibt es: Vielleicht sollte es niemand sehen.
    /// </summary>
    /// <param name="fill">Die Bildfüllung.</param>
    /// <param name="scale">Um wie viel sich die Breite im Verhältnis zur Höhe ändert.</param>
    private static bool Trim(XElement fill, double scale)
    {
        // Ein gekacheltes Bild behält seine Größe ohnehin.
        if (fill.Elements().FirstOrDefault(node => node.Name.LocalName == "blip") is not { } blip || fill.Element(A + "tile") is not null || Math.Abs(scale - 1) < 0.001)
        {
            return false;
        }

        if (fill.Element(A + "srcRect") is not { } crop)
        {
            crop = new XElement(A + "srcRect");
            blip.AddAfterSelf(crop);
        }

        var (from, to, share) = scale < 1 ? ("l", "r", scale) : ("t", "b", 1 / scale);
        var cut = (100_000 - crop.Long(from) - crop.Long(to)) * (1 - share) / 2;
        crop.Set(from, (long)Math.Round(crop.Long(from) + cut));
        crop.Set(to, (long)Math.Round(crop.Long(to) + cut));
        return true;
    }

    // XML

    /// <summary>Die Elemente mit ihrer Fassung für ältere Programme, falls es eine gibt.</summary>
    private static IEnumerable<(XElement Node, List<XElement> Others)> Items(XElement tree)
    {
        foreach (var node in tree.Elements())
        {
            if (Names.Contains(node.Name.LocalName))
            {
                yield return (node, []);
            }
            else if (node.Name == Ns.Mc + "AlternateContent")
            {
                var others = node.Element(Ns.Mc + "Fallback")?.Elements().Where(child => Names.Contains(child.Name.LocalName)).ToList() ?? [];
                foreach (var choice in node.Elements(Ns.Mc + "Choice").Elements().Where(child => Names.Contains(child.Name.LocalName)))
                {
                    yield return (choice, others);
                }
            }
        }
    }

    private static XElement? TransformOf(XElement node) =>
        node.Elements().FirstOrDefault(child => child.Name.LocalName == "xfrm")
        ?? node.Elements().FirstOrDefault(child => child.Name.LocalName is "spPr" or "grpSpPr")?.Element(A + "xfrm");

    private static void Set(XElement transform, Box box)
    {
        transform.Element(A + "off")?.Set("x", box.Left);
        transform.Element(A + "off")?.Set("y", box.Top);
        transform.Element(A + "ext")?.Set("cx", box.Width);
        transform.Element(A + "ext")?.Set("cy", box.Height);
    }

    // Rechnen

    private static double Ratio(long now, long before) => before > 0 ? now / (double)before : 1;

    private static long Scaled(long value, double scale) => (long)Math.Round(value * scale);

    private static bool Contains(Box outer, Box inner, long edge) =>
        inner.Left >= outer.Left - edge && inner.Top >= outer.Top - edge
        && inner.Left + inner.Width <= outer.Left + outer.Width + edge && inner.Top + inner.Height <= outer.Top + outer.Height + edge;

    /// <summary>Ob ein Element auf einem anderen liegt, wenn auch nicht unbedingt ganz. Eine Ecke am Bildrand ragt oft etwas hinaus.</summary>
    private static bool LiesOn(Box item, Box ground)
    {
        static double Share(long start, long size, long from, long length) =>
            size > 0 ? Math.Max(0, Math.Min(start + size, from + length) - Math.Max(start, from)) / (double)size : start >= from && start <= from + length ? 1 : 0;

        return Share(item.Left, item.Width, ground.Left, ground.Width) * Share(item.Top, item.Height, ground.Top, ground.Height) >= 0.5;
    }

    /// <summary>Eine Fläche vorher und nachher. Alles darauf wird im selben Verhältnis umgerechnet.</summary>
    private readonly record struct Map(Box Old, Box New)
    {
        public double ScaleX => Ratio(New.Width, Old.Width);

        private double ScaleY => Ratio(New.Height, Old.Height);

        public (double X, double Y) Point((double X, double Y) point) => (New.Left + ((point.X - Old.Left) * ScaleX), New.Top + ((point.Y - Old.Top) * ScaleY));

        public Box Stretch(Box box)
        {
            // Über die Ränder gerechnet, damit bündige Elemente trotz Runden bündig bleiben.
            var (start, end) = (Point((box.Left, box.Top)), Point((box.Left + box.Width, box.Top + box.Height)));
            var (left, top) = ((long)Math.Round(start.X), (long)Math.Round(start.Y));
            return new Box(left, top, (long)Math.Round(end.X) - left, (long)Math.Round(end.Y) - top);
        }

        /// <summary>
        /// Mit denselben Proportionen. Auf schmaleren Folien wird das Element kleiner, damit es keinem anderen in die
        /// Quere kommt, auf breiteren behält es seine Größe. Was am Rand der Fläche lag, liegt danach wieder dort, was in
        /// der Mitte lag, in der Mitte.
        /// </summary>
        public Box Keep(Box box)
        {
            var scale = Math.Min(1, Math.Min(ScaleX, ScaleY));
            var (width, height) = (Scaled(box.Width, scale), Scaled(box.Height, scale));
            return new Box(
                New.Left + Shift(box.Left - Old.Left, box.Width, Old.Width, width, New.Width, scale), New.Top + Shift(box.Top - Old.Top, box.Height, Old.Height, height, New.Height, scale), width, height);
        }

        private static long Shift(long start, long size, long total, long newSize, long newTotal, double scale)
        {
            var over = start + size - total;
            var place = (start, over) switch
            {
                ( < 0, > 0) => ((start + (size / 2.0)) * Ratio(newTotal, total)) - (newSize / 2.0),
                ( < 0, _) => start * scale,
                (_, > 0) => newTotal + (over * scale) - newSize,
                _ => total > size ? start * (newTotal - newSize) / (double)(total - size) : 0,
            };
            return (long)Math.Round(place);
        }
    }

    /// <summary>Ein Element mit seiner Lage vorher und nachher.</summary>
    private sealed class Item
    {
        private readonly bool _isTurned;

        public Item(XElement node, List<XElement> others, Layout? layout, Presentation deck)
        {
            (Node, Others) = (node, others);
            var transform = TransformOf(node);
            Before = transform is null ? null : new XElement(transform);
            var own = Box.Of(transform);
            HasPlace = own is not null;
            var shape = new Shape(node);
            (Id, Name, IsPlaceholder) = (shape.Id, shape.Name, shape.Placeholder is not null);
            var box = own ?? (node.Name.LocalName == "grpSp" ? ShapeChanges.Around(shape) : deck.Position(shape, layout));

            // Ein um 90 Grad gedrehtes Element ist auf der Folie so breit, wie seine Angaben hoch sind.
            var angle = Math.Abs(transform.Long("rot") / 60_000.0) % 180;
            _isTurned = angle is > 70 and < 110;
            var isLine = node.Name.LocalName == "cxnSp" || GeometryOf(node) is "line" or "straightConnector1";
            var isSlanted = !isLine && angle is > 20 and <= 70 or >= 110 and < 160;
            Old = Turned(box);
            HasText = node.Descendants(A + "t").Any(text => text.Value.Length > 0);
            KeepsShape = !isLine && box is { Width: > 0, Height: > 0 } && (isSlanted || Keeps(shape, box.Width / (double)box.Height));
        }

        public XElement Node { get; }

        public List<XElement> Others { get; }

        public int Id { get; }

        public string Name { get; }

        /// <summary>Lage, wie sie auf der Folie zu sehen ist.</summary>
        public Box Old { get; }

        public Box New { get; set; }

        /// <summary>Die Fläche, auf der das Element liegt: die Folie oder eine Form darunter.</summary>
        public Map Ground { get; set; }

        /// <summary>Die Angaben zur Lage, bevor sie sich geändert haben.</summary>
        public XElement? Before { get; }

        public bool HasPlace { get; }

        /// <summary>Bilder und alles, was wie ein Bild wirkt.</summary>
        public bool KeepsShape { get; set; }

        public bool IsPlaceholder { get; }

        public double Size => Old.Width * (double)Old.Height;

        /// <summary>Eine Gruppe ohne Text und Bild. Sie lässt sich als Ganzes vergrößern.</summary>
        public bool IsDrawing => Node.Name.LocalName == "grpSp" && !HasText && (KeepsShape || !Node.Descendants().Any(node => node.Name.LocalName == "blip"));

        public bool HasText { get; }

        public Box Turned(Box box) =>
            _isTurned ? new Box(box.Left + ((box.Width - box.Height) / 2), box.Top + ((box.Height - box.Width) / 2), box.Height, box.Width) : box;

        /// <summary>Eine Fläche, die fast die ganze Folie bedeckt, ist Hintergrund. Alles liegt auf ihr.</summary>
        public bool CanHold(Box sheet) => Node.Name.LocalName != "cxnSp" && Old is { Width: > 0, Height: > 0 } && (Old.Width < 0.9 * sheet.Width || Old.Height < 0.9 * sheet.Height);

        public (bool Width, bool Height) Spans(Box sheet) => (
            Old.Left <= sheet.Width / 100 && Old.Left + Old.Width >= sheet.Width * 99 / 100, Old.Top <= sheet.Height / 100 && Old.Top + Old.Height >= sheet.Height * 99 / 100);

        public bool Touches(Box sheet) => Old.Left <= sheet.Width / 100 || Old.Left + Old.Width >= sheet.Width * 99 / 100;

        private static string? GeometryOf(XElement node) => node.Element(node.Name.Namespace + "spPr")?.Element(A + "prstGeom")?.Get("prst");

        private bool Keeps(Shape shape, double ratio)
        {
            var isLocked = Node.Elements().FirstOrDefault(node => node.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?.Descendants().Any(node => node.Flag("noChangeAspect")) == true;
            switch (Node.Name.LocalName)
            {
                case "pic" or "contentPart":
                    return true;
                case "graphicFrame":
                    return Node.Descendants().Any(node => node.Name.LocalName == "oleObj");
                case "grpSp":
                    // Eine Reihe aus mehreren Symbolen soll sich über die neue Breite verteilen.
                    return !HasText && (isLocked || ratio is > 1 / 3.0 and < 3);
                case "sp" when !IsPlaceholder && !Node.Descendants().Any(node => node.Name.LocalName == "cNvSpPr" && node.Flag("txBox")):
                    var isPicture = shape.Format?.Element(A + "blipFill") is not null;
                    var isFree = shape.Format?.Element(A + "custGeom") is not null;
                    return !HasText && (isLocked || isPicture || (isFree && ratio is > 1 / 3.0 and < 3))
                        || (isFree || Areas.Contains(GeometryOf(Node) ?? "rect") ? ratio is > 0.95 and < 1.05 && Old.Width < 1_800_000 : ratio is > 0.8 and < 1.25);
                default:
                    return false;
            }
        }
    }
}

using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Verschiebt, vergrößert, beschriftet und löscht Formen auf vorhandenen Folien.</summary>
internal sealed class ShapeChanges(PresentationEditor editor)
{
    private const double EmuPerCm = 360_000;

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private readonly Presentation _deck = editor.Deck;
    private readonly IReadOnlyList<string> _slides = editor.Deck.Slides;

    private Package Package => _deck.Package;

    /// <param name="change">Was sich an der Form ändert.</param>
    /// <param name="place">Die Stelle im Aufruf.</param>
    /// <param name="number">Die Nummer der Folie in der neuen Datei, für Hinweise. 0, wenn derselbe Aufruf die Folie löscht.</param>
    public void Apply(ShapeChangeInput change, string place, int number)
    {
        if (change.Slide < 1 || change.Slide > _slides.Count)
        {
            throw new DocumentException($"{place}.slide: {change.Slide} is out of range. There are {_slides.Count} slides.");
        }

        Apply(change, _slides[change.Slide - 1], number > 0 ? number : change.Slide, place, change.Slide);
    }

    /// <param name="change">Was sich an der Form ändert.</param>
    /// <param name="part">Der Teil der Folie.</param>
    /// <param name="number">Ihre Nummer in der neuen Datei, für Hinweise.</param>
    /// <param name="place">Die Stelle im Aufruf.</param>
    /// <param name="template">Ihre Nummer in der Vorlage. Eine Kopie hat dort keine.</param>
    public void Apply(ShapeEditInput change, string part, int number, string place, int? template = null)
    {
        var layout = _deck.LayoutOf(part) ?? _deck.Layouts.FirstOrDefault() ?? throw new DocumentException("The template has no slide layouts.");
        var tree = Presentation.Tree(Package.Tree(part)) ?? throw new DocumentException($"{place}: the slide has no shapes.");
        var slide = new PresentationEditor.SlideState(number, part, layout, tree, [], template);
        var shape = Find(tree, change.Shape, $"{place}.shape");
        var (moves, writes) = (change.Left is not null || change.Top is not null || change.Width is not null || change.Height is not null, change.Text is not null);
        if (change.Delete == true)
        {
            Delete(part, tree, shape);
            if (shape is { IsTitle: true, IsEmptyPlaceholder: false } && number > 0 && !Shape.In(tree).Any(other => other is { IsTitle: true, IsEmptyPlaceholder: false }))
            {
                editor.Warnings.Add($"{slide.Label}: its title \"{string.Join(' ', Shape.PlainText(shape.Text).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))}\" is deleted, so the slide has no title in the outline and for screen readers. "
                    + "To give a title another look, keep it and change it with font_color, font, font_size, left and top.");
            }

            return;
        }

        if (!moves && !writes && change.FontSize is null && change.Chart is null && change.Table is null && !ShapeLook.IsGiven(change))
        {
            throw new DocumentException($"{place} changes nothing. Pass delete, left, top, width, height, text, font_size, fill, line_color, font_color, font, align, chart or table.");
        }

        if (change.Table is { } cells)
        {
            ChangeTable(slide, shape, cells, place);
        }

        if (moves)
        {
            Move(slide, shape, change, place);
        }

        if (writes && shape.Node.Name == P + "graphicFrame" && SmartArt.In(Package, part, shape.Node) is { } art)
        {
            if (art.Write(change.Text!, editor.Language, $"{place}.text"))
            {
                editor.Warnings.Add($"{slide.Label}: \"{shape.Name}\" has other boxes now. PowerPoint arranges them when it opens the file. view_slides and other previews cannot show this SmartArt until the file was saved in PowerPoint. Tell the user.");
            }
        }
        else if (writes)
        {
            if (shape.Text is null)
            {
                throw new DocumentException($"{place}.text: '{shape.Name}' ({PresentationView.Kind(shape)}) takes no text."
                    + (PresentationView.Kind(shape) == "table" ? " Use `table`." : ""));
            }

            var text = new ShapeText(editor, slide);
            text.Write(shape, change.Text!);
            text.DropUnusedLinks();
        }

        if (change.FontSize is { } size)
        {
            Resize(shape, size, place);
        }

        ShapeLook.Apply(shape, change, place);
        if (change.Chart is { } data)
        {
            var chart = shape.Node.Element(A + "graphic")?.Element(A + "graphicData")?.Element(Ns.C + "chart")?.Get(Ns.R + "id");
            if (Package.Relation(part, chart) is not { } relation || !Package.Contains(relation.Target))
            {
                throw new DocumentException($"{place}.chart: '{shape.Name}' ({PresentationView.Kind(shape)}) is not a chart whose data can be changed.");
            }

            new ChartEditor(Package, relation.Target, $"{place}.chart").Apply(data);
        }
    }

    private void ChangeTable(PresentationEditor.SlideState slide, Shape shape, SlideTableInput change, string place)
    {
        if (shape.Node.Element(A + "graphic")?.Element(A + "graphicData")?.Element(A + "tbl") is not { } node)
        {
            throw new DocumentException($"{place}.table: '{shape.Name}' ({PresentationView.Kind(shape)}) is not a table.");
        }

        var writer = new DrawingText(Package, slide.Part, editor.Language);
        var table = new SlideTable(node, writer, $"{place}.table");
        var before = table.Height;
        table.Change(change);
        writer.DropUnusedLinks();
        if (table.Height == before || shape.OwnBox is not { } box)
        {
            return;
        }

        box = box with { Height = Math.Max(box.Height, before) + table.Height - before };
        Place(shape, box);
        if (shape.Node.Parent == slide.Tree && box.Top + box.Height > _deck.Height)
        {
            editor.Warnings.Add($"{slide.Label}: the table \"{shape.Name}\" now needs {Box.Cm(box.Height)} cm and runs over the bottom of the slide. Make it smaller with height and font_size, or split it.");
        }
    }

    private static IEnumerable<Shape> All(XElement tree) => Shape.In(tree).SelectMany(shape => shape.Node.Name == P + "grpSp" ? All(shape.Node).Prepend(shape) : [shape]);

    private static Shape Find(XElement tree, string wanted, string place)
    {
        var shapes = All(tree).ToList();
        var name = wanted.Trim().Trim('"');
        var id = name.StartsWith("id ", StringComparison.OrdinalIgnoreCase) ? name[3..].Trim() : name;
        var found = shapes.FindAll(shape => shape.Name.Trim().Equals(name, StringComparison.OrdinalIgnoreCase));
        found = found.Count == 1 ? found : shapes.FindAll(shape => shape.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) == id) is { Count: 1 } exact ? exact : found;
        return found.Count switch
        {
            1 => found[0],
            0 => throw new DocumentException($"{place}: the slide has no shape '{wanted}'. "
                + (shapes.Count == 0 ? "It has none." : $"It has: {string.Join(", ", shapes.Take(60).Select(shape => $"\"{shape.Name}\" (id {shape.Id})"))}")),
            _ => throw new DocumentException($"{place}: the slide has {found.Count} shapes named '{wanted}'. Pass one of the ids instead: {string.Join(", ", found.Select(shape => $"{shape.Id}"))}."),
        };
    }

    // Lage

    private void Move(PresentationEditor.SlideState slide, Shape shape, ShapeEditInput change, string place)
    {
        var old = shape.OwnBox is null && shape.Node.Name == P + "grpSp" ? Around(shape) : _deck.Position(shape, slide.Layout);
        long? Emu(double? value, string name, double lowest)
        {
            if (value is { } given && (double.IsNaN(given) || given < lowest || given > 500))
            {
                throw new DocumentException($"{place}.{name} must be between {lowest} and 500 cm.");
            }

            return value is null ? null : (long)Math.Round(value.Value * EmuPerCm);
        }

        var isLine = shape.Node.Name == P + "cxnSp";
        var smallest = isLine ? 0 : 0.01;
        var (width, height) = (Emu(change.Width, "width", smallest), Emu(change.Height, "height", smallest));
        if (shape.Node.Name == P + "pic" && old is { Width: > 0, Height: > 0 } && (width is null) != (height is null))
        {
            // Ein Bild soll sich nicht verzerren, wenn nur eine Seite angegeben ist.
            (width, height) = (width ?? old.Width * height!.Value / old.Height, height ?? old.Height * width!.Value / old.Width);
        }

        var box = new Box(Emu(change.Left, "left", -500) ?? old.Left, Emu(change.Top, "top", -500) ?? old.Top, width ?? old.Width, height ?? old.Height);
        if (!isLine && (box.Width <= 0 || box.Height <= 0))
        {
            throw new DocumentException($"{place}: '{shape.Name}' has no size of its own yet. Pass left, top, width and height.");
        }

        Place(shape, box);
        if (shape.Node.Element(A + "graphic")?.Element(A + "graphicData")?.Element(A + "tbl") is { } table)
        {
            Stretch(table.Element(A + "tblGrid")?.Elements(A + "gridCol") ?? [], "w", box.Width);
            Stretch(table.Elements(A + "tr"), "h", box.Height);
        }

        if (isLine)
        {
            // Eine Linie, die für sich allein umzieht, hängt nicht mehr an ihren Formen.
            shape.Node.Descendants(P + "cNvCxnSpPr").Elements().Where(node => node.Name.LocalName is "stCxn" or "endCxn").Remove();
        }
        else if (old is { Width: > 0, Height: > 0 })
        {
            PullLines(slide, shape, old, box);
        }

        if (shape.Text is { } body && change.Text is null && box.Width * (double)box.Height < old.Width * (double)old.Height && !shape.IsTitle)
        {
            editor.Fit(slide, shape, body, LinesOf(body));
        }

        if (shape.Node.Parent == slide.Tree && (box.Left < -EmuPerCm / 10 || box.Top < -EmuPerCm / 10
            || box.Left + box.Width > _deck.Width + (EmuPerCm / 10) || box.Top + box.Height > _deck.Height + (EmuPerCm / 10)))
        {
            editor.Warnings.Add($"{slide.Label}: \"{shape.Name}\" reaches beyond the slide of {Box.Cm(_deck.Width)} × {Box.Cm(_deck.Height)} cm.");
        }
    }

    /// <summary>Der Text einer Form, um seine Höhe zu schätzen.</summary>
    public static List<SlideLine> LinesOf(XElement body) =>
    [
        .. body.Elements(A + "p").Select(paragraph => new SlideLine(paragraph.Descendants(A + "t").TextOf().Trim(), paragraph.Element(A + "pPr").Int("lvl"), LineKind.AsPrepared)),
    ];

    /// <summary>Eine Gruppe ohne eigene Angabe liegt dort, wo ihre Teile liegen.</summary>
    internal static Box Around(Shape group)
    {
        var boxes = Shape.In(group.Node).Select(shape => shape.OwnBox).OfType<Box>().ToList();
        if (boxes.Count == 0)
        {
            return default;
        }

        var (left, top) = (boxes.Min(box => box.Left), boxes.Min(box => box.Top));
        return new Box(left, top, boxes.Max(box => box.Left + box.Width) - left, boxes.Max(box => box.Top + box.Height) - top);
    }

    /// <summary>Setzt Lage und Größe einer Form.</summary>
    public static void Place(Shape shape, Box box)
    {
        // In der Fassung für ältere Programme steht dieselbe Form noch einmal.
        var others = shape.Node.Parent?.Name == Ns.Mc + "Choice"
            ? Shape.In(shape.Node.Parent.Parent!.Element(Ns.Mc + "Fallback")).Where(other => other.Id == shape.Id) : [];
        foreach (var node in others.Select(other => other.Node).Prepend(shape.Node))
        {
            var isGroup = node.Name == P + "grpSp";
            var holder = node.Name == P + "graphicFrame" ? node : node.Element(P + (isGroup ? "grpSpPr" : "spPr"));
            if (holder is null)
            {
                continue;
            }

            var name = node.Name == P + "graphicFrame" ? P + "xfrm" : A + "xfrm";
            if (holder.Element(name) is not { } transform)
            {
                transform = new XElement(name);
                holder.AddFirst(transform);
            }

            // Der Inhalt einer Gruppe hat eigene Maße, die auf ihre Fläche umgerechnet werden.
            var inner = isGroup && transform.Element(A + "chOff") is null ? Around(new Shape(node)) : default;
            transform.Elements().Where(child => child.Name == A + "off" || child.Name == A + "ext").Remove();
            transform.AddFirst(PresentationEditor.Transform(box));
            if (inner != default)
            {
                transform.Add(
                    new XElement(A + "chOff", new XAttribute("x", inner.Left), new XAttribute("y", inner.Top)),
                    new XElement(A + "chExt", new XAttribute("cx", inner.Width), new XAttribute("cy", inner.Height)));
            }
        }
    }

    /// <summary>Spalten oder Zeilen im selben Verhältnis wie bisher auf die neue Größe verteilen.</summary>
    private static void Stretch(IEnumerable<XElement> nodes, string name, long size)
    {
        var all = nodes.ToList();
        var total = all.Sum(node => node.Long(name));
        if (total > 0)
        {
            all.ForEach(node => node.Set(name, Math.Max(1, (long)(node.Long(name) * (double)size / total))));
        }
    }

    // Verbindungslinien

    /// <summary>Zieht die Enden von Linien mit, die an der Form hängen. PowerPoint tut das nur, wenn jemand die Form bewegt.</summary>
    private void PullLines(PresentationEditor.SlideState slide, Shape shape, Box old, Box now)
    {
        var ids = shape.Node.Descendants(P + "cNvPr").Select(node => node.Get("id")).OfType<string>().ToHashSet();
        foreach (var line in slide.Tree.Descendants(P + "cxnSp").Where(line => !line.Ancestors().Contains(shape.Node)).ToList())
        {
            var links = line.Descendants(P + "cNvCxnSpPr").Elements().Where(node => ids.Contains(node.Get("id") ?? "")).Select(node => node.Name.LocalName).ToList();
            if (links.Count == 0)
            {
                continue;
            }

            if (line.Parent != shape.Node.Parent || line.Element(P + "spPr")?.Element(A + "xfrm") is not { } transform || Box.Of(transform) is not { } box)
            {
                editor.Warnings.Add($"{slide.Label}: the line \"{new Shape(line).Name}\" is connected to \"{shape.Name}\" and did not move along.");
                continue;
            }

            var (start, end) = Ends(transform, box);
            Pull(line, transform, links.Contains("stCxn") ? Shift(start) : start, links.Contains("endCxn") ? Shift(end) : end);
        }

        (double X, double Y) Shift((double X, double Y) point) => (
            now.Left + ((point.X - old.Left) * now.Width / old.Width),
            now.Top + ((point.Y - old.Top) * now.Height / old.Height));
    }

    private static (double X, double Y) Turn(double x, double y, double degrees)
    {
        var (sin, cos) = Math.SinCos(degrees * Math.PI / 180);
        return ((x * cos) - (y * sin), (x * sin) + (y * cos));
    }

    /// <summary>Eine Linie läuft von einer Ecke ihrer Fläche zur gegenüberliegenden, je nach Spiegelung und Drehung.</summary>
    internal static ((double X, double Y) Start, (double X, double Y) End) Ends(XElement transform, Box box)
    {
        var half = Turn((transform.Flag("flipH") ? -box.Width : box.Width) / 2.0, (transform.Flag("flipV") ? -box.Height : box.Height) / 2.0, transform.Long("rot") / 60_000.0);
        var (x, y) = (box.Left + (box.Width / 2.0), box.Top + (box.Height / 2.0));
        return ((x - half.X, y - half.Y), (x + half.X, y + half.Y));
    }

    internal static void Pull(XElement line, XElement transform, (double X, double Y) start, (double X, double Y) end)
    {
        var size = Turn(end.X - start.X, end.Y - start.Y, -transform.Long("rot") / 60_000.0);
        var (width, height) = ((long)Math.Round(Math.Abs(size.X)), (long)Math.Round(Math.Abs(size.Y)));
        transform.Set("flipH", Math.Round(size.X) < 0 ? 1 : null);
        transform.Set("flipV", Math.Round(size.Y) < 0 ? 1 : null);
        Place(new Shape(line), new Box((long)Math.Round(((start.X + end.X) / 2) - (width / 2.0)), (long)Math.Round(((start.Y + end.Y) / 2) - (height / 2.0)), width, height));
    }

    // Schrift

    internal static void Resize(Shape shape, double size, string place)
    {
        if (double.IsNaN(size) || size < 1 || size > 400)
        {
            throw new DocumentException($"{place}.font_size must be between 1 and 400 points.");
        }

        var paragraphs = shape.Node.Descendants(A + "p").ToList();
        if (paragraphs.Count == 0)
        {
            throw new DocumentException($"{place}.font_size: '{shape.Name}' ({PresentationView.Kind(shape)}) has no text of its own.");
        }

        foreach (var paragraph in paragraphs)
        {
            foreach (var run in paragraph.Elements().Where(node => node.Name.LocalName is "r" or "fld" or "br"))
            {
                if (run.Element(A + "rPr") is not { } look)
                {
                    look = new XElement(A + "rPr");
                    run.AddFirst(look);
                }

                look.Set("sz", (int)Math.Round(size * 100));
            }

            paragraph.Element(A + "endParaRPr")?.Set("sz", (int)Math.Round(size * 100));
        }

        // Die Größe gilt so, wie sie angegeben ist, ohne die frühere Verkleinerung.
        foreach (var fit in shape.Node.Descendants(A + "normAutofit"))
        {
            fit.RemoveAttributes();
        }
    }

    // Löschen

    /// <summary>Löscht eine Form mit ihren Animationen und allem, was nur sie verwendet.</summary>
    public void Delete(string part, XElement tree, Shape shape)
    {
        var node = shape.Node;
        var ids = node.Descendants(P + "cNvPr").Select(entry => entry.Get("id")).OfType<string>().ToHashSet();
        var parts = node.DescendantsAndSelf().Attributes().Where(attribute => attribute.Name.Namespace == Ns.R).Select(attribute => attribute.Value).ToHashSet();
        if (node.Parent!.Name == Ns.Mc + "Choice")
        {
            node = node.Parent.Parent!;
            parts.UnionWith(node.Descendants().Attributes().Where(attribute => attribute.Name.Namespace == Ns.R).Select(attribute => attribute.Value));
        }

        // Von einer Gruppe, deren letztes Teil verschwindet, bliebe nur ein leerer Rahmen.
        while (node.Parent is { } group && group.Name == P + "grpSp" && Shape.In(group).All(other => other.Node == node || other.Node.Ancestors().Contains(node)))
        {
            node = group;
            ids.Add(new Shape(group).Id.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        node.Remove();
        tree.Descendants(P + "cNvCxnSpPr").Elements().Where(link => link.Name.LocalName is "stCxn" or "endCxn" && ids.Contains(link.Get("id") ?? "")).ToList()
            .ForEach(link => link.Remove());
        Animations.Forget(Package.Tree(part), ids);
        foreach (var id in parts)
        {
            Pictures.DropIfUnused(Package, part, id);
        }
    }
}

using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Ergänzt vorhandene Folien um Textfelder, Tabellen, Diagramme und Bilder. Ohne Angabe einer Stelle kommt das Neue in
/// einen leeren Platzhalter oder auf die größte freie Fläche der Folie.
/// </summary>
/// <param name="editor">Bearbeitet die Präsentation.</param>
/// <param name="painter">Misst, was auf den Folien der Vorlage wo zu sehen ist.</param>
/// <param name="design">Kennt die Farben des Designs.</param>
internal sealed class ShapeAdditions(PresentationEditor editor, SlidePainter painter, DeckDesign design)
{
    private const double EmuPerCm = 360_000;
    private const int EmuPerPoint = 12_700;

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private readonly Presentation _deck = editor.Deck;
    private readonly SlidePainter _painter = painter;

    /// <summary>
    /// Je Folie der Vorlage der Streifen unter dem, was dieser Aufruf dort zuletzt hingesetzt hat. Ein Text, der darauf
    /// folgt, kommt dorthin: So ist eine Quellenangabe unter einem Diagramm gemeint.
    /// </summary>
    private readonly Dictionary<int, Box> _below = [];

    private Package Package => _deck.Package;

    /// <summary>Die Folie wird in Kästchen dieser Größe geteilt, um freie Flächen zu finden.</summary>
    private long Cell => _deck.Width / 64;

    /// <summary>So viel Abstand bleibt zwischen dem Neuen und seinen Nachbarn.</summary>
    private long Gap => _deck.Width / 100;

    /// <summary>Was auf einer Folie Platz belegt.</summary>
    /// <param name="Box">Seine Fläche.</param>
    /// <param name="Name">Sein Name.</param>
    /// <param name="IsSurface">Ob es eine Fläche ohne Text ist, etwa eine Karte. Auf ihr soll oft etwas stehen.</param>
    private sealed record Taken(Box Box, string Name, bool IsSurface = false);

    /// <summary>Wohin das Neue kommt.</summary>
    /// <param name="Box">Lage und Größe.</param>
    /// <param name="Placeholder">Ein leerer Platzhalter, der den Inhalt aufnimmt oder dessen Platz er bekommt.</param>
    /// <param name="Kept">Höhe des Streifens, der darunter für folgende Texte frei bleibt.</param>
    /// <param name="IsBelow">Ob es der Streifen unter dem Element davor ist.</param>
    private sealed record Place(Box Box, Shape? Placeholder = null, long Kept = 0, bool IsBelow = false);

    /// <param name="input">Was auf welche Folie kommt.</param>
    /// <param name="place">Die Stelle im Aufruf, für Meldungen.</param>
    /// <param name="number">Die Nummer der Folie in der neuen Datei. Sie weicht ab, wenn derselbe Aufruf Folien löscht, einfügt oder umstellt.</param>
    /// <param name="following">Was derselbe Aufruf danach noch ohne Angabe einer Stelle auf diese Folie setzt.</param>
    /// <returns>Die neue Form in der Schreibweise von read_pptx, damit das Modell sie danach ändern kann.</returns>
    public string Apply(ShapeAddInput input, string place, int number, IReadOnlyList<ShapeAddInput> following)
    {
        var slides = _deck.Slides;
        if (input.Slide < 1 || input.Slide > slides.Count)
        {
            throw new DocumentException($"{place}.slide: {input.Slide} is out of range. There are {slides.Count} slides.");
        }

        var part = slides[input.Slide - 1];
        var layout = _deck.LayoutOf(part) ?? _deck.Layouts.FirstOrDefault() ?? throw new DocumentException("The template has no slide layouts.");
        var tree = Presentation.Tree(Package.Tree(part)) ?? throw new DocumentException($"{place}: the slide has no shapes.");
        var slide = new PresentationEditor.SlideState(number, part, layout, tree, [], input.Slide);
        var kind = KindOf(input, place);
        if (input.FontSize is not null && kind is not ("text" or "table" or "shape"))
        {
            throw new DocumentException($"{place}.font_size goes with text, shape and table, not with {kind}.");
        }

        if (input.FontSize is { } points && (double.IsNaN(points) || points < 1 || points > 400))
        {
            throw new DocumentException($"{place}.font_size must be between 1 and 400 points.");
        }

        var before = Shape.In(tree).Select(shape => shape.Node).ToHashSet();
        var taken = AllTaken(input.Slide);
        var smallest = Smallest(slide, input, kind);
        Place spot;
        Place? room = null;
        Shape shape;
        double? tableFont = null;
        switch (kind)
        {
            case "text":
                if (PresentationEditor.HasDiagramBlock(input.Text!))
                {
                    throw new DocumentException($"{place}: pass the Mermaid or SVG code in `diagram`, not in text.");
                }

                // Ein Text nimmt nur die Höhe, die er braucht. Für das, was folgt, bleibt der Rest.
                (spot, shape) = AddText(slide, input, taken, place, smallest);
                break;
            case "shape":
                (spot, shape) = AddShape(slide, input, taken, place, smallest);
                break;
            case "table":
                if (input.Table!.Max(row => row.Count) == 0)
                {
                    throw new DocumentException($"{place}.table has no cells.");
                }

                spot = Find(slide, input, kind, taken, place, smallest, following);
                room = spot;
                Clear(slide, spot);
                editor.AddTable(slide, spot.Box, input.Table!, judgesSize: false);
                shape = Newest(slide);
                if (input.FontSize is { } size)
                {
                    ShapeChanges.Resize(shape, size, place);
                }

                // Nur wer eine Höhe nennt, erfährt, dass sie nicht reicht. Sonst hat der Server den Rahmen selbst gewählt.
                tableFont = input.Height is null ? null : input.FontSize ?? PresentationEditor.TableFontSize(input.Table!.Count);
                break;
            case "chart":
                spot = Find(slide, input, kind, taken, place, smallest, following);
                room = spot;
                if (input.Height is null && spot.Placeholder is null && input.Left is not null && input.Top is not null)
                {
                    // Nur die Breite steht fest: ein Diagramm ist dann etwas breiter als hoch.
                    spot = spot with { Box = spot.Box with { Height = Math.Min(spot.Box.Height, spot.Box.Width * 3 / 5) } };
                }

                Clear(slide, spot);
                editor.AddChart(slide, spot.Box, input.Chart!);
                shape = Newest(slide);
                break;
            default:
                var isCode = kind == "diagram";
                var data = isCode ? Diagram.Draw(input.Diagram!, editor.Language) : editor.Image(input.Image!);
                // Ein kleines Schaubild soll nicht riesig werden, seine Schrift wäre es sonst auch.
                var largest = isCode && !input.Diagram!.TrimStart().StartsWith('<') ? 2 : double.MaxValue;
                spot = Find(slide, input, kind, taken, place, smallest, following);
                room = spot;
                if (spot.Placeholder is null)
                {
                    var info = ImageInfo.Read(data);
                    spot = spot with { Box = input.Left is not null && input.Top is not null ? Fitted(spot.Box, info, input, largest) : Settled(spot.Box, info, input, largest, Area(slide)) };
                }

                Clear(slide, spot);
                editor.AddImage(slide, spot.Box, data, "", largest);
                shape = Newest(slide);
                break;
        }

        if (!before.Contains(shape.Node))
        {
            Settle(tree, shape);
            if (input.Behind)
            {
                shape.Node.Remove();
                tree.Element(P + "grpSpPr")!.AddAfterSelf(shape.Node);
            }
        }

        // Bei einem Diagramm oder Bild sagt die Meldung, was dafür nicht geht.
        ShapeLook.Apply(shape, input, place);
        if (kind == "diagram" && PresentationEditor.TextIn(input.Diagram!) is { Length: > 0 } text && _deck.Position(shape, layout) is var cover
            && cover.Width * (double)cover.Height > 0.7 * _deck.Width * _deck.Height)
        {
            editor.Warnings.Add($"{slide.Label}: \"{shape.Name}\" covers the slide and contains text ({text}). Nobody can edit or search it there, and it does not follow the design. "
                + "Pass the decoration without text as background with change_backgrounds or design.background, and keep titles, footers and text as shapes of the slide.");
        }

        var box = _deck.Position(shape, layout);
        // Was die Form bedeckt, ist nicht immer ihr Rahmen: Eine Tabelle wächst mit ihrem Text, und von einem Textfeld sieht man nur den Text.
        var seen = _painter.Measure(input.Slide).Where(entry => entry.Shape.Node == shape.Node).Select(entry => (Box?)entry.Area).FirstOrDefault() ?? box;
        Remember(input.Slide, box with { Height = Math.Max(box.Top + box.Height, seen.Top + seen.Height) - box.Top }, spot, room, taken);
        if (!input.Behind)
        {
            Warn(slide, shape, box, seen, taken, tableFont);
        }

        var role = (shape.Type is { } type ? $"placeholder {type} idx {shape.Index}" : PresentationView.Kind(shape))
            + string.Concat(Media.NamesIn(Package, part, shape.Node).Select(image => " " + image));
        return $"{slide.Label}: \"{shape.Name}\" ({role}, at {Box.Cm(box.Left)}/{Box.Cm(box.Top)} cm, {Box.Cm(box.Width)} × {Box.Cm(box.Height)} cm)";
    }

    private static string KindOf(ShapeAddInput input, string place)
    {
        var given = new List<string>();
        void Add(bool isGiven, string name)
        {
            if (isGiven)
            {
                given.Add(name);
            }
        }

        Add(!string.IsNullOrWhiteSpace(input.Text) && input.Shape is null, "text");
        Add(input.Shape is not null, "shape");
        Add(input.Table is { Count: > 0 }, "table");
        Add(input.Chart is not null, "chart");
        Add(!string.IsNullOrWhiteSpace(input.Image), "image");
        Add(!string.IsNullOrWhiteSpace(input.Diagram), "diagram");
        return given.Count switch
        {
            1 => given[0],
            0 => throw new DocumentException($"{place} adds nothing. Pass one of text, shape, table, chart, image or diagram."),
            _ => throw new DocumentException($"{place} has {string.Join(" and ", given)}. Each entry adds one element, so use one entry for each."),
        };
    }

    /// <summary>
    /// Die kleinste Fläche, auf die der Server das Element von sich aus setzt. Niedriger als ihr Text darf sie nicht sein,
    /// sonst wächst eine Tabelle oder ein Textfeld über das hinaus, was darunter steht.
    /// </summary>
    private (long Width, long Height) Smallest(PresentationEditor.SlideState slide, ShapeAddInput input, string kind) => kind switch
    {
        // So hoch, wie der Text bei voller Breite wird. In einem schmaleren Feld verkleinert PowerPoint die Schrift.
        "text" => (_deck.Width / 6, Math.Max(_deck.Height / 25, TextHeight(SlideLine.Split(input.Text!), input.FontSize ?? 18, Area(slide).Width))),
        "table" => (_deck.Width / 4, PresentationEditor.TableHeight(input.Table!.Count, input.FontSize ?? PresentationEditor.TableFontSize(input.Table!.Count))),
        "chart" => (_deck.Width / 4, _deck.Height / 4),
        _ => (_deck.Width / 6, _deck.Height / 6),
    };

    // Text

    /// <summary>Geschätzte Höhe eines Textfelds dieser Breite, mit etwas Luft.</summary>
    private static long TextHeight(List<SlideLine> lines, double size, long width) => (long)((PresentationEditor.HeightOf(lines, size, width) + 10) * EmuPerPoint * 1.1);

    private (Place Spot, Shape Shape) AddText(PresentationEditor.SlideState slide, ShapeAddInput input, List<Taken> taken, string place, (long Width, long Height) smallest)
    {
        var lines = SlideLine.Split(input.Text!);
        var spot = Find(slide, input, "text", taken, place, smallest, []);
        var shape = spot.Placeholder ?? PresentationEditor.TextBox(slide, spot.Box);
        editor.Write(slide, shape, lines, fits: false);
        if (input.FontSize is { } size)
        {
            ShapeChanges.Resize(shape, size, place);
        }

        if (spot.Placeholder is null && input.Height is null)
        {
            // So hoch wie der Text in dieser Breite, damit das Feld nicht mehr Platz belegt, als es braucht.
            var needed = TextHeight(lines, input.FontSize ?? 18, spot.Box.Width);
            var most = input.Top is null ? spot.Box.Height : Math.Max(spot.Box.Height, _deck.Height - spot.Box.Top);
            spot = spot with { Box = spot.Box with { Height = Math.Clamp(needed, Math.Min(_deck.Height / 25, most), most) } };
            ShapeChanges.Place(shape, spot.Box);
        }

        editor.Fit(slide, shape, shape.Text!, lines);
        return (spot, shape);
    }

    // Gezeichnete Formen

    /// <summary>Eine Fläche, wahlweise mit Text, oder eine Linie. Ohne Farbe bekommt sie die erste Akzentfarbe des Designs.</summary>
    private (Place Spot, Shape Shape) AddShape(PresentationEditor.SlideState slide, ShapeAddInput input, List<Taken> taken, string place, (long Width, long Height) smallest)
    {
        var isLine = input.Shape is "line" or "arrow";
        if (input.Left is null || input.Top is null || input.Width is null || input.Height is null)
        {
            throw new DocumentException($"{place}: a {input.Shape} needs left, top, width and height in cm.{(isLine ? " A horizontal line has height 0, a vertical one width 0." : "")}");
        }

        if (isLine && !string.IsNullOrWhiteSpace(input.Text))
        {
            throw new DocumentException($"{place}: a {input.Shape} takes no text. Use one entry for the line and one for the text.");
        }

        var spot = Find(slide, input, isLine ? "line" : "shape", taken, place, smallest, []);
        var shape = PresentationEditor.TextBox(slide, spot.Box);
        var properties = shape.Format!;
        var common = shape.Node.Descendants(P + "cNvPr").First();
        if (isLine)
        {
            common.Set("name", $"Line {shape.Id - 1}");
            properties.Element(A + "prstGeom")!.Set("prst", "line");
            properties.Add(new XElement(
                A + "ln", new XAttribute("w", 19_050), new XElement(A + "solidFill", DeckColor.Element(input.LineColor ?? input.Fill ?? "accent1", $"{place}.line_color")),
                input.Shape == "arrow" ? new XElement(A + "tailEnd", new XAttribute("type", "triangle")) : null));
            var line = new XElement(P + "cxnSp", new XElement(P + "nvCxnSpPr", common, new XElement(P + "cNvCxnSpPr"), new XElement(P + "nvPr")), properties);
            shape.Node.ReplaceWith(line);
            return (spot, new Shape(line));
        }

        common.Set("name", $"Shape {shape.Id - 1}");
        shape.Node.Descendants(P + "cNvSpPr").First().RemoveAttributes();
        var outline = properties.Element(A + "prstGeom")!;
        outline.Set("prst", input.Shape switch
        {
            "rounded_rectangle" => "roundRect",
            "block_arrow" => "rightArrow",
            "rectangle" => "rect",
            var name => name,
        });
        if (input.Shape == "rounded_rectangle")
        {
            // Office rundet im Verhältnis zur Größe, große Karten sähen damit aus wie Pillen.
            var radius = Math.Min(16_667, (long)(0.3 * EmuPerCm * 100_000 / Math.Min(spot.Box.Width, spot.Box.Height)));
            outline.Element(A + "avLst")!.Add(new XElement(A + "gd", new XAttribute("name", "adj"), new XAttribute("fmla", $"val {radius}")));
        }

        // Ohne eigene Angabe ist der Text so hell oder dunkel, dass er auf der Füllung lesbar ist.
        var hasFill = input.Fill?.Trim().Equals("none", StringComparison.OrdinalIgnoreCase) != true;
        var fill = new XElement(A + "solidFill", DeckColor.Element(hasFill ? input.Fill ?? "accent1" : "accent1", $"{place}.fill"));
        properties.Add(hasFill ? fill : new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill")));
        var body = shape.Text!.Element(A + "bodyPr")!;
        body.Set("anchor", "ctr");
        if (string.IsNullOrWhiteSpace(input.Text))
        {
            return (spot, shape);
        }

        if (PresentationEditor.HasDiagramBlock(input.Text))
        {
            throw new DocumentException($"{place}: pass the Mermaid or SVG code in `diagram`, not in text.");
        }

        var lines = SlideLine.Split(input.Text);
        editor.Write(slide, shape, lines, fits: false);
        var theme = design.ThemeOf(slide.Part);
        var reads = !hasFill || input.Opacity < 50 || theme.Color(fill) is not { } color
            || DeckColor.Contrast(color, theme.Named("tx1")) >= DeckColor.Contrast(color, theme.Named("bg1"));
        ShapeLook.Apply(shape, new ShapeLookInput { FontColor = reads ? "text" : "background", Align = lines.Exists(line => line.Kind == LineKind.Bullet) ? "left" : "center" }, place);
        if (input.FontSize is { } size)
        {
            ShapeChanges.Resize(shape, size, place);
        }

        editor.Fit(slide, shape, shape.Text!, lines);
        return (spot, shape);
    }

    // Die Stelle

    /// <summary>Bestimmt Lage und Größe: wie angegeben, sonst in einem leeren Platzhalter, sonst auf der größten freien Fläche.</summary>
    /// <param name="slide">Die Folie.</param>
    /// <param name="input">Die Angaben des Modells.</param>
    /// <param name="kind">Was entsteht.</param>
    /// <param name="taken">Was auf der Folie schon Platz belegt.</param>
    /// <param name="place">Die Stelle im Aufruf.</param>
    /// <param name="smallest">Kleiner soll die Fläche nicht sein, wenn der Server sie wählt.</param>
    /// <param name="following">Was derselbe Aufruf danach noch ohne Angabe einer Stelle auf diese Folie setzt.</param>
    private Place Find(
        PresentationEditor.SlideState slide, ShapeAddInput input, string kind, List<Taken> taken, string place, (long Width, long Height) smallest, IReadOnlyList<ShapeAddInput> following)
    {
        long? Emu(double? value, string name, double lowest)
        {
            if (value is { } given && (double.IsNaN(given) || given < lowest || given > 500))
            {
                throw new DocumentException($"{place}.{name} must be between {lowest} and 500 cm.");
            }

            return value is null ? null : (long)Math.Round(value.Value * EmuPerCm);
        }

        var (left, top, width, height) = (Emu(input.Left, "left", -500), Emu(input.Top, "top", -500), Emu(input.Width, "width", kind == "line" ? 0 : 0.1), Emu(input.Height, "height", kind == "line" ? 0 : 0.1));
        if (left is not null && top is not null)
        {
            // Bis zum Rand der Folie, mit dem Abstand, den auch neue Folien halten.
            var (right, bottom) = (_deck.Width - (_deck.Width / 20), _deck.Height - (_deck.Height / 9));
            return new Place(new Box(left.Value, top.Value, width ?? Math.Max(right - left.Value, smallest.Width), height ?? Math.Max(bottom - top.Value, smallest.Height)));
        }

        if (left is null && top is null && width is null && height is null && Slot(slide, kind) is { } slot)
        {
            var whole = _deck.Position(slot, slide.Layout);
            return kind == "text" ? new Place(whole, slot) : new Place(LeaveRoom(whole, smallest, following, out var rest), slot, rest);
        }

        if (kind == "text" && left is null && top is null && _below.TryGetValue(input.Slide, out var strip))
        {
            // Direkt unter dem, was der Aufruf davor auf die Folie gesetzt hat, wenn der Text dort hinpasst.
            var wide = Math.Min(width ?? strip.Width, strip.Width);
            var high = height ?? Needed(input, wide);
            if (wide >= Math.Min(smallest.Width, strip.Width) && high + Gap <= strip.Height)
            {
                return new Place(new Box(strip.Left, strip.Top + Gap, wide, high), IsBelow: true);
            }
        }

        // Über vorhandenen Inhalt legt der Server nichts von sich aus. Das entscheidet das Modell mit einer Stelle.
        var box = Free(Area(slide), taken, (width ?? smallest.Width, height ?? smallest.Height)) ?? throw new DocumentException(
            $"{place}: slide {input.Slide} has no free area of {Box.Cm(width ?? smallest.Width)} × {Box.Cm(height ?? smallest.Height)} cm for the {kind}. "
            + "Pass left, top, width and height for the place you want, make room with change_shapes in the same call, or put it on a new slide with `slides`.");
        box = LeaveRoom(box, (width ?? smallest.Width, height ?? smallest.Height), following, out var kept);
        return new Place(new Box(left ?? box.Left, top ?? box.Top, width ?? box.Width, height ?? box.Height), Kept: top is null && height is null ? kept : 0);
    }

    /// <summary>So hoch wird ein Text in einem Feld dieser Breite mindestens.</summary>
    private long Needed(ShapeAddInput input, long width) => Math.Max(_deck.Height / 25, TextHeight(SlideLine.Split(input.Text!), input.FontSize ?? 18, width));

    /// <summary>Merkt sich den Streifen unter dem Neuen, oder was davon nach einem Text darin noch übrig ist.</summary>
    /// <param name="number">Die Nummer der Folie in der Vorlage.</param>
    /// <param name="box">Wo das Neue steht, bis dorthin, wohin es auf der Folie reicht.</param>
    /// <param name="spot">Die Stelle, die dafür gefunden wurde.</param>
    /// <param name="room">Bei Tabellen, Diagrammen und Bildern die freie Fläche, in der es steht. Ein Bild füllt sie nicht immer aus.</param>
    /// <param name="taken">Was auf der Folie schon Platz belegt hat, bevor das Neue dazukam.</param>
    private void Remember(int number, Box box, Place spot, Place? room, List<Taken> taken)
    {
        var bottom = box.Top + box.Height;
        if (room is { Kept: > 0 })
        {
            // Mindestens so breit, wie ein Text sein soll, aber nicht über die freie Fläche hinaus.
            var width = Math.Max(box.Width, Math.Min(_deck.Width / 6, room.Box.Left + room.Box.Width - box.Left));
            _below[number] = new Box(box.Left, bottom, width, room.Box.Top + room.Box.Height + room.Kept - bottom);
        }
        else if (room is not null)
        {
            // Hier hat der Server nichts frei gehalten, etwa weil das Modell die Stelle genannt hat. Frei ist dann, was
            // bis zum Nächsten darunter oder bis zum unteren Rand übrig ist.
            var end = taken.Where(other => other.Box.Left < box.Left + box.Width && box.Left < other.Box.Left + other.Box.Width && other.Box.Top + other.Box.Height > bottom)
                .Select(other => other.Box.Top).Append(_deck.Height - (_deck.Height / 9)).Min();
            if (end > bottom)
            {
                _below[number] = new Box(box.Left, bottom, box.Width, end - bottom);
            }
            else
            {
                _below.Remove(number);
            }
        }
        else if (spot.IsBelow && _below.TryGetValue(number, out var strip))
        {
            _below[number] = strip with { Top = bottom, Height = strip.Top + strip.Height - bottom };
        }
    }

    /// <summary>
    /// Setzt derselbe Aufruf noch mehr auf die Folie, nimmt das Erste nicht den ganzen freien Platz: Unter ihm bleibt ein
    /// Streifen für jeden Text, etwa eine Quellenangabe, und mit Tabellen, Diagrammen und Bildern teilt es sich die Fläche.
    /// </summary>
    /// <param name="box">Die freie Fläche.</param>
    /// <param name="smallest">Kleiner soll das Erste nicht werden.</param>
    /// <param name="following">Was derselbe Aufruf danach noch ohne Angabe einer Stelle auf diese Folie setzt.</param>
    /// <param name="kept">Die Höhe des Streifens, der unter dem Ersten für die Texte frei bleibt.</param>
    private Box LeaveRoom(Box box, (long Width, long Height) smallest, IReadOnlyList<ShapeAddInput> following, out long kept)
    {
        // Der Streifen besteht aus ganzen Kästchen, und eine Reihe davon geht für den Abstand zum Neuen verloren.
        var texts = following.Where(other => !string.IsNullOrWhiteSpace(other.Text)).ToList();
        var strip = texts.Sum(other => (((Needed(other, box.Width) + Cell - 1) / Cell) + 1) * Cell);
        kept = 0;
        if (strip > 0 && box.Height - strip >= smallest.Height)
        {
            box = box with { Height = box.Height - strip };
            kept = strip;
        }

        // Nebeneinander, wenn die Fläche breiter ist als hoch, sonst untereinander. Reicht es nicht für alle, dann für so viele wie möglich.
        for (var parts = following.Count - texts.Count + 1; parts > 1; parts--)
        {
            var (width, height) = box.Width >= box.Height ? ((box.Width - ((parts - 1) * Gap)) / parts, box.Height) : (box.Width, (box.Height - ((parts - 1) * Gap)) / parts);
            if (width - Gap - Cell >= smallest.Width && height - Gap - Cell >= smallest.Height)
            {
                return box with { Width = width, Height = height };
            }
        }

        return box;
    }

    /// <summary>
    /// Ein leerer Platzhalter der Folie, der diesen Inhalt aufnimmt. So fügt auch PowerPoint ein: Ein Bild kommt in den
    /// leeren Inhaltsplatzhalter, nicht daneben.
    /// </summary>
    private Shape? Slot(PresentationEditor.SlideState slide, string kind)
    {
        var free = editor.Slots(Shape.In(slide.Tree).Where(shape => shape.IsEmptyPlaceholder && !shape.IsHidden), slide.Layout)
            .Where(shape => _deck.Position(shape, slide.Layout) is { Width: > 0, Height: > 0 }).ToList();
        var wanted = kind switch { "table" => "tbl", "chart" => "chart", "text" => "body", _ => "pic" };
        return free.Find(shape => shape.Type == wanted) ?? free.Find(shape => shape.Type == "obj");
    }

    /// <summary>Der Platzhalter, dessen Platz eine Tabelle, ein Diagramm oder ein Bild bekommt, verschwindet.</summary>
    private void Clear(PresentationEditor.SlideState slide, Place spot)
    {
        if (spot.Placeholder is { } placeholder)
        {
            new ShapeChanges(editor).Delete(slide.Part, slide.Tree, placeholder);
        }
    }

    /// <summary>Die Fläche für Inhalt: unter dem Titel, mit den Rändern, die auch neue Folien halten.</summary>
    private Box Area(PresentationEditor.SlideState slide)
    {
        if (Shape.In(slide.Tree).FirstOrDefault(shape => shape.IsTitle && !shape.IsHidden) is { } title
            && _deck.Position(title, slide.Layout) is { Width: > 0 } box && box.Top + box.Height < _deck.Height / 2)
        {
            var top = box.Top + box.Height + (_deck.Height / 40);
            return new Box(box.Left, top, box.Width, _deck.Height - top - (_deck.Height / 9));
        }

        return new Box(_deck.Width / 20, _deck.Height / 5, _deck.Width * 9 / 10, _deck.Height * 7 / 10);
    }

    /// <summary>Die Größe eines Bildes an einer angegebenen Stelle. Es behält sein Seitenverhältnis.</summary>
    private Box Fitted(Box box, ImageInfo info, ShapeAddInput input, double largest)
    {
        var (wide, high) = (box.Width / (double)info.WidthEmu, box.Height / (double)info.HeightEmu);
        var scale = (input.Width, input.Height) switch
        {
            (not null, null) => wide,
            (null, not null) => high,
            // Ohne Angabe in seiner eigenen Größe, soweit der Platz reicht.
            (null, null) => Math.Min(Math.Min(wide, high), Math.Min(largest, 1)),
            _ => Math.Min(Math.Min(wide, high), largest),
        };
        return input.Width is not null && input.Height is not null
            ? box
            : box with { Width = Math.Max(1, (long)(info.WidthEmu * scale)), Height = Math.Max(1, (long)(info.HeightEmu * scale)) };
    }

    /// <summary>
    /// Die Lage eines Bildes auf einer freien Fläche: so groß, wie sie es erlaubt, und in der Breite mittig. Beginnt die
    /// Fläche oben neben dem Inhalt der Folie, steht das Bild auf dessen Höhe. Sonst steht es in der Mitte, auch wenn die
    /// Fläche unter dem Titel ganz leer ist.
    /// </summary>
    private static Box Settled(Box box, ImageInfo info, ShapeAddInput input, double largest, Box area)
    {
        var scale = Math.Min(Math.Min(box.Width / (double)info.WidthEmu, box.Height / (double)info.HeightEmu), largest);
        var (width, height) = (Math.Max(1, (long)(info.WidthEmu * scale)), Math.Max(1, (long)(info.HeightEmu * scale)));
        var isBeside = box.Top <= area.Top && box.Width < area.Width * 0.9;
        return new Box(
            input.Left is null ? box.Left + ((box.Width - width) / 2) : box.Left,
            input.Top is null && !isBeside ? box.Top + ((box.Height - height) / 2) : box.Top,
            width,
            height);
    }

    // Belegter und freier Platz

    /// <summary>
    /// Alles, was auf der Folie zu sehen ist, auch aus Layout und Master. Der Server misst dazu, was er als Bild zeichnen
    /// würde: Von einem Textfeld ohne Füllung zählt nur der Text, der Rest des Feldes ist frei. Flächen, die fast die
    /// ganze Folie bedecken, sind Hintergrund und zählen nicht.
    /// </summary>
    /// <param name="number">Die Nummer der Folie in der Vorlage.</param>
    private List<Taken> AllTaken(int number) =>
    [
        .. _painter.Measure(number)
            .Where(seen => seen.Area.Width < _deck.Width * 0.9 || seen.Area.Height < _deck.Height * 0.9)
            // Eine waagerechte oder senkrechte Linie hat keine Höhe oder Breite, belegt aber ihren Strich.
            .Select(seen => new Taken(seen.Area with { Width = Math.Max(seen.Area.Width, 1), Height = Math.Max(seen.Area.Height, 1) }, seen.Shape.Name, IsSurface(seen.Shape))),
    ];

    private static bool IsSurface(Shape shape) => shape.Node.Name == P + "sp" && shape.Placeholder is null && Shape.PlainText(shape.Text).Trim().Length == 0;

    /// <summary>
    /// Die beste freie Fläche. Die Folie wird dazu in Kästchen geteilt, und jedes Rechteck aus freien Kästchen bewertet:
    /// je größer, desto besser, schmale Streifen zählen etwas weniger.
    /// </summary>
    /// <param name="area">Die Fläche für Inhalt.</param>
    /// <param name="taken">Was Platz belegt.</param>
    /// <param name="smallest">Die kleinste Breite und Höhe, die infrage kommt.</param>
    private Box? Free(Box area, List<Taken> taken, (long Width, long Height) smallest)
    {
        var cell = Cell;
        var (columns, rows) = ((int)(area.Width / cell), (int)(area.Height / cell));
        if (columns < 1 || rows < 1)
        {
            return null;
        }

        var gap = Gap;
        var filled = new int[rows + 1, columns + 1]; // Summen von oben links, damit jedes Rechteck mit vier Zugriffen geprüft ist.
        for (var row = 0; row < rows; row++)
        {
            for (var column = 0; column < columns; column++)
            {
                var (left, top) = (area.Left + (column * cell), area.Top + (row * cell));
                var isTaken = taken.Exists(other => other.Box.Left - gap < left + cell && other.Box.Left + other.Box.Width + gap > left
                    && other.Box.Top - gap < top + cell && other.Box.Top + other.Box.Height + gap > top);
                filled[row + 1, column + 1] = filled[row, column + 1] + filled[row + 1, column] - filled[row, column] + (isTaken ? 1 : 0);
            }
        }

        var (needsColumns, needsRows) = ((int)Math.Ceiling(smallest.Width / (double)cell), (int)Math.Ceiling(smallest.Height / (double)cell));
        (double Score, Box Box)? best = null;
        for (var top = 0; top < rows; top++)
        {
            for (var bottom = top + needsRows; bottom <= rows; bottom++)
            {
                for (var left = 0; left < columns; left++)
                {
                    for (var right = left + needsColumns; right <= columns; right++)
                    {
                        if (filled[bottom, right] - filled[top, right] - filled[bottom, left] + filled[top, left] > 0)
                        {
                            break; // Weiter rechts bleibt das Hindernis im Rechteck.
                        }

                        var (width, height) = ((right - left) * (double)cell, (bottom - top) * (double)cell);
                        var score = width * height * Math.Sqrt(Math.Min(1, 3 * Math.Min(width, height) / Math.Max(width, height)));
                        if (best is null || score > best.Value.Score)
                        {
                            best = (score, new Box(area.Left + (left * cell), area.Top + (top * cell), (right - left) * cell, (bottom - top) * cell));
                        }
                    }
                }
            }
        }

        return best?.Box;
    }

    // Abschluss

    private static Shape Newest(PresentationEditor.SlideState slide) => Shape.In(slide.Tree).Last();

    /// <summary>Die neue Form bekommt einen Namen, den es auf der Folie nur einmal gibt, und steht vor dem, was laut Schema am Ende steht.</summary>
    private static void Settle(XElement tree, Shape shape)
    {
        if (tree.Element(P + "extLst") is { } last && last.ElementsAfterSelf().Contains(shape.Node))
        {
            shape.Node.Remove();
            last.AddBeforeSelf(shape.Node);
        }

        var names = tree.Descendants(P + "cNvPr").Where(node => !shape.Node.DescendantsAndSelf().Contains(node)).Select(node => node.Get("name") ?? "").ToHashSet(StringComparer.OrdinalIgnoreCase);
        var own = shape.Node.Descendants(P + "cNvPr").First();
        var (word, number) = (shape.Name[..shape.Name.LastIndexOf(' ')], shape.Id - 1);
        while (names.Contains($"{word} {number}"))
        {
            number++;
        }

        own.Set("name", $"{word} {number}");
    }

    /// <summary>Sagt dem Modell, wenn das Neue über den Rand der Folie reicht oder etwas überdeckt.</summary>
    /// <param name="slide">Die Folie.</param>
    /// <param name="shape">Die neue Form.</param>
    /// <param name="frame">Ihr Rahmen.</param>
    /// <param name="box">Was sie auf der Folie bedeckt.</param>
    /// <param name="taken">Was vorher auf der Folie zu sehen war.</param>
    /// <param name="tableFont">Die Schriftgröße einer Tabelle, deren Höhe das Modell genannt hat.</param>
    private void Warn(PresentationEditor.SlideState slide, Shape shape, Box frame, Box box, List<Taken> taken, double? tableFont)
    {
        if (tableFont is { } points && box.Height - frame.Height > Math.Max(frame.Height / 10, _deck.Height / 50))
        {
            // Die Zeilen einer Tabelle sind mindestens so hoch wie ihr Text. Wie viel das ist, weiß das Modell sonst erst nach einem Blick auf das Bild.
            editor.Warnings.Add(string.Create(CultureInfo.InvariantCulture, $"{slide.Label}: \"{shape.Name}\" needs {Box.Cm(box.Height)} cm of height for its text at {points:0.#} pt. ")
                + $"Its frame is {Box.Cm(frame.Height)} cm high, so it reaches {Box.Cm(box.Height - frame.Height)} cm lower. Pass a smaller font_size or more height.");
        }

        var (right, bottom) = (Math.Max(frame.Left + frame.Width, box.Left + box.Width), Math.Max(frame.Top + frame.Height, box.Top + box.Height));
        var edge = (long)(EmuPerCm / 10);
        if (Math.Min(frame.Left, box.Left) < -edge || Math.Min(frame.Top, box.Top) < -edge || right > _deck.Width + edge || bottom > _deck.Height + edge)
        {
            editor.Warnings.Add($"{slide.Label}: \"{shape.Name}\" reaches beyond the slide of {Box.Cm(_deck.Width)} × {Box.Cm(_deck.Height)} cm.");
        }

        // Über etwas liegt die Form, wenn sie mehr als ein Zehntel der kleineren der beiden Flächen verdeckt.
        var under = taken.Where(other =>
        {
            if (other.IsSurface && box.Left >= other.Box.Left - edge && box.Top >= other.Box.Top - edge
                && box.Left + box.Width <= other.Box.Left + other.Box.Width + edge && box.Top + box.Height <= other.Box.Top + other.Box.Height + edge)
            {
                return false;
            }

            var (width, height) = (
                Math.Min(box.Left + box.Width, other.Box.Left + other.Box.Width) - Math.Max(box.Left, other.Box.Left),
                Math.Min(box.Top + box.Height, other.Box.Top + other.Box.Height) - Math.Max(box.Top, other.Box.Top));
            return width > 0 && height > 0 && width * (double)height > 0.1 * Math.Min(box.Width * (double)box.Height, other.Box.Width * (double)other.Box.Height);
        }).Select(other => $"\"{other.Name}\"").Distinct().Take(4).ToList();
        if (under.Count > 0)
        {
            editor.Warnings.Add($"{slide.Label}: \"{shape.Name}\" lies over {string.Join(", ", under)}. If that is not intended, pass another left and top, or move it with change_shapes.");
        }
    }
}

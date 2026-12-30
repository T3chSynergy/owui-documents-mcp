using System.Xml.Linq;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Setzt den Hintergrund aller oder einzelner Folien. Er liegt hinter allen Inhalten: Titel, Text und Fußzeile bleiben
/// eigene Elemente, die sich in PowerPoint bearbeiten lassen.
/// </summary>
internal sealed class Backgrounds(PresentationEditor editor, DeckDesign design)
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private readonly Presentation _deck = editor.Deck;

    private Package Package => _deck.Package;

    /// <summary>Gibt allen Folien denselben Hintergrund. Er steht im Master, damit auch spätere Folien ihn bekommen.</summary>
    /// <param name="input">Der Hintergrund.</param>
    /// <param name="setsText">Ob derselbe Aufruf die Textfarbe des Designs festlegt.</param>
    public void ApplyToAll(BackgroundInput input, bool setsText)
    {
        const string place = "design.background";
        var masters = _deck.Layouts.Select(layout => layout.Master).Distinct().ToList();
        foreach (var layout in _deck.Layouts)
        {
            if (Clear(layout.Part) && !DeckDesign.DropOverride(layout.Root))
            {
                DeckDesign.Straighten(layout.Root);
            }
        }

        foreach (var slide in _deck.Slides)
        {
            if (Clear(slide))
            {
                DeckDesign.DropOverride(Package.Tree(slide));
            }
        }

        foreach (var master in masters)
        {
            design.KeepReadable(master, Set(master, input, place), "All slides", setsText);
        }

        if (input.HideGraphics == true)
        {
            _deck.Slides.ToList().ForEach(slide => Package.Tree(slide).Set("showMasterSp", 0));
        }

        ReportCovers();
    }

    /// <summary>Lässt Master, die ein Bild oder eine feste Farbe zeigen, die Hintergrundfarbe des Designs zeigen.</summary>
    public void UseDesignColor()
    {
        foreach (var master in _deck.Layouts.Select(layout => layout.Master).Distinct().ToList())
        {
            var old = Package.Tree(master).Element(P + "cSld")?.Element(P + "bg");
            if (old is null || !old.Descendants(A + "schemeClr").Any())
            {
                Set(master, new BackgroundInput { Color = "background" }, "design.colors");
            }
        }
    }

    /// <param name="part">Der Teil der Folie.</param>
    /// <param name="input">Ihr Hintergrund.</param>
    /// <param name="label">Wie Meldungen die Folie nennen.</param>
    /// <param name="place">Die Stelle im Aufruf.</param>
    public void Apply(string part, BackgroundInput input, string label, string place)
    {
        if (Clear(part))
        {
            DeckDesign.DropOverride(Package.Tree(part));
        }

        if (input.Color?.Trim().Equals("none", StringComparison.OrdinalIgnoreCase) != true)
        {
            design.KeepReadable(part, Set(part, input, place), label);
        }

        if (input.HideGraphics is { } hides)
        {
            Package.Tree(part).Set("showMasterSp", hides ? 0 : null);
        }
    }

    /// <returns>Ob es einen eigenen Hintergrund gab.</returns>
    private bool Clear(string part)
    {
        if (Package.Tree(part).Element(P + "cSld")?.Element(P + "bg") is not { } old)
        {
            return false;
        }

        var images = old.Descendants(A + "blip").Select(Pictures.IdOf).OfType<string>().ToList();
        old.Remove();
        images.ForEach(id => Pictures.DropIfUnused(Package, part, id));
        if (images.Count > 0)
        {
            Package.RemoveUnused();
        }

        return true;
    }

    /// <returns>Die mittlere Farbe des Hintergrunds.</returns>
    private SKColor Set(string part, BackgroundInput input, string place)
    {
        Clear(part);
        var (fill, color) = Fill(part, input, place);
        Package.Tree(part).Element(P + "cSld")!.AddFirst(new XElement(P + "bg", new XElement(P + "bgPr", fill, new XElement(A + "effectLst"))));
        return color;
    }

    private (XElement Fill, SKColor Color) Fill(string part, BackgroundInput input, string place)
    {
        var given = new[]
        {
            ("color", !string.IsNullOrWhiteSpace(input.Color)), ("gradient", input.Gradient is { Count: > 0 }),
            ("image", !string.IsNullOrWhiteSpace(input.Image)), ("diagram", !string.IsNullOrWhiteSpace(input.Diagram)),
        }.Where(entry => entry.Item2).Select(entry => entry.Item1).ToList();
        if (given.Count != 1)
        {
            throw new DocumentException($"{place} has {(given.Count == 0 ? "nothing to show" : string.Join(" and ", given))}. Pass exactly one of color, gradient, image or diagram.");
        }

        var theme = design.ThemeOf(part);
        switch (given[0])
        {
            case "color":
                var solid = new XElement(A + "solidFill", DeckColor.Element(input.Color!, $"{place}.color"));
                return (solid, theme.Color(solid) ?? SKColors.White);
            case "gradient":
                if (input.Gradient!.Count is < 2 or > 10)
                {
                    throw new DocumentException($"{place}.gradient needs two or more colors, such as ['1B1030', '0A1020'].");
                }

                var stops = input.Gradient.Select((color, index) => new XElement(
                    A + "gs", new XAttribute("pos", 100_000 * index / (input.Gradient.Count - 1)), DeckColor.Element(color, $"{place}.gradient[{index}]"))).ToList();
                var angle = (((input.Angle ?? 90) % 360) + 360) % 360;
                return (
                    new XElement(
                        A + "gradFill", new XAttribute("rotWithShape", 1), new XElement(A + "gsLst", stops),
                        new XElement(A + "lin", new XAttribute("ang", (int)Math.Round(angle * 60_000)), new XAttribute("scaled", 0))),
                    Mean([.. stops.Select(stop => theme.Color(stop) ?? SKColors.White)]));
            default:
                var isCode = given[0] == "diagram";
                var data = isCode ? Diagram.Draw(input.Diagram!, editor.Language) : editor.Image(input.Image!);
                if (isCode && PresentationEditor.TextIn(input.Diagram!) is { Length: > 0 } text)
                {
                    editor.Warnings.Add($"{place}.diagram draws text into the picture ({text}). Nobody can edit, search or translate it there. "
                        + "Draw only decoration, and put text into the title, placeholders and text boxes of the slide.");
                }

                var info = ImageInfo.Read(data);
                var id = Pictures.Add(Package, part, data, info);
                return (
                    new XElement(
                        A + "blipFill", new XAttribute("dpi", 0), new XAttribute("rotWithShape", 1), new XElement(A + "blip", new XAttribute(Ns.R + "embed", id)), Crop(info),
                        new XElement(A + "stretch", new XElement(A + "fillRect"))),
                    Mean(data));
        }
    }

    /// <summary>Beschneidet ein Bild, das ein anderes Seitenverhältnis hat als die Folie, statt es zu verzerren.</summary>
    private XElement Crop(ImageInfo info)
    {
        var share = info.WidthEmu / (double)info.HeightEmu / (_deck.Width / (double)_deck.Height);
        var (side, edge) = share > 1 ? ((1 - (1 / share)) / 2, 0.0) : (0, (1 - share) / 2);
        var crop = new XElement(A + "srcRect");
        foreach (var (name, value) in new[] { ("l", side), ("t", edge), ("r", side), ("b", edge) })
        {
            crop.Set(name, value > 0.001 ? (int)Math.Round(value * 100_000) : null);
        }

        return crop;
    }

    private static SKColor Mean(IReadOnlyCollection<SKColor> colors) => new(
        (byte)colors.Average(color => color.Red), (byte)colors.Average(color => color.Green), (byte)colors.Average(color => color.Blue));

    private static SKColor Mean(byte[] data)
    {
        using var bitmap = PictureConverter.Load(data, 64);
        // Wo das Bild durchsichtig ist, zeigt PowerPoint Weiß.
        return Mean([.. bitmap.Pixels.Select(pixel => Drawing.Brush.Mix(SKColors.White, pixel.WithAlpha(255), pixel.Alpha / 255f))]);
    }

    /// <summary>Große Flächen in Layouts verdecken den Hintergrund. Das Modell sieht sie nicht in der Liste der Formen einer Folie.</summary>
    private void ReportCovers()
    {
        var used = _deck.Slides.Select(_deck.LayoutOf).OfType<Layout>().Distinct().ToList();
        var sheets = used.Select(layout => (layout.Part, Name: $"layout \"{layout.Name}\"")).Concat(used.Select(layout => (Part: layout.Master, Name: "the master"))).Distinct();
        var found = sheets.SelectMany(sheet => _deck.Shapes(sheet.Part)
            .Where(shape => shape.Placeholder is null && !shape.IsHidden && shape.OwnBox is { } box && box.Width * (double)box.Height > 0.4 * _deck.Width * _deck.Height && IsFilled(shape))
            .Select(shape => $"\"{shape.Name}\" in {sheet.Name}")).ToList();
        if (found.Count > 0)
        {
            editor.Warnings.Add($"Large areas of the template cover the new background: {string.Join(", ", found.Take(6))}. If they should not be there, pass hide_graphics.");
        }
    }

    private static bool IsFilled(Shape shape) =>
        shape.Node.Name == P + "pic" || (Drawing.Brush.FillIn(shape.Format) is { } fill ? fill.Name.LocalName != "noFill" : shape.Node.Element(P + "style")?.Element(A + "fillRef").Int("idx") > 0);
}

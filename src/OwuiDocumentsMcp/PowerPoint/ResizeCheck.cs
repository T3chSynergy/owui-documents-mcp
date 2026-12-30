using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint.Drawing;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Wechselt das Folienformat und vergleicht danach jede Folie mit ihrem alten Stand. Text, der nur wenig zu groß ist,
/// verkleinert der Server wie PowerPoint. Den Rest nennt er dem Modell, denn wie eine Folie neu aufzuteilen ist, hängt
/// vom Inhalt ab.
/// </summary>
internal sealed class ResizeCheck(PresentationEditor editor)
{
    private const int MaxSlides = 200;
    private const int MaxListed = 40;
    private const int MaxPerSlide = 5;

    /// <summary>Kleiner als auf diesen Anteil macht der Server Text nicht. Sonst wirkt die Folie unruhig.</summary>
    private const double Smallest = 0.7;

    private const float EmuPerPoint = 12_700;

    private static readonly XNamespace A = Ns.A;

    private readonly Presentation _deck = editor.Deck;

    private Package Package => _deck.Package;

    private sealed record Seen(List<(Shape Shape, Box Area)> Areas, Dictionary<XElement, Tight> Texts);

    /// <param name="width">Die neue Breite der Folien.</param>
    /// <param name="label">Wie Meldungen eine Folie nennen. Ohne Namen ist sie gelöscht und bleibt ungenannt.</param>
    public void Apply(long width, Func<int, string?> label)
    {
        var (oldWidth, slides) = (_deck.Width, Math.Min(_deck.Slides.Count, MaxSlides));
        Dictionary<int, Seen> before;
        using (var painter = new SlidePainter(_deck))
        {
            before = Look(painter, Enumerable.Range(1, slides));
        }

        var resize = new SlideResize(_deck);
        resize.Apply(width);
        editor.Notes.Add($"The slides are now {Box.Cm(width)} × {Box.Cm(_deck.Height)} cm, before {Box.Cm(oldWidth)} × {Box.Cm(_deck.Height)} cm. Master, layouts and slides were adapted: text, tables and charts got another width, pictures and logos kept their proportions. "
            + "Positions in this call and in the new file mean the new size. Look at the slides with view_slides and rearrange with change_shapes what does not look good.");
        ReportCropped(resize, label);

        using var now = new SlidePainter(_deck);
        var issues = new List<string>();
        var smaller = new List<string>();
        foreach (var (number, old) in before)
        {
            try
            {
                var shrunk = Shrink(now, number, old);
                if (shrunk.Exists(entry => entry.IsShared))
                {
                    smaller.Add($"Master and layouts: {string.Join(", ", shrunk.Where(entry => entry.IsShared).Select(entry => entry.Text))}");
                }

                if (label(number) is not { } name)
                {
                    continue;
                }

                if (shrunk.Exists(entry => !entry.IsShared))
                {
                    smaller.Add($"{name}: {string.Join(", ", shrunk.Where(entry => !entry.IsShared).Select(entry => entry.Text))}");
                }

                if (Compare(old, Look(now, number), oldWidth) is { Count: > 0 } found)
                {
                    issues.Add($"{name}: {string.Join("; ", found.Take(MaxPerSlide))}{(found.Count > MaxPerSlide ? $"; and {found.Count - MaxPerSlide} more" : "")}.");
                }
            }
            catch (Exception error) when (error is not OutOfMemoryException)
            {
                // Die Prüfung ist eine Zugabe. Scheitert das Zeichnen, ist das Format trotzdem gewechselt.
            }
        }

        if (smaller.Count > 0)
        {
            editor.Notes.Add($"Text made smaller to fit: {Listed(smaller, "; ")}.");
        }

        editor.Warnings.AddRange(issues.Take(MaxListed));
        if (issues.Count > MaxListed || _deck.Slides.Count > MaxSlides)
        {
            editor.Warnings.Add($"Problems on {Math.Max(issues.Count - MaxListed, 0)} more slides are not listed{(_deck.Slides.Count > MaxSlides ? $", slides after {MaxSlides} were not checked" : "")}. Check the rest with view_slides.");
        }
    }

    private static string Listed(List<string> entries, string separator) =>
        string.Join(separator, entries.Take(MaxListed)) + (entries.Count > MaxListed ? $"{separator}and {entries.Count - MaxListed} more" : "");

    private void ReportCropped(SlideResize resize, Func<int, string?> label)
    {
        var slides = _deck.Slides;
        var found = new List<string>();
        foreach (var same in resize.Cropped.Distinct().GroupBy(entry => entry.Part, entry => entry.Name == "background" ? "the background" : $"\"{entry.Name}\""))
        {
            var number = slides.ToList().IndexOf(same.Key) + 1;
            var place = number > 0 ? label(number) : _deck.Layouts.FirstOrDefault(layout => layout.Part == same.Key) is { } layout ? $"Layout \"{layout.Name}\"" : "Master";
            if (place is not null)
            {
                found.Add($"{place}: {string.Join(", ", same)}");
            }
        }

        if (found.Count > 0)
        {
            editor.Warnings.Add($"Pictures that reach the edges of the slide were cropped, not stretched: {Listed(found, "; ")}. Check with view_slides that nothing important is cut off. A picture with text in it is better replaced by shapes and text.");
        }
    }

    private Dictionary<int, Seen> Look(SlidePainter painter, IEnumerable<int> slides)
    {
        var found = new Dictionary<int, Seen>();
        foreach (var number in slides)
        {
            try
            {
                found[number] = Look(painter, number);
            }
            catch (Exception error) when (error is not OutOfMemoryException)
            {
                // Eine Folie, die sich nicht zeichnen lässt, bleibt ungeprüft.
            }
        }

        return found;
    }

    private static Seen Look(SlidePainter painter, int number)
    {
        List<(Shape Shape, Box Area)> areas = [.. painter.Measure(number)];
        return new Seen(areas, painter.Texts.DistinctBy(entry => entry.Shape.Node).ToDictionary(entry => entry.Shape.Node));
    }

    // Text

    /// <summary>
    /// Die Größe, mit der ein Text wieder so gut passt wie vorher, als Anteil der jetzigen. 1, wenn nichts zu tun ist.
    /// </summary>
    private static double Wanted(Tight now, Tight? old)
    {
        // Was schon vorher überstand, darf im selben Maß weiter überstehen.
        var over = old is { Grows: false } ? Math.Max(old.Need - old.Room, 0) * (old.Room > 1 ? now.Room / old.Room : 1) : 0;
        var height = !now.Grows && now.Need > now.Room + over + SlidePainter.Tolerance ? Math.Clamp(Math.Sqrt((now.Room + over) / now.Need), 0.5, 0.97) : 1;
        return Math.Min(height, IsBroken(now, old) ? Math.Min(now.Broken!.Value.Share / (old?.Broken?.Share ?? 1), 0.98) : 1);
    }

    /// <summary>Ob ein Wort jetzt mitten darin umbricht, oder öfter als vorher.</summary>
    private static bool IsBroken(Tight now, Tight? old) => now.Broken is { } word && word.Share < (old?.Broken?.Share ?? 1) * 0.98;

    /// <summary>Text, der vorher passte, soll wieder passen. Textfelder, die mit ihrem Text wachsen, werden höher.</summary>
    /// <returns>Name und neue Größe, und ob der Text aus Layout oder Master stammt und damit für viele Folien gilt.</returns>
    private List<(string Text, bool IsShared)> Shrink(SlidePainter painter, int number, Seen old)
    {
        var scales = new Dictionary<XElement, (string Name, double First, double Now)>();
        var grown = new HashSet<XElement>();
        for (var round = 0; round < 6; round++)
        {
            var isChanged = false;
            foreach (var tight in Look(painter, number).Texts.Values)
            {
                // Tabellen und SmartArt haben keine Angabe, mit der sich ihr Text im Ganzen verkleinern lässt.
                var (shape, wanted) = (tight.Shape, Wanted(tight, old.Texts.GetValueOrDefault(tight.Shape.Node)));
                if (shape.Node.Name != Ns.P + "sp" || shape.Text?.Element(A + "bodyPr") is not { } body)
                {
                    continue;
                }

                if (wanted == 1)
                {
                    // Ein Rahmen, der mit dem Text wächst, hat keine feste Höhe. Kleiner wird sein Text nur, wenn ein Wort sonst zerbricht.
                    if (tight.Grows && tight.Need > tight.Room + 1 && !old.Texts.ContainsKey(shape.Node) && grown.Add(shape.Node)
                        && shape.Format?.Element(A + "xfrm") is { } transform && transform.Long("rot") == 0 && transform.Element(A + "ext") is { } extent)
                    {
                        extent.Set("cy", extent.Long("cy") + (long)((tight.Need - tight.Room) * EmuPerPoint));
                    }

                    continue;
                }

                var now = scales.TryGetValue(shape.Node, out var known) ? known.Now : body.Element(A + "normAutofit").Int("fontScale", 100_000) / 100_000.0;
                var first = known.Name is null ? now : known.First;
                var next = Math.Max(Math.Floor(now * wanted * 100) / 100, Math.Round(first * Smallest, 2));
                if (next >= now)
                {
                    continue;
                }

                PresentationEditor.ScaleText(body, next);
                scales[shape.Node] = (shape.Name, first, next);
                isChanged = true;
            }

            if (!isChanged)
            {
                break;
            }
        }

        var slide = Package.Tree(_deck.Slides[number - 1]);
        Match(slide, _deck.LayoutOf(_deck.Slides[number - 1]), scales);
        return [.. scales.Select(entry => ($"\"{entry.Value.Name}\" {Math.Round(100 * entry.Value.Now / entry.Value.First)} %", !entry.Key.Ancestors().Contains(slide)))];
    }

    /// <summary>Gleichartige Felder nebeneinander, etwa die Schritte eines Ablaufs, behalten untereinander dieselbe Schriftgröße.</summary>
    private void Match(XElement slide, Layout? layout, Dictionary<XElement, (string Name, double First, double Now)> scales)
    {
        var fields = slide.Descendants(Ns.P + "sp").Select(node => new Shape(node)).Where(shape => !shape.IsEmptyPlaceholder && Shape.PlainText(shape.Text).Trim().Length > 0 && shape.Text?.Element(A + "bodyPr") is not null);
        foreach (var same in fields.GroupBy(KindOf).Where(same => same.Count() > 1))
        {
            var smallest = same.Select(shape => scales.TryGetValue(shape.Node, out var known) ? known.Now / known.First : 1).Min();
            foreach (var shape in same.Where(_ => smallest < 1))
            {
                var body = shape.Text!.Element(A + "bodyPr")!;
                var first = scales.TryGetValue(shape.Node, out var known) ? known.First : body.Element(A + "normAutofit").Int("fontScale", 100_000) / 100_000.0;
                if (body.Element(A + "spAutoFit") is null)
                {
                    PresentationEditor.ScaleText(body, first * smallest);
                    scales[shape.Node] = (shape.Name, first, first * smallest);
                }
            }
        }

        // Auf einen Millimeter gerundet, denn von Hand gezeichnete Felder sind selten ganz gleich groß.
        (XElement? Parent, string? Kind, long Width, long Height) KindOf(Shape shape)
        {
            var box = _deck.Position(shape, layout);
            return (shape.Node.Parent, shape.Type ?? shape.Format?.Element(A + "prstGeom")?.Get("prst"), (box.Width + 18_000) / 36_000, (box.Height + 18_000) / 36_000);
        }
    }

    // Vergleich

    private List<string> Compare(Seen old, Seen now, long oldWidth)
    {
        var found = new List<string>();
        foreach (var tight in now.Texts.Values.Where(tight => Wanted(tight, old.Texts.GetValueOrDefault(tight.Shape.Node)) < 1))
        {
            found.Add(tight.Broken is { } word && IsBroken(tight, old.Texts.GetValueOrDefault(tight.Shape.Node))
                ? $"the word \"{word.Word}\" in \"{tight.Shape.Name}\" is wider than its box and breaks in the middle"
                : $"the text of \"{tight.Shape.Name}\" needs {Box.Cm((long)(tight.Need * EmuPerPoint))} cm height, but there is room for {Box.Cm((long)(tight.Room * EmuPerPoint))} cm");
        }

        var before = old.Areas.DistinctBy(entry => entry.Shape.Node).ToDictionary(entry => entry.Shape.Node, entry => entry.Area);
        foreach (var (shape, area) in now.Areas)
        {
            var sides = Outside(area, _deck.Width).Except(before.TryGetValue(shape.Node, out var was) ? Outside(was, oldWidth) : []).ToList();
            if (sides.Count > 0)
            {
                found.Add($"\"{shape.Name}\" now reaches beyond the slide ({string.Join(", ", sides)})");
            }
        }

        foreach (var (index, one) in now.Areas.Index())
        {
            foreach (var other in now.Areas.Skip(index + 1))
            {
                if (Covers(one.Area, other.Area) && !(before.TryGetValue(one.Shape.Node, out var first) && before.TryGetValue(other.Shape.Node, out var second) && Covers(first, second)))
                {
                    found.Add($"\"{one.Shape.Name}\" and \"{other.Shape.Name}\" now overlap");
                }
            }
        }

        return found;
    }

    private List<string> Outside(Box area, long width)
    {
        const long edge = 72_000;
        var found = new List<string>();
        void Check(bool isOutside, string side)
        {
            if (isOutside)
            {
                found.Add(side);
            }
        }

        Check(area.Left < -edge, "left");
        Check(area.Left + area.Width > width + edge, "right");
        Check(area.Top < -edge, "top");
        Check(area.Top + area.Height > _deck.Height + edge, "bottom");
        return found;
    }

    private static bool Covers(Box one, Box other)
    {
        // Zu gemessenem Text gehört ein Zuschlag für andere Schriften. Dass sich nur die Zuschläge berühren, zählt nicht.
        const long edge = 72_000;
        var (width, height) = (
            Math.Min(one.Left + one.Width, other.Left + other.Width) - Math.Max(one.Left, other.Left),
            Math.Min(one.Top + one.Height, other.Top + other.Height) - Math.Max(one.Top, other.Top));
        return width > edge && height > edge && width * (double)height > 0.15 * Math.Min(one.Width * (double)one.Height, other.Width * (double)other.Height);
    }
}

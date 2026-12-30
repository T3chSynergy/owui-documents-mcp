using OwuiDocumentsMcp.PowerPoint.Drawing;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Findet Text, der sich nach neuen Farben oder Hintergründen kaum noch abhebt. Der Server zeichnet die Folien dazu
/// klein und vergleicht die Schriftfarbe mit dem, was dahinter liegt. So erfährt es auch ein Modell, das keine Bilder
/// sieht. Was schon in der Vorlage schlecht zu lesen war, bleibt ungenannt.
/// </summary>
internal sealed class ReadableCheck
{
    /// <summary>Mehr Folien prüft der Server nicht, das dauert sonst zu lange.</summary>
    private const int MaxSlides = 40;

    private readonly Presentation _deck;
    private readonly Dictionary<int, IReadOnlyList<string>> _before;

    /// <param name="deck">Die Präsentation, bevor der Aufruf sie ändert.</param>
    public ReadableCheck(Presentation deck)
    {
        _deck = deck;
        _before = Seen();
    }

    /// <summary>Was dazugekommen ist, mit der Nummer der Folie in der neuen Datei.</summary>
    /// <param name="places">Welche Folie der Vorlage wo steht.</param>
    public IEnumerable<(int Slide, string Texts)> New(IReadOnlyList<SlidePlace> places) =>
        Seen().Select(entry => (entry.Key, string.Join("; ", entry.Value.Except(places.ElementAtOrDefault(entry.Key - 1).Old is { } old ? _before.GetValueOrDefault(old) ?? [] : []))))
            .Where(entry => entry.Item2.Length > 0);

    private Dictionary<int, IReadOnlyList<string>> Seen()
    {
        var found = new Dictionary<int, IReadOnlyList<string>>();
        try
        {
            using var painter = new SlidePainter(_deck);
            foreach (var number in Enumerable.Range(1, Math.Min(_deck.Slides.Count, MaxSlides)))
            {
                found[number] = painter.Unreadable(number);
            }
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            // Die Prüfung ist eine Zugabe. Scheitert das Zeichnen, soll die Änderung selbst trotzdem gelingen.
        }

        return found;
    }
}

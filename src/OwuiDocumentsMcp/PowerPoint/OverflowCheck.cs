using OwuiDocumentsMcp.PowerPoint.Drawing;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Findet Text, der nach den Änderungen eines Aufrufs nicht mehr in seinen Rahmen passt. Der Server misst dazu, was er
/// als Bild zeichnen würde. So erfährt es auch ein Modell, das keine Bilder sieht. Was schon in der Vorlage nicht
/// passte, bleibt ungenannt: Das hat nicht dieser Aufruf verursacht.
/// </summary>
internal sealed class OverflowCheck
{
    private readonly SlidePainter _painter;
    private readonly Dictionary<int, IReadOnlyList<string>> _before = [];

    /// <param name="painter">Zeichnet die Folien der Vorlage.</param>
    /// <param name="deck">Die Vorlage, bevor der Aufruf sie ändert.</param>
    /// <param name="slides">Die Nummern der Folien, die der Aufruf ändert.</param>
    public OverflowCheck(SlidePainter painter, Presentation deck, IEnumerable<int> slides)
    {
        _painter = painter;
        foreach (var number in slides.Where(number => number >= 1 && number <= deck.Slides.Count).Distinct())
        {
            // Eine Folie, die sich nicht zeichnen lässt, bleibt ungeprüft.
            if (Seen(number) is { } hints)
            {
                _before[number] = hints;
            }
        }
    }

    /// <summary>Was seit dem Anfang dazugekommen ist, mit der Nummer der Folie in der Vorlage.</summary>
    public IEnumerable<(int Slide, string Hint)> New() =>
        _before.SelectMany(entry => (Seen(entry.Key) ?? []).Except(entry.Value).Select(hint => (entry.Key, hint)));

    private List<string>? Seen(int number)
    {
        try
        {
            return [.. _painter.Hints(number).Where(hint => hint.StartsWith("the text of ", StringComparison.Ordinal))];
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            // Die Prüfung ist eine Zugabe. Scheitert das Zeichnen, soll die Änderung selbst trotzdem gelingen.
            return null;
        }
    }
}

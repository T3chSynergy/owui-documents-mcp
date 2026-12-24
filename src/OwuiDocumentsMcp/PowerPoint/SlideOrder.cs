using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Eine Folie der fertigen Präsentation: eine vorhandene (ab 1) oder eine neue (ab 0).</summary>
internal readonly record struct SlidePlace(int? Old, int? New);

/// <summary>Berechnet die Reihenfolge der Folien, wenn einige wegfallen, umziehen oder dazukommen.</summary>
internal static class SlideOrder
{
    /// <param name="total">Anzahl vorhandener Folien. Alle Nummern in den Angaben meinen sie.</param>
    /// <param name="deleted">Auswahl wie "4" oder "2,5-7".</param>
    /// <param name="order">Neue Reihenfolge wie "1,3,2,4-9".</param>
    /// <param name="after">Zu jeder neuen Folie die vorhandene, auf die sie folgt. 0 heißt ganz vorn, ohne Angabe ans Ende.</param>
    /// <param name="added">Wie viele davon ganz neu sind. Die übrigen sind Kopien.</param>
    public static List<SlidePlace> Plan(int total, string? deleted, string? order, IReadOnlyList<int?> after, int added = int.MaxValue)
    {
        var gone = string.IsNullOrWhiteSpace(deleted) ? [] : Selection.Parse(deleted, total, "delete_slides", "slides").ToHashSet();
        var sequence = Enumerable.Range(1, total).ToList();
        if (!string.IsNullOrWhiteSpace(order))
        {
            sequence = Ordered(total, order, gone);
            // Eine gelöschte Folie behält ihren Platz, bis feststeht, was an ihre Stelle tritt.
            foreach (var number in gone.Order())
            {
                var before = Enumerable.Range(1, number - 1).LastOrDefault(sequence.Contains);
                sequence.Insert(before == 0 ? 0 : sequence.IndexOf(before) + 1, number);
            }
        }

        var places = new List<SlidePlace>();
        void AddNew(int? number) =>
            places.AddRange(after.Index().Where(entry => entry.Item == number).Select(entry => new SlidePlace(null, entry.Index)));

        foreach (var (index, number) in after.Index())
        {
            if (number < 0 || number > total)
            {
                throw new DocumentException($"{(index < added ? $"slides[{index}]" : $"copy_slides[{index - added}]")}.after_slide: slide {number} does not exist. Use 0 to {total}, or leave it out for the end.");
            }
        }

        AddNew(0);
        foreach (var number in sequence)
        {
            if (!gone.Contains(number))
            {
                places.Add(new SlidePlace(number, null));
            }

            AddNew(number);
        }

        AddNew(null);
        return places.Count > 0 || total == 0 ? places : throw new DocumentException("delete_slides takes all slides. Keep one or pass new `slides`.");
    }

    private static List<int> Ordered(int total, string order, HashSet<int> gone)
    {
        var sequence = Selection.All(order, total, "slide_order", "slides").Where(number => !gone.Contains(number)).ToList();
        if (sequence.GroupBy(number => number).FirstOrDefault(group => group.Count() > 1) is { } twice)
        {
            throw new DocumentException($"slide_order: slide {twice.Key} appears twice. To duplicate a slide use copy_slides.");
        }

        var missing = Enumerable.Range(1, total).Where(number => !gone.Contains(number) && !sequence.Contains(number)).ToList();
        return missing.Count == 0 ? sequence : throw new DocumentException(
            $"slide_order must name every remaining slide, but {Selection.Show(missing)} {(missing.Count == 1 ? "is" : "are")} missing. To remove slides use delete_slides.");
    }
}

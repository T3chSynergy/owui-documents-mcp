using System.Globalization;

namespace OwuiDocumentsMcp.Office;

/// <summary>Auswahl von Folien, Blöcken oder Zeilen, wie ein Modell sie schreibt: "3", "2-5" oder "1,4-6".</summary>
internal static class Selection
{
    /// <summary>Die ausgewählten Nummern, jede nur einmal.</summary>
    /// <param name="wanted">Die Auswahl.</param>
    /// <param name="total">Höchste mögliche Nummer.</param>
    /// <param name="place">Name des Arguments für die Meldung.</param>
    /// <param name="things">Was ausgewählt wird, z. B. "slides".</param>
    public static List<int> Parse(string wanted, int total, string place, string things) => [.. All(wanted, total, place, things).Distinct()];

    /// <summary>Die Nummern genau in der Reihenfolge der Auswahl.</summary>
    public static List<int> All(string wanted, int total, string place, string things)
    {
        var numbers = new List<int>();
        foreach (var part in Tidy(wanted).Split(','))
        {
            var ends = part.Split('-');
            if (ends.Length > 2 || !ends.All(end => end.Length is > 0 and < 8 && end.All(char.IsAsciiDigit)))
            {
                throw new DocumentException($"{place}: '{wanted}' is not a selection such as '3', '2-5' or '1,4-6'.");
            }

            var (first, last) = (int.Parse(ends[0], CultureInfo.InvariantCulture), int.Parse(ends[^1], CultureInfo.InvariantCulture));
            if (first < 1 || first > last || last > total)
            {
                throw new DocumentException($"{place}: {part} is out of range. There are {total} {things}.");
            }

            numbers.AddRange(Enumerable.Range(first, last - first + 1));
        }

        return numbers;
    }

    /// <summary>Manche Modelle schreiben "[2, 3]", "2 – 5" oder eine Liste als Text: ["2-5", "8"].</summary>
    public static string Tidy(string wanted) => string.Concat(wanted.Where(sign => sign is not ('[' or ']' or '"' or '\'' or ' ' or '\t' or '\n' or '\r')))
        .Replace('–', '-').Replace(';', ',');

    /// <summary>Ein Inhalt für eine Zeile oder Spalte, die derselbe Aufruf löscht. Er wäre sonst ohne Hinweis verloren.</summary>
    /// <param name="place">Das Argument mit dem Inhalt.</param>
    /// <param name="line">Die gelöschte Zeile oder Spalte, z. B. "row 4".</param>
    public static DocumentException Deleted(string place, string line) => new(
        $"{place} is in {line}, which this call deletes. All rows and columns are numbered as you read them, before anything is deleted or added. Correct the place, or leave it empty.");

    /// <summary>Nummern in Kurzform, z. B. "2-5, 8".</summary>
    public static string Show(IEnumerable<int> numbers) => Start(numbers, int.MaxValue).Text;

    /// <summary>
    /// Wie <see cref="Show"/>, aber von sehr vielen Bereichen nur die ersten: Ein langes Dokument kann Hunderte haben, und
    /// jeder kostet das Modell Platz. Dazu die Zahl der Nummern, die nicht mehr genannt sind.
    /// </summary>
    public static (string Text, int Left) Start(IEnumerable<int> numbers, int most = 30)
    {
        var ranges = new List<(int First, int Last)>();
        foreach (var number in numbers.Order())
        {
            if (ranges.Count > 0 && ranges[^1].Last == number - 1)
            {
                ranges[^1] = (ranges[^1].First, number);
            }
            else
            {
                ranges.Add((number, number));
            }
        }

        var text = string.Join(", ", ranges.Take(most).Select(range => range.First == range.Last ? $"{range.First}" : $"{range.First}-{range.Last}"));
        return (text, ranges.Skip(most).Sum(range => range.Last - range.First + 1));
    }
}

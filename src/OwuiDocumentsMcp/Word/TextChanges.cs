using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Ein Stück Text, das als Ganzes bleibt oder sich ändert: ein Wort mit seinem Aussehen oder etwas Festes wie ein Bild.
/// </summary>
internal readonly record struct Token(string Text, string Look = "", bool IsFixed = false);

/// <summary>
/// Findet die geänderten Wörter zwischen zwei Fassungen eines Textes. So ist nicht der ganze Satz als Änderung markiert,
/// wenn das Modell ihn mit einem einzigen neuen Wort zurückgibt.
/// </summary>
internal static partial class TextChanges
{
    /// <summary>Ab dieser Größe des Vergleichs gilt der ganze Text als geändert.</summary>
    private const int MaxCells = 1_000_000;

    /// <summary>Stellen im alten Text mit dem, was dort stehen soll.</summary>
    public static List<(int Start, int End, string Text)> Between(string before, string after)
    {
        var (old, now) = (Split(before).ToList(), Split(after).ToList());
        var changes = Between([.. old.Select(word => new Token(word))], [.. now.Select(word => new Token(word))]);
        return
        [
            .. changes.Select(change => (
                old.Take(change.Start).Sum(word => word.Length),
                old.Take(change.End).Sum(word => word.Length),
                string.Concat(now.Take(change.NewEnd).Skip(change.NewStart)))),
        ];
    }

    /// <summary>Zerlegt Text in Wörter, Abstände und einzelne Zeichen.</summary>
    public static IEnumerable<string> Split(string text) => Word().Matches(text).Select(match => match.Value);

    /// <summary>Stücke der alten Fassung mit den Stücken, die an ihre Stelle treten.</summary>
    public static List<(int Start, int End, int NewStart, int NewEnd)> Between(IReadOnlyList<Token> old, IReadOnlyList<Token> now)
    {
        var changes = new List<(int Start, int End, int NewStart, int NewEnd)>();
        if (old.SequenceEqual(now))
        {
            return changes;
        }

        var kept = 0;
        var (from, to) = (0, 0); // Bis hierher ist der alte und der neue Text abgeglichen.
        var stretches = (long)old.Count * now.Count > MaxCells ? [] : Common(old, now);
        foreach (var (left, right, count) in stretches)
        {
            var words = old.Skip(left).Take(count).ToList();
            // Ein Leerzeichen oder Komma zwischen zwei geänderten Wörtern gehört zur Änderung.
            var isEdge = left == 0 || left + count == old.Count;
            if (!isEdge && !words.Exists(word => word.IsFixed || word.Text.Any(char.IsLetterOrDigit)))
            {
                continue;
            }

            Add(left, right, count);
            kept += Length(words);
        }

        Add(old.Count, now.Count, 0);
        if (kept * 3 >= Math.Min(Length(old), Length(now)))
        {
            return changes;
        }

        // Von einem neu geschriebenen Satz blieben sonst nur einzelne Füllwörter stehen.
        changes.Clear();
        (from, to) = (0, 0);
        var (oldFixed, newFixed) = (Fixed(old), Fixed(now));
        foreach (var (left, right, count) in Common([.. oldFixed.Select(index => old[index])], [.. newFixed.Select(index => now[index])]))
        {
            for (var step = 0; step < count; step++)
            {
                Add(oldFixed[left + step], newFixed[right + step], 1);
            }
        }

        Add(old.Count, now.Count, 0);
        return changes;

        void Add(int left, int right, int count)
        {
            if (left > from || right > to)
            {
                changes.Add((from, left, to, right));
            }

            (from, to) = (left + count, right + count);
        }

        static int Length(IEnumerable<Token> words) => words.Sum(word => word.Text.Length);

        static List<int> Fixed(IReadOnlyList<Token> words) => [.. Enumerable.Range(0, words.Count).Where(index => words[index].IsFixed)];
    }

    /// <summary>Gemeinsame Stücke in der Reihenfolge des Textes (längste gemeinsame Teilfolge).</summary>
    private static List<(int Left, int Right, int Count)> Common(IReadOnlyList<Token> old, IReadOnlyList<Token> now)
    {
        var length = new int[old.Count + 1, now.Count + 1];
        for (var i = old.Count - 1; i >= 0; i--)
        {
            for (var j = now.Count - 1; j >= 0; j--)
            {
                length[i, j] = old[i] == now[j] ? length[i + 1, j + 1] + 1 : Math.Max(length[i + 1, j], length[i, j + 1]);
            }
        }

        var found = new List<(int Left, int Right, int Count)>();
        for (var (i, j) = (0, 0); i < old.Count && j < now.Count;)
        {
            if (old[i] == now[j])
            {
                if (found.Count > 0 && found[^1] is var last && last.Left + last.Count == i && last.Right + last.Count == j)
                {
                    found[^1] = last with { Count = last.Count + 1 };
                }
                else
                {
                    found.Add((i, j, 1));
                }

                i++;
                j++;
            }
            else if (length[i + 1, j] >= length[i, j + 1])
            {
                i++;
            }
            else
            {
                j++;
            }
        }

        return found;
    }

    [GeneratedRegex(@"\w+|\s+|[\ud800-\udbff][\udc00-\udfff]|[^\w\s]", RegexOptions.Singleline)]
    private static partial Regex Word();
}

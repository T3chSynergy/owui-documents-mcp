using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Word;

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
        if (before == after)
        {
            return [];
        }

        var (old, now) = (Split(before), Split(after));
        if ((long)old.Count * now.Count > MaxCells)
        {
            return [(0, before.Length, after)];
        }

        var changes = new List<(int Start, int End, string Text)>();
        var kept = 0;
        var (from, to) = (0, 0); // Bis hierher ist der alte und der neue Text abgeglichen.
        foreach (var (left, right, count) in Common(old, now))
        {
            var text = string.Concat(old.Skip(left).Take(count));
            // Ein Leerzeichen oder Komma zwischen zwei geänderten Wörtern gehört zur Änderung.
            var isEdge = left == 0 || left + count == old.Count;
            if (!isEdge && !text.Any(char.IsLetterOrDigit))
            {
                continue;
            }

            Add(left, right);
            (from, to) = (left + count, right + count);
            kept += text.Length;
        }

        Add(old.Count, now.Count);

        // Von einem neu geschriebenen Satz blieben sonst nur einzelne Füllwörter stehen.
        return kept * 3 < Math.Min(before.Length, after.Length) ? [(0, before.Length, after)] : changes;

        void Add(int left, int right)
        {
            if (left > from || right > to)
            {
                var start = old.Take(from).Sum(word => word.Length);
                changes.Add((start, start + old.Skip(from).Take(left - from).Sum(word => word.Length), string.Concat(now.Skip(to).Take(right - to))));
            }
        }
    }

    private static List<string> Split(string text) => [.. Word().Matches(text).Select(match => match.Value)];

    /// <summary>Gemeinsame Stücke in der Reihenfolge des Textes (längste gemeinsame Teilfolge).</summary>
    private static List<(int Left, int Right, int Count)> Common(List<string> old, List<string> now)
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

    [GeneratedRegex(@"\w+|\s+|[^\w\s]", RegexOptions.Singleline)]
    private static partial Regex Word();
}

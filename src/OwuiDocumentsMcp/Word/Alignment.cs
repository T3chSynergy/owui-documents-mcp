namespace OwuiDocumentsMcp.Word;

/// <summary>Ordnet einander ähnliche Einträge zweier Listen zu, ohne ihre Reihenfolge zu verletzen.</summary>
internal static class Alignment
{
    /// <summary>Ab dieser Größe des Vergleichs gilt alles als neu.</summary>
    private const int MaxCells = 250_000;

    /// <param name="old">Anzahl alter Einträge.</param>
    /// <param name="now">Anzahl neuer Einträge.</param>
    /// <param name="score">Wie gut zwei Einträge zusammenpassen. Null oder weniger heißt gar nicht.</param>
    public static List<(int Old, int New)> Find(int old, int now, Func<int, int, double> score)
    {
        var pairs = new List<(int Old, int New)>();
        if ((long)old * now > MaxCells)
        {
            return pairs;
        }

        var best = new double[old + 1, now + 1];
        var scores = new double[old, now];
        for (var i = old - 1; i >= 0; i--)
        {
            for (var j = now - 1; j >= 0; j--)
            {
                scores[i, j] = score(i, j);
                best[i, j] = Math.Max(Math.Max(best[i + 1, j], best[i, j + 1]), scores[i, j] > 0 ? best[i + 1, j + 1] + scores[i, j] : 0);
            }
        }

        for (var (i, j) = (0, 0); i < old && j < now;)
        {
            if (scores[i, j] > 0 && best[i, j] <= best[i + 1, j + 1] + scores[i, j])
            {
                pairs.Add((i++, j++));
            }
            else if (best[i + 1, j] >= best[i, j + 1])
            {
                i++;
            }
            else
            {
                j++;
            }
        }

        return pairs;
    }

    /// <summary>Anteil gemeinsamer Wörter von 0 bis 1.</summary>
    public static double Likeness(Dictionary<string, int> words, Dictionary<string, int> others)
    {
        var total = words.Values.Sum() + others.Values.Sum();
        return total == 0 ? 0 : 2.0 * words.Sum(entry => Math.Min(entry.Value, others.GetValueOrDefault(entry.Key))) / total;
    }
}

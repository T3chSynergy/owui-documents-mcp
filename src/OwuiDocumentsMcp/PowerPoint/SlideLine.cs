using System.Text.RegularExpressions;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

internal enum LineKind
{
    /// <summary>Ohne Aufzählungszeichen.</summary>
    Plain,
    Bullet,
    Number,

    /// <summary>So, wie es der Platzhalter vorgibt.</summary>
    AsPrepared,
}

/// <summary>Eine Zeile Folientext mit ihrer Ebene.</summary>
internal sealed partial record SlideLine(string Text, int Level, LineKind Kind)
{
    /// <summary>Ob die Zeile eine neue Gruppe beginnt und deshalb Abstand nach oben bekommt.</summary>
    public bool StartsGroup { get; init; }

    /// <summary>Zerlegt Text mit "- " und Einrückung in Absätze.</summary>
    public static List<SlideLine> Split(string text)
    {
        var lines = new List<SlideLine>();
        var isAfterGap = false;
        foreach (var row in Xml.Clean(text).Split('\n'))
        {
            if (string.IsNullOrWhiteSpace(row))
            {
                isAfterGap = lines.Count > 0;
                continue;
            }

            var raw = Indent().Replace(row, margin => margin.Value.Replace("\t", "  ", StringComparison.Ordinal));
            var line = ListItem().Match(raw) is { Success: true } item
                ? new SlideLine(item.Groups[4].Value.Trim(), Math.Min(item.Groups[1].Length / 2, 4), item.Groups[2].Success ? LineKind.Bullet : LineKind.Number)
                : Heading().Match(raw) is { Success: true } heading
                    ? new SlideLine($"**{heading.Groups[1].Value.Trim()}**", 0, LineKind.Plain)
                    : new SlideLine(raw.Trim(), 0, LineKind.Plain);
            lines.Add(line with { StartsGroup = isAfterGap });
            isAfterGap = false;
        }

        // Eine Leerzeile nach jeder Zeile ist nur die Gewohnheit aus Markdown. Erst wo sie Gruppen von Zeilen trennt, ist ein Abstand gemeint.
        return lines.Skip(1).All(line => line.StartsGroup) ? lines.ConvertAll(line => line with { StartsGroup = false }) : lines;
    }

    [GeneratedRegex(@"^\s+")]
    private static partial Regex Indent();

    [GeneratedRegex(@"^(\s*)(?:([-*•–])|(\d+)[.)])\s+(.*)$")]
    private static partial Regex ListItem();

    [GeneratedRegex(@"^\s*#{1,6}\s+(.*?)\s*#*$")]
    private static partial Regex Heading();
}

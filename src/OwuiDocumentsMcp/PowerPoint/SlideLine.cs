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
    /// <summary>Zerlegt Text mit "- " und Einrückung in Absätze.</summary>
    public static List<SlideLine> Split(string text)
    {
        var lines = new List<SlideLine>();
        foreach (var row in Xml.Clean(text).Split('\n').Where(line => !string.IsNullOrWhiteSpace(line)))
        {
            var raw = Indent().Replace(row, margin => margin.Value.Replace("\t", "  ", StringComparison.Ordinal));
            if (ListItem().Match(raw) is { Success: true } item)
            {
                lines.Add(new SlideLine(item.Groups[4].Value.Trim(), Math.Min(item.Groups[1].Length / 2, 4), item.Groups[2].Success ? LineKind.Bullet : LineKind.Number));
            }
            else if (Heading().Match(raw) is { Success: true } heading)
            {
                lines.Add(new SlideLine($"**{heading.Groups[1].Value.Trim()}**", 0, LineKind.Plain));
            }
            else
            {
                lines.Add(new SlideLine(raw.Trim(), 0, LineKind.Plain));
            }
        }

        return lines;
    }

    [GeneratedRegex(@"^\s+")]
    private static partial Regex Indent();

    [GeneratedRegex(@"^(\s*)(?:([-*•–])|(\d+)[.)])\s+(.*)$")]
    private static partial Regex ListItem();

    [GeneratedRegex(@"^\s*#{1,6}\s+(.*?)\s*#*$")]
    private static partial Regex Heading();
}

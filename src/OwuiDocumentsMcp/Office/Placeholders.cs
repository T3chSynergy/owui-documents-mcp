using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Ein Eintrag der Liste, über die sich eine Tabellenzeile wiederholt.</summary>
internal sealed record RowItem(string List, int Index, object? Entry);

/// <summary>
/// {{Platzhalter}} in Vorlagen, gleich für alle drei Formate.
/// <code>
/// {{name}}         ein Wert, auch verschachtelt als {{kunde.ort}}
/// {{liste.preis}}  ist "liste" eine Liste, wiederholt sich die Tabellenzeile für jeden Eintrag
/// {{liste.#}}      laufende Nummer des Eintrags
/// </code>
/// </summary>
internal static partial class Placeholders
{
    public static List<string> Tokens(string text) =>
        text.Contains("{{", StringComparison.Ordinal) ? [.. Token().Matches(text).Select(m => m.Groups[1].Value)] : [];

    /// <summary>Ob der Text nur aus einem einzigen Platzhalter besteht.</summary>
    public static bool IsAlone(string text) => Alone().IsMatch(text);

    public static string AsText(object? value) => value switch
    {
        null => "",
        string text => text,
        bool flag => flag ? "true" : "false",
        double number => number.ToString("R", CultureInfo.InvariantCulture),
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
        List<object?> list when list.Any(entry => entry is List<object?> or Dictionary<string, object?>) =>
            throw new DocumentException(
                "A list of objects fills table rows. Put placeholders such as {{items.name}} into one row of a table "
                + "in the template."),
        List<object?> list => string.Join(", ", list.Select(AsText)),
        Dictionary<string, object?> entry => throw new DocumentException(
            "An object cannot be shown as text. Address its fields, for example {{name."
            + (entry.Keys.FirstOrDefault() ?? "field") + "}}."),
        _ => value.ToString() ?? "",
    };

    /// <summary>
    /// Ersetzt Textstellen, die über mehrere Textknoten verteilt sind. Office zerlegt Text beliebig in Abschnitte,
    /// deshalb liegt ein Platzhalter oft in mehreren. Der neue Text übernimmt das Format des ersten.
    /// </summary>
    public static void ReplaceSpans(IReadOnlyList<XElement> nodes, IEnumerable<(int Start, int End, string Text)> spans)
    {
        foreach (var (start, end, text) in spans.OrderByDescending(span => span.Start))
        {
            var position = 0;
            foreach (var node in nodes)
            {
                var old = node.Value;
                var left = Math.Max(start - position, 0);
                var right = Math.Min(end - position, old.Length);
                var startsHere = position <= start && start < position + old.Length;
                if (startsHere || left < right)
                {
                    node.Value = old[..left] + (startsHere ? text : "") + old[Math.Max(right, left)..];
                }

                position += old.Length;
            }
        }
    }

    /// <summary>Füllt alle Platzhalter in diesen Textknoten. Unbekannte bleiben sichtbar stehen.</summary>
    public static bool Substitute(IReadOnlyList<XElement> nodes, Values values, RowItem? item = null)
    {
        var spans = new List<(int, int, string)>();
        foreach (Match match in Token().Matches(nodes.TextOf()))
        {
            if (values.TryResolve(match.Groups[1].Value, item, out var value))
            {
                spans.Add((match.Index, match.Index + match.Length, AsText(value)));
            }
        }

        ReplaceSpans(nodes, spans);
        return spans.Count > 0;
    }

    /// <summary>Ersetzt wörtlichen Text, etwa um ein fertiges Dokument zu korrigieren. Zählt die Treffer mit.</summary>
    /// <param name="nodes">Die Textknoten eines Absatzes.</param>
    /// <param name="replacements">Alter und neuer Wortlaut.</param>
    /// <param name="counts">Treffer je altem Wortlaut.</param>
    /// <param name="replaceSpans">Schreibt den neuen Text, gewöhnlich <see cref="ReplaceSpans"/>.</param>
    public static bool ReplaceLiterals(
        IReadOnlyList<XElement> nodes,
        IEnumerable<KeyValuePair<string, string>> replacements,
        IDictionary<string, int> counts,
        Action<IReadOnlyList<XElement>, IEnumerable<(int Start, int End, string Text)>>? replaceSpans = null)
    {
        var changed = false;
        foreach (var (old, text) in replacements)
        {
            if (old.Length == 0)
            {
                throw new DocumentException("The text to replace must not be empty.");
            }

            var content = nodes.TextOf();
            var spans = new List<(int, int, string)>();
            for (var at = content.IndexOf(old, StringComparison.Ordinal); at >= 0; at = content.IndexOf(old, at + old.Length, StringComparison.Ordinal))
            {
                spans.Add((at, at + old.Length, text));
            }

            (replaceSpans ?? ReplaceSpans)(nodes, spans);
            counts[old] += spans.Count;
            changed |= spans.Count > 0;
        }

        return changed;
    }

    [GeneratedRegex(@"\{\{\s*([^{}]+?)\s*\}\}")]
    private static partial Regex Token();

    [GeneratedRegex(@"^\s*\{\{[^{}]+\}\}\s*$")]
    private static partial Regex Alone();
}

/// <summary>Die Werte für ein Dokument. Merkt sich, was verwendet wurde, damit Lücken gemeldet werden können.</summary>
internal sealed class Values(IReadOnlyDictionary<string, object?>? data)
{
    private readonly Dictionary<string, object?> _data = data is null ? [] : new(data);
    private readonly HashSet<string> _used = new(StringComparer.OrdinalIgnoreCase);

    public SortedSet<string> Unfilled { get; } = new(StringComparer.Ordinal);

    public IReadOnlyList<string> Unused => [.. _data.Keys.Where(key => !_used.Contains(key.Trim()))];

    public void Set(string name, object? value)
    {
        foreach (var key in _data.Keys.Where(key => key.Equals(name, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            _data.Remove(key);
        }

        _data[name] = value;
    }

    /// <summary>Sucht den Wert zu einem Platzhalter, ohne eine Lücke zu vermerken.</summary>
    public bool TryFind(string token, RowItem? item, out object? value)
    {
        var (head, rest) = Split(token);
        if (item is not null && rest is not null && head.Equals(item.List, StringComparison.OrdinalIgnoreCase))
        {
            value = item.Index + 1L;
            return rest == "#" || Walk(item.Entry, rest, out value);
        }

        var found = Walk(_data, token, out value);
        if (found)
        {
            // Der Wert kann auch unter dem ganzen Namen stehen, etwa "kunde.ort".
            _used.Add(head);
            _used.Add(token.Trim());
        }

        return found;
    }

    public bool TryResolve(string token, RowItem? item, out object? value)
    {
        var found = TryFind(token, item, out value);
        if (!found)
        {
            Unfilled.Add(token);
        }

        return found;
    }

    /// <summary>Die Liste, über die sich eine Zeile mit diesen Platzhaltern wiederholt.</summary>
    public (string Name, List<object?> Entries)? ListFor(IEnumerable<string> tokens)
    {
        var lists = new SortedDictionary<string, List<object?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var token in tokens)
        {
            var (head, rest) = Split(token);
            if (rest is not null && Walk(_data, head, out var value) && value is List<object?> entries)
            {
                lists[head] = entries;
            }
        }

        if (lists.Count > 1)
        {
            throw new DocumentException($"One table row can repeat over one list only, found {string.Join(", ", lists.Keys)}.");
        }

        if (lists.Count == 0)
        {
            return null;
        }

        var (name, list) = lists.First();
        _used.Add(name);
        return (name, list);
    }

    private static (string Head, string? Tail) Split(string token)
    {
        var dot = token.IndexOf('.', StringComparison.Ordinal);
        return dot < 0 ? (token.Trim(), null) : (token[..dot].Trim(), token[(dot + 1)..].Trim());
    }

    private static bool Walk(object? data, string path, out object? value)
    {
        value = null;
        if (data is not Dictionary<string, object?> entry)
        {
            return false;
        }

        if (Get(entry, path, out value))
        {
            return true;
        }

        var (head, rest) = Split(path);
        return rest is not null && Get(entry, head, out var inner) && Walk(inner, rest, out value);
    }

    private static bool Get(Dictionary<string, object?> entry, string name, out object? value)
    {
        foreach (var (key, found) in entry)
        {
            if (key.Trim().Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                value = found;
                return true;
            }
        }

        value = null;
        return false;
    }
}

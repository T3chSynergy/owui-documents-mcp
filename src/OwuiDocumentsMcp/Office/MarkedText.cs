using System.Text;

namespace OwuiDocumentsMcp.Office;

/// <summary>
/// Sammelt Text mit seinem Aussehen und zeigt fett, kursiv und durchgestrichen als Markdown. Office zerlegt Text beliebig
/// in Abschnitte. Benachbarte mit demselben Aussehen lesen sich als einer.
/// </summary>
internal sealed class MarkedText
{
    private readonly StringBuilder _text = new();
    private readonly List<(int Start, string Look)> _looks = [];
    private readonly List<string> _signs = []; // Das eigene Aussehen jedes Zeichens.

    /// <param name="text">Der Text.</param>
    /// <param name="look">Fett, kursiv und durchgestrichen als Buchstaben b, i und s.</param>
    public void Write(string text, string look)
    {
        if (_looks.Count == 0)
        {
            _looks.Add((_text.Length, look));
        }
        else if (look != _looks[^1].Look && text.Any(char.IsLetterOrDigit))
        {
            // Leerzeichen und Satzzeichen übernehmen das Aussehen des Wortes daneben.
            var start = _looks[^1].Start;
            if (Enumerable.Range(start, _text.Length - start).Any(index => char.IsLetterOrDigit(_text[index])))
            {
                _looks.Add((_text.Length, look));
            }
            else
            {
                _looks[^1] = (start, look);
            }
        }

        _text.Append(text);
        _signs.AddRange(Enumerable.Repeat(look, text.Length));
    }

    /// <summary>Der gesammelte Text mit seinen Auszeichnungen. Danach beginnt ein neuer.</summary>
    /// <param name="before">Das Zeichen davor.</param>
    /// <param name="next">Das Zeichen danach.</param>
    public string Take(char before = ' ', char next = ' ')
    {
        var text = _text.ToString();
        var result = new StringBuilder();
        var place = 0;
        foreach (var (at, mark) in Marks(text, before, next))
        {
            result.Append(text, place, at - place).Append(mark);
            place = at;
        }

        _text.Clear();
        _looks.Clear();
        _signs.Clear();
        return result.Append(text, place, text.Length - place).ToString();
    }

    /// <summary>Die Sternchen und Tilden für fetten, kursiven und durchgestrichenen Text, richtig ineinander geschachtelt.</summary>
    private List<(int At, string Mark)> Marks(string text, char before, char next)
    {
        var spans = new List<(int Start, int End, char Sign)>();
        foreach (var sign in "bis")
        {
            for (var index = 0; index < _looks.Count; index++)
            {
                if (_looks[index].Look.Contains(sign))
                {
                    var start = _looks[index].Start;
                    while (index + 1 < _looks.Count && _looks[index + 1].Look.Contains(sign))
                    {
                        index++;
                    }

                    Add(start, index + 1 < _looks.Count ? _looks[index + 1].Start : text.Length, sign);
                }
            }
        }

        // Was sich nur teilweise überdeckt, wird an der Grenze geteilt.
        for (var index = 0; index < spans.Count; index++)
        {
            var (start, end, sign) = spans[index];
            if (spans.Find(other => other.Start < start && other.End > start && other.End < end) is { End: > 0 } other)
            {
                spans.RemoveAt(index);
                Add(start, other.End, sign);
                Add(other.End, end, sign);
                index = -1;
            }
        }

        // Endet mitten im Wort eine Auszeichnung und beginnt eine andere, wären die Sternchen nicht zu unterscheiden.
        spans.RemoveAll(span => span.Sign != 's' && spans.Exists(other => other.End == span.Start && other.Sign != 's'));
        return [.. spans.Select(span => (At: span.End, IsStart: false, span.Sign, Other: span.Start, Size: span.End - span.Start))
            .Concat(spans.Select(span => (At: span.Start, IsStart: true, span.Sign, Other: span.End, Size: span.Start - span.End)))
            .OrderBy(entry => entry.At).ThenBy(entry => entry.IsStart).ThenBy(entry => entry.Size).ThenBy(entry => entry.IsStart ? entry.Sign : -entry.Sign)
            .Select(entry => (entry.At, entry.Sign switch { 'b' => "**", 'i' => "*", _ => "~~" }))];

        // In Markdown stehen Sternchen direkt am Wort. Ein Satzzeichen dazwischen geht nur, wenn außen Leerraum folgt.
        void Add(int start, int end, char sign)
        {
            while (start < end && !_signs[start].Contains(sign) && !char.IsLetterOrDigit(text[start]))
            {
                start++;
            }

            while (end > start && !_signs[end - 1].Contains(sign) && !char.IsLetterOrDigit(text[end - 1]))
            {
                end--;
            }

            while (start < end && (char.IsWhiteSpace(text[start]) || (!char.IsLetterOrDigit(text[start]) && char.IsLetterOrDigit(start > 0 ? text[start - 1] : before))))
            {
                start++;
            }

            while (end > start && (char.IsWhiteSpace(text[end - 1]) || (!char.IsLetterOrDigit(text[end - 1]) && char.IsLetterOrDigit(end < text.Length ? text[end] : next))))
            {
                end--;
            }

            if (text[start..end].Any(char.IsLetterOrDigit))
            {
                spans.Add((start, end, sign));
            }
        }
    }
}

using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Versteht neuen Text, den das Modell aus dem abgeleitet hat, was read_docx ihm gezeigt hat. Bilder, Fußnoten und Felder,
/// die der neue Text nennt, bleiben dadurch echte Bilder, Fußnoten und Felder.
/// </summary>
internal sealed partial class ReadBack
{
    private static readonly XNamespace W = Ns.W;

    private readonly List<XElement> _old;
    private readonly List<string> _texts = [];
    private readonly bool _isBody;
    private readonly NoteMarks _marks;

    /// <param name="parts">Das Dokument.</param>
    /// <param name="old">Die alten Blöcke, oder die Zelle oder Note, deren Text ersetzt wird.</param>
    /// <param name="part">Teil des Pakets, in dem sie stehen. Ohne Angabe der Textkörper.</param>
    public ReadBack(WordParts parts, List<XElement> old, string? part = null)
    {
        _old = old;
        _isBody = part is null;
        _marks = parts.NoteMarks;
        // Tabellen in Tabellen bleiben im Ganzen.
        var nested = old.SelectMany(block => block.Descendants(W + "tbl")).ToHashSet();
        var reader = new TableReader(parts);
        Keepsakes.AddRange(nested.Where(table => !table.Ancestors(W + "tbl").Any(nested.Contains)).Select(table => new Keepsake(reader.Nested(table), [table])));
        foreach (var paragraph in old.SelectMany(block => block.DescendantsAndSelf(W + "p")).Where(paragraph => !paragraph.Ancestors().Any(outer => outer.Name == W + "txbxContent" || nested.Contains(outer))))
        {
            var units = new ParagraphText(parts.Package, part ?? parts.Main, paragraph, parts.NoteMarks).Units;
            _texts.Add(string.Concat(units.Select(unit => unit.IsFixed ? " " : unit.Text)));
            Keepsakes.AddRange(units.Where(unit => unit.IsFixed && unit.Text.Length > 0).Select(unit =>
                new Keepsake(unit.Text, unit.Node.Parent!.Name == W + "r"
                    ? [new XElement(W + "r", unit.Node.Parent.Element(W + "rPr"), new XElement(unit.Node))]
                    : [.. unit.Nodes.Select(node => new XElement(node))])));
        }
    }

    public List<Keepsake> Keepsakes { get; } = [];

    /// <summary>Was der neue Text nicht mehr nennt.</summary>
    public List<string> Lost { get; } = [];

    /// <summary>
    /// Fuß- und Endnoten der alten Blöcke, deren Text der neue Text nennt: Zeilen wie "[^2]: Text", so wie read_docx sie
    /// unter dem Block zeigt.
    /// </summary>
    public List<(string Mark, string Text)> Notes { get; } = [];

    /// <summary>Bereitet den neuen Text auf.</summary>
    /// <param name="text">Der Text vom Modell.</param>
    /// <param name="number">Nummer des ersten alten Blocks.</param>
    public string Prepare(string text, int number)
    {
        text = Unquote(text.ReplaceLineEndings("\n"), number);
        if (!_isBody)
        {
            return Escape(Mark(text));
        }

        // Die Zeilen zu neuen Fußnoten kommen erst danach wieder dazu. Was darin steht, ist neuer Text und nennt nichts Altes.
        var marks = _old.SelectMany(NoteMarks.References).Select(_marks.Of).Distinct().ToList();
        var fresh = new List<(string Mark, string Text)>();
        text = Word.Notes.TakeLines(text, marks.Contains, Notes);
        text = Escape(Mark(Rename(Word.Notes.TakeLines(text, _ => true, fresh), marks, fresh)));
        return fresh.Count == 0 ? text : $"{text}\n\n{string.Join('\n', fresh.Select(note => $"[^{note.Mark}]: {note.Text}"))}";
    }

    /// <summary>Zeichen, die das Modell anders geschrieben hat, als read_docx sie zeigt, und die Note, die damit gemeint war.</summary>
    public List<(string Written, string Meant)> Renamed { get; } = [];

    /// <summary>
    /// Manche Modelle zählen die Fußnoten selbst weiter, wenn davor eine dazukommt, oder haben noch die Nummern einer
    /// älteren Fassung im Kopf. Fehlen im neuen Text genau so viele alte Noten, wie er unbekannte Zeichen ohne eigenen Text
    /// nennt, sind diese gemeint, in derselben Reihenfolge. Sonst ginge die Note verloren, und ihr Zeichen stünde als Text da.
    /// </summary>
    private string Rename(string text, List<string> marks, List<(string Mark, string Text)> fresh)
    {
        var used = Word.Notes.Reference().Matches(text).Select(match => match.Groups[1].Value).Distinct().ToList();
        var lost = marks.Where(mark => !used.Contains(mark)).ToList();
        var open = used.Where(mark => !marks.Contains(mark) && !fresh.Exists(note => note.Mark == mark) && Word.Notes.IsPlain(mark)).ToList();
        if (lost.Count == 0 || lost.Count != open.Count)
        {
            return text;
        }

        Renamed.AddRange(open.Zip(lost));
        return Word.Notes.Reference().Replace(text, match => open.IndexOf(match.Groups[1].Value) is var index and >= 0 ? $"[^{lost[index]}]" : match.Value);
    }

    /// <summary>Entfernt, was nur read_docx dazuschreibt: Blocknummern, Kommentare und Klammern um Änderungen.</summary>
    private string Unquote(string text, int number)
    {
        text = BlockHead().Replace(text, match =>
            int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) is var found && found >= number && found < number + _old.Count ? "" : match.Value);
        // Word kennt Überschriften bis Ebene 9, Markdown nur bis 6.
        text = DeepHeading().Replace(text, "");
        if (_old.Exists(block => block.Name == W + "tbl"))
        {
            // read_docx zeigt Tabellen ohne die Zeile mit Strichen, an der Markdown sie erkennt.
            text = FirstRow().Replace(text, match => $"{match.Value}|{string.Concat(Enumerable.Repeat("---|", CellEnd().Count(match.Value) - 1))}\n");
        }

        var names = _old.SelectMany(block => block.Descendants()).Where(node => node.Name.Namespace == W).Select(node => node.Name.LocalName).ToHashSet();
        if (names.Contains("commentReference") || names.Contains("commentRangeStart"))
        {
            text = CommentMark().Replace(CommentLine().Replace(text, ""), "");
        }

        if (names.Overlaps(["ins", "del", "moveTo", "moveFrom"]))
        {
            text = ChangeMark().Replace(text, "");
        }

        if (names.Contains("drawing"))
        {
            // Die Zahlen eines Diagramms und die Felder einer SmartArt-Grafik zeigt read_docx nur an. Sie ändern sich über change_charts und change_smartart.
            text = DataLines().Replace(text, "");
        }

        return text;
    }

    /// <summary>
    /// Zeichen, die in Markdown etwas bedeuten, standen im alten Text oft einfach so da, etwa in "1. Januar" oder
    /// "datei_name". Übernimmt der neue Text sie unverändert, bedeuten sie auch dort nichts.
    /// </summary>
    private string Escape(string text)
    {
        text = MarkdownText.KeepSigns(text, _texts);
        foreach (var old in _texts.Distinct())
        {
            if (LineMark().Match(old) is { Success: true } mark)
            {
                // Nur vor demselben Wort wie im alten Text, denn sonst kann eine Liste gemeint sein.
                var start = $@"^[ \t]*{Regex.Escape(mark.Groups[1].Value)}(?={Regex.Escape(mark.Groups[2].Value)}[^\p{{L}}\p{{N}}\n]*{Regex.Escape(mark.Groups[3].Value)})";
                text = Regex.Replace(text, start, match => match.Value.TrimStart() + "\\", RegexOptions.Multiline, TimeSpan.FromSeconds(1));
            }
            else if (old.Length > 0 && char.IsWhiteSpace(old[0]))
            {
                // Vier Leerzeichen am Anfang wären sonst Programmcode.
                var first = string.Concat(old.SkipWhile(sign => !char.IsLetterOrDigit(sign)).TakeWhile(char.IsLetterOrDigit).DefaultIfEmpty('⸢'));
                text = Regex.Replace(text, $@"^[ \t]+(?=[^\p{{L}}\p{{N}}\s+-]*(?:{first}|⸢))", "", RegexOptions.Multiline, TimeSpan.FromSeconds(1));
            }
        }

        return text;
    }

    /// <summary>Setzt für jedes Bild, Feld oder jede Fußnote, die der neue Text nennt, ein Zeichen ein.</summary>
    private string Mark(string text)
    {
        for (var index = 0; index < Keepsakes.Count; index++)
        {
            var shown = Keepsakes[index].Shown;
            var (at, length) = (text.IndexOf(shown, StringComparison.Ordinal), shown.Length);
            if (at < 0 && Loosely(shown) is { } pattern && Regex.Match(text, pattern, RegexOptions.None, TimeSpan.FromSeconds(1)) is { Success: true } match)
            {
                (at, length) = (match.Index, match.Length);
            }

            if (at >= 0 && index < ParagraphText.MaxMarks)
            {
                text = $"{text[..at]}{ParagraphText.MarkOf(index)}{text[(at + length)..]}";
            }
            else if (shown != "[page break]")
            {
                Lost.Add(shown);
            }
        }

        return text;
    }

    /// <summary>Ein Feld erkennt man an seiner Anweisung, ein Bild an seinem Dateinamen, auch wenn der Rest verkürzt ist.</summary>
    private static string? Loosely(string shown)
    {
        if (shown.StartsWith('{'))
        {
            var words = shown.Trim('{', '}').Split(':')[0].Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(2);
            return $@"\{{\s*{string.Join(@"\s+", words.Select(Regex.Escape))}[^{{}}]*\}}";
        }

        return ImageName().Match(shown) is { Success: true } name ? $@"!?\[[^\[\]]*{Regex.Escape(name.Groups[1].Value)}\](\([^()]*\))?" : null;
    }

    public void WarnAboutLosses(WordEditor editor, string place)
    {
        if (Renamed.Count > 0)
        {
            editor.Warnings.Add($"{place}: {string.Join(", ", Renamed.Select(pair => $"[^{pair.Written}] was taken as the note [^{pair.Meant}]"))}, "
                + "because the text has no other mark for it. Notes keep the mark that read_docx shows for the file. If you meant a new footnote, add a line with its text.");
        }

        if (Lost.Count > 0)
        {
            editor.Warnings.Add($"{place}: the new text leaves out {string.Join(", ", Lost.Distinct().Take(10).Select(shown => shown.Length > 80 ? shown[..80] + "…" : shown))}. "
                + "If this was not intended, call again and keep it in the new text exactly as read_docx shows it.");
        }
    }

    [GeneratedRegex(@"^(?:\(content control [^\n]*\)\n)?\[(\d{1,7})\] \([^()\n]*(?:\([^()\n]*\)[^()\n]*)*\) ?", RegexOptions.Multiline)]
    private static partial Regex BlockHead();

    [GeneratedRegex(@"^#{7,9}[ \t]+", RegexOptions.Multiline)]
    private static partial Regex DeepHeading();

    /// <summary>Die erste Zeile einer Tabelle, auf die keine Zeile mit Strichen folgt.</summary>
    [GeneratedRegex(@"(?<=\A|\n[ \t]*\n|\A\n)[ \t]*\|[^\n]*\|[ \t]*(?:\n|\z)(?!\s*\|?\s*:?-+:?\s*(?:\||\n|\z))")]
    private static partial Regex FirstRow();

    [GeneratedRegex(@"(?<!\\)\|")]
    private static partial Regex CellEnd();

    [GeneratedRegex(@"^[ \t]*⟦comment \d+ by [^\n]*\n?", RegexOptions.Multiline)]
    private static partial Regex CommentLine();

    [GeneratedRegex(@"^[ \t]*⟦(?:data of the |boxes of the SmartArt:)[^⟧]*⟧[ \t]*\n?", RegexOptions.Multiline)]
    private static partial Regex DataLines();

    // Dieselben Sternchen vor und nach einer Markierung heben sich auf, sobald sie wegfällt.
    [GeneratedRegex(@"(\*{1,3}|~~|)(?:⟦comment \d+: |⟧)\1")]
    private static partial Regex CommentMark();

    [GeneratedRegex(@"(\*{1,3}|~~|)(?:\[-.*?-\]|\[\+|\+\])\1", RegexOptions.Singleline)]
    private static partial Regex ChangeMark();

    /// <summary>Was am Anfang einer Zeile eine Liste, Überschrift, Linie oder ein Zitat bedeutet.</summary>
    [GeneratedRegex(@"^\s*(\d{1,9}(?=[.)]\s)|)((?<=\d)[.)](?=\s)|[-+*](?=\s)|\#{1,6}(?=\s)|>|[-*_=]{2,}\s*$)[^\p{L}\p{N}\n]*([\p{L}\p{N}]{0,12})")]
    private static partial Regex LineMark();

    [GeneratedRegex(@"([\w-]+\.\w{3,4})\]$")]
    private static partial Regex ImageName();
}

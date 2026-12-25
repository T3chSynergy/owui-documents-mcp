using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Die Zeichen der Fuß- und Endnoten, wie read_docx sie zeigt: "2" für die zweite Fußnote im Text, "e3" für die dritte
/// Endnote. So zählt auch Word, und so nennt sie die Person. Die Kennung in der Datei taugt dafür nicht: Jedes Programm
/// vergibt sie anders, und eine später eingefügte Note hat eine höhere Kennung als die Noten nach ihr.
/// </summary>
internal sealed class NoteMarks
{
    private static readonly XNamespace W = Ns.W;

    private readonly Dictionary<(string Kind, string Id), string> _marks = [];
    private readonly Dictionary<string, (string Kind, string Id)> _notes = [];

    /// <param name="body">
    /// Der Textkörper, wie die Datei ihn mitbringt. Was ein Aufruf danach ändert, verschiebt die Zeichen nicht: Alle Zeichen
    /// eines Aufrufs meinen die Datei, wie read_docx sie zeigt.
    /// </param>
    public NoteMarks(XElement body)
    {
        var counts = new Dictionary<string, int>();
        foreach (var reference in References(body))
        {
            var kind = KindOf(reference);
            if (reference.Get(W + "id") is not { } id || _marks.ContainsKey((kind, id)))
            {
                continue;
            }

            // Eine Note mit eigenem Zeichen, etwa einem Stern, zählt Word nicht mit.
            var group = Prefix(kind) + (reference.Flag(W + "customMarkFollows") ? "c" : "");
            var number = counts[group] = counts.GetValueOrDefault(group) + 1;
            var mark = string.Create(CultureInfo.InvariantCulture, $"{group}{number}");
            _marks[(kind, id)] = mark;
            _notes[mark] = (kind, id);
            Entries.Add((mark, kind, id));
        }

        Hidden = body.Descendants().Count(node => IsReference(node) && IsDeleted(node, body));
    }

    /// <summary>Alle Noten in der Reihenfolge ihrer Verweise im Text.</summary>
    public List<(string Mark, string Kind, string Id)> Entries { get; } = [];

    /// <summary>Verweise in gelöschtem Text. read_docx zeigt sie nicht, Word zählt sie mit, bis die Löschung angenommen ist.</summary>
    public int Hidden { get; }

    /// <summary>Verweise auf Noten, wie read_docx sie im Text zeigt, also ohne die in gelöschtem Text.</summary>
    public static IEnumerable<XElement> References(XElement block) =>
        block.Descendants().Where(node => IsReference(node) && !IsDeleted(node, block));

    /// <summary>Das Zeichen einer Note in read_docx.</summary>
    public string Of(XElement reference)
    {
        var kind = KindOf(reference);
        var id = reference.Get(W + "id") ?? "";
        // Eine Note, die erst dieser Aufruf angelegt hat, kennt das Modell nicht. Ihr Zeichen darf nur keinem anderen gleichen.
        return _marks.GetValueOrDefault((kind, id)) ?? $"{Prefix(kind)}new{id}";
    }

    /// <summary>Die Note zu einem Zeichen: ihre Art, "footnote" oder "endnote", und ihre Kennung in der Datei.</summary>
    public (string Kind, string Id)? Find(string mark) => _notes.TryGetValue(mark, out var note) ? note : null;

    /// <summary>
    /// Sagt, welche Noten nach den Änderungen eines Aufrufs anders heißen. Wer mit der neuen Datei weiterarbeitet und noch
    /// die alten Zeichen im Kopf hat, träfe sonst die falsche Note.
    /// </summary>
    /// <param name="body">Der Textkörper nach allen Änderungen.</param>
    public string? Moved(XElement body)
    {
        var now = new NoteMarks(body);
        var moved = Entries.Select(entry => (Old: entry.Mark, New: now._marks.GetValueOrDefault((entry.Kind, entry.Id))))
            .Where(entry => entry.New is not null && entry.New != entry.Old).ToList();
        if (moved.Count == 0)
        {
            return null;
        }

        var added = now.Entries.Where(entry => !_marks.ContainsKey((entry.Kind, entry.Id))).Select(entry => $"[^{entry.Mark}]").ToList();
        return "Notes are numbered by their place in the text, as Word does it, so some have a new mark in the new file: "
            + string.Join(", ", moved.Take(20).Select(entry => $"[^{entry.Old}] is now [^{entry.New}]")) + (moved.Count > 20 ? ", …" : "") + "."
            + (added.Count > 0 ? $" New: {string.Join(", ", added.Take(20))}{(added.Count > 20 ? ", …" : "")}." : "")
            + " Read the new file with read_docx before you change its notes.";
    }

    private static bool IsReference(XElement node) => node.Name == W + "footnoteReference" || node.Name == W + "endnoteReference";

    private static bool IsDeleted(XElement node, XElement within) =>
        node.Ancestors().TakeWhile(outer => outer != within).Any(outer => outer.Name == W + "del" || outer.Name == W + "moveFrom");

    private static string KindOf(XElement reference) => reference.Name.LocalName[..^"Reference".Length];

    private static string Prefix(string kind) => kind == "endnote" ? "e" : "";
}

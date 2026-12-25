using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Ein Absatz als Folge einzelner Zeichen und fester Stücke, so wie read_docx ihn dem Modell zeigt. Daran lässt sich
/// erkennen, welche Wörter ein neuer Text wirklich ändert.
/// </summary>
internal sealed partial class ParagraphText
{
    private static readonly XNamespace W = Ns.W;

    /// <summary>Was zum Aufbau gehört und kein Text ist.</summary>
    private static readonly HashSet<string> Ignored =
        ["rPr", "commentReference", "annotationRef", "footnoteRef", "endnoteRef", "fldChar", "instrText", "delText", "delInstrText"];

    /// <summary>Ein Zeichen oder etwas Festes wie ein Bild, eine Fußnote oder ein Feld.</summary>
    /// <param name="Text">Das Zeichen, bei festen Stücken ihre Darstellung in read_docx, leer für Unsichtbares.</param>
    /// <param name="Look">Fett, kursiv, durchgestrichen und das Ziel eines Links.</param>
    /// <param name="Nodes">Das Element im Textabschnitt, oder ganze Elemente des Absatzes, etwa alle Teile eines Feldes.</param>
    /// <param name="Offset">Stelle im Textknoten.</param>
    /// <param name="IsFixed">Bleibt oder verschwindet nur als Ganzes.</param>
    public sealed record Unit(string Text, string Look, IReadOnlyList<XElement> Nodes, int Offset = 0, bool IsFixed = false)
    {
        public XElement Node => Nodes[0];

        public bool IsChar => !IsFixed && Text.Length > 0;

        /// <summary>Der Textabschnitt, zu dem das Zeichen gehört.</summary>
        public XElement? Run => Node.Name == W + "r" ? Node : Node.Parent?.Name == W + "r" ? Node.Parent : null;
    }

    private readonly Package _package;
    private readonly string _part;
    private readonly NoteMarks _notes;
    private readonly IReadOnlyList<string>? _kept;
    private readonly Dictionary<XElement, List<XElement>> _fields;

    /// <param name="package">Die Datei.</param>
    /// <param name="part">Teil des Pakets, in dem der Absatz steht.</param>
    /// <param name="paragraph">Der Absatz.</param>
    /// <param name="notes">Die Zeichen der Fuß- und Endnoten.</param>
    /// <param name="kept">Feste Stücke, die im neuen Text als Zeichen ab <see cref="FirstMark"/> stehen.</param>
    public ParagraphText(Package package, string part, XElement paragraph, NoteMarks notes, IReadOnlyList<string>? kept = null)
    {
        (_package, _part, _notes, _kept) = (package, part, notes, kept);
        _fields = Fields(paragraph);
        Walk(paragraph, "");
        Tokens = Tokenize();
    }

    /// <summary>Ab diesem Zeichen steht im neuen Text eines für jedes feste Stück, das er übernimmt.</summary>
    public const char FirstMark = '\uE000';

    public const int MaxMarks = 1000;

    public List<Unit> Units { get; } = [];

    /// <summary>Wörter und feste Stücke mit dem Bereich ihrer Zeichen. Leerraum am Rand zählt nicht.</summary>
    public List<(Token Token, int Start, int End)> Tokens { get; }

    /// <summary>Die Darstellung eines festen Stücks in read_docx.</summary>
    private string Shown(params XElement[] nodes) =>
        new ParagraphReader(_package, _part, _notes).Read(new XElement(W + "p", nodes.Select(node => new XElement(node))));

    /// <summary>Felder, die in diesem Absatz beginnen und enden, mit ihren Textabschnitten.</summary>
    private static Dictionary<XElement, List<XElement>> Fields(XElement paragraph)
    {
        var found = new Dictionary<XElement, List<XElement>>();
        var runs = OwnRuns(paragraph).ToList();
        for (var index = 0; index < runs.Count; index++)
        {
            var depth = 0;
            for (var end = index; end < runs.Count; end++)
            {
                depth += runs[end].Elements(W + "fldChar").Sum(mark => mark.Get(W + "fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 });
                if (depth <= 0)
                {
                    if (depth == 0 && runs[index].Elements(W + "fldChar").Any())
                    {
                        // Im Ergebnis eines Feldes stehen auch Links, etwa bei Verweisen auf Literatur.
                        var (first, last) = (runs[index], runs[end]);
                        List<XElement> parts = first.Parent != last.Parent ? runs[index..(end + 1)]
                            : [first, .. first.ElementsAfterSelf().TakeWhile(node => node != last && first != last).Where(IsContent), .. first == last ? [] : new[] { last }];
                        parts.ForEach(run => found.TryAdd(run, parts));
                        index = end;
                    }

                    break;
                }
            }
        }

        return found;
    }

    private static bool IsContent(XElement node) =>
        node.Name.Namespace == Ns.M || node.Name.LocalName is "r" or "hyperlink" or "ins" or "moveTo" or "sdt" or "smartTag" or "customXml" or "fldSimple" or "dir" or "bdo";

    /// <summary>Textabschnitte des Absatzes, ohne die in Textfeldern und ohne gelöschte.</summary>
    public static IEnumerable<XElement> OwnRuns(XElement paragraph) =>
        paragraph.Descendants(W + "r").Where(run => run.Ancestors().TakeWhile(outer => outer != paragraph)
            .All(outer => outer.Name != W + "p" && outer.Name != W + "del" && outer.Name != W + "moveFrom" && outer.Name != W + "r" && outer.Name != W + "fldSimple"));

    private void Walk(XElement parent, string link)
    {
        foreach (var child in parent.Elements())
        {
            if (_fields.TryGetValue(child, out var parts))
            {
                if (parts[0] == child)
                {
                    Units.Add(new Unit(Shown([.. parts]), "", parts, IsFixed: true));
                }

                continue;
            }

            if (child.Name.Namespace == Ns.M || child.Name == W + "fldSimple" || (child.Name == W + "hyperlink" && ParagraphReader.IsEntry(child)))
            {
                Units.Add(new Unit(Shown(child), "", [child], IsFixed: true));
                continue;
            }

            if (child.Name.Namespace != W)
            {
                continue;
            }

            switch (child.Name.LocalName)
            {
                case "r":
                    Run(child, link);
                    break;
                case "hyperlink":
                    Walk(child, _package.Relation(_part, child.Get(Ns.R + "id"))?.Target ?? $"#{child.Get(W + "anchor")}");
                    break;
                case "ins" or "moveTo" or "sdt" or "sdtContent" or "smartTag" or "customXml" or "dir" or "bdo":
                    Walk(child, link);
                    break;
            }
        }
    }

    private void Run(XElement run, string link)
    {
        var look = $"{ParagraphReader.Look(run)} {link}";
        foreach (var child in run.Elements().Where(child => !Ignored.Contains(child.Name.LocalName)))
        {
            switch (child.Name.LocalName)
            {
                case "t":
                    for (var index = 0; index < child.Value.Length; index++)
                    {
                        var isMark = _kept is not null && child.Value[index] - FirstMark is >= 0 and var mark && mark < _kept.Count;
                        var text = child.Value[index] == '\n' ? " " : child.Value[index].ToString();
                        Units.Add(new Unit(isMark ? _kept![child.Value[index] - FirstMark] : text, look, [child], index, isMark));
                    }

                    break;
                case "tab":
                    Units.Add(new Unit("\t", look, [child]));
                    break;
                case "br" when child.Get(W + "type") is null or "textWrapping":
                case "cr":
                    Units.Add(new Unit("\n", look, [child]));
                    break;
                case "noBreakHyphen":
                    Units.Add(new Unit("-", look, [child]));
                    break;
                default:
                    // Was read_docx nicht zeigt, etwa ein weicher Trennstrich, geht mit dem Text, der es umgibt.
                    var shown = Shown(new XElement(W + "r", new XElement(child)));
                    Units.Add(new Unit(shown, "", [child], IsFixed: shown.Length > 0));
                    break;
            }
        }
    }

    private List<(Token Token, int Start, int End)> Tokenize()
    {
        var tokens = new List<(Token Token, int Start, int End)>();
        var (text, places) = (new StringBuilder(), new List<int>());
        for (var index = 0; index <= Units.Count; index++)
        {
            if (index < Units.Count && Units[index].IsChar)
            {
                text.Append(Units[index].Text);
                places.Add(index);
                continue;
            }

            if (index < Units.Count && !Units[index].IsFixed)
            {
                continue;
            }

            var position = 0;
            foreach (var word in TextChanges.Split(text.ToString()))
            {
                var isSpace = string.IsNullOrWhiteSpace(word);
                // read_docx zeigt nur an Wörtern, wie sie aussehen.
                var looks = !word.Any(char.IsLetterOrDigit) ? [] : places.Skip(position).Take(word.Length).Select(place => Units[place].Look).Distinct();
                tokens.Add((
                    new Token(!isSpace ? word : word.Contains('\n', StringComparison.Ordinal) ? "\n" : " ", string.Join('|', looks)),
                    places[position],
                    places[position + word.Length - 1] + 1));
                position += word.Length;
            }

            text.Clear();
            places.Clear();
            if (index < Units.Count)
            {
                tokens.Add((new Token(Units[index].Text, IsFixed: true), index, index + 1));
            }
        }

        static bool IsSpace((Token Token, int Start, int End) entry) => entry.Token is { IsFixed: false, Text: " " or "\n" };

        var (first, last) = (tokens.FindIndex(entry => !IsSpace(entry)), tokens.FindLastIndex(entry => !IsSpace(entry)));
        return first < 0 ? [] : tokens[first..(last + 1)];
    }

    /// <summary>Text mit Zeichen für die Stelle fester Stücke, zum Vergleich ganzer Absätze.</summary>
    public string Plain => string.Concat(Tokens.Select(entry => entry.Token.IsFixed ? " " : entry.Token.Text));

    /// <summary>Das Zeichen für ein festes Stück. In Markdown soll es wie eine Klammer wirken, also steht es zwischen seltenen Satzzeichen.</summary>
    public static string MarkOf(int index) => string.Create(CultureInfo.InvariantCulture, $"⸢{(char)(FirstMark + index)}⸣");

    /// <summary>Entfernt die Satzzeichen wieder, sobald Markdown gelesen ist.</summary>
    public static string Bare(string text) => MarkFrame().Replace(text, "$1");

    [GeneratedRegex("⸢([\uE000-\uE3E7])⸣")]
    private static partial Regex MarkFrame();
}

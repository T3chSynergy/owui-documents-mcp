using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Word;

namespace OwuiDocumentsMcp.Office;

/// <summary>
/// Liest und ändert die Felder eines SmartArt. Die Texte stehen doppelt in der Datei: in den Daten und in einer fertigen
/// Zeichnung, die Office beim Speichern ablegt.
/// </summary>
internal sealed partial class SmartArt
{
    /// <summary>Steht für ein Feld ohne Text.</summary>
    private const string Blank = "(empty)";

    /// <summary>Trennt die Absätze eines Feldes.</summary>
    private const string Break = " / ";

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace D = Ns.Dgm;

    private readonly Package _package;
    private readonly string _owner;
    private readonly string _part;
    private readonly SmartArtData _data;

    private SmartArt(Package package, string owner, string part)
    {
        (_package, _owner, _part) = (package, owner, part);
        _data = new SmartArtData(package.Tree(part));
    }

    /// <summary>Das SmartArt in einem Stück XML, etwa in einer Form oder einem Absatz.</summary>
    /// <param name="package">Die Datei.</param>
    /// <param name="owner">Der Teil, in dem das SmartArt steht: eine Folie oder das Dokument.</param>
    /// <param name="node">Das Element, in dem es steckt.</param>
    public static SmartArt? In(Package package, string owner, XElement node) => All(package, owner, node).FirstOrDefault();

    public static IEnumerable<SmartArt> All(Package package, string owner, XElement node) =>
        node.DescendantsAndSelf(D + "relIds").Select(ids => package.Relation(owner, ids.Get(Ns.R + "dm"))?.Target).OfType<string>()
            .Where(package.Contains).Distinct(StringComparer.OrdinalIgnoreCase).Select(part => new SmartArt(package, owner, part));

    /// <summary>Eine Zeile je Feld, eingerückt nach seiner Ebene.</summary>
    public List<string> Describe() => _data.Boxes().ConvertAll(box => new string(' ', 2 * box.Level) + TextOf(box));

    private string TextOf(SmartArtBox box)
    {
        var text = string.Join(Break, Paragraphs(box.Point).Select(paragraph => DrawingText.Read(_package, _part, paragraph)));
        return string.IsNullOrWhiteSpace(text.Replace("/", "", StringComparison.Ordinal)) ? Blank : text;
    }

    private static List<XElement> Paragraphs(XElement point) => [.. point.Element(D + "t")?.Elements(A + "p") ?? []];

    // Ändern

    /// <summary>Gibt den Feldern neuen Text. Mehr, weniger oder anders eingerückte Zeilen ergeben andere Felder.</summary>
    /// <returns>Ob Office das SmartArt neu anordnen muss.</returns>
    public bool Write(string text, string language, string place)
    {
        var boxes = _data.Boxes();
        if (boxes.Count == 0)
        {
            throw new DocumentException($"{place}: this SmartArt has no text that can be changed.");
        }

        var lines = Lines(text, boxes.ConvertAll(TextOf));
        if (lines.Count == 0)
        {
            throw new DocumentException($"{place}: pass one line per box, as shown when reading. To remove the whole SmartArt, delete it.");
        }

        var drawing = DrawingPart();
        var writer = new DrawingText(_package, _part, language);
        var isFlat = lines.TrueForAll(line => line.Level == 0) && boxes.Exists(box => box.Level > 0);
        if (lines.Count == boxes.Count && (isFlat || lines.Select(line => line.Level).SequenceEqual(boxes.Select(box => box.Level))))
        {
            var shapes = drawing is null ? [] : new SmartArtDrawing(_package, drawing, _data).Shapes();
            if (shapes is null)
            {
                DropDrawing(drawing!); // Die Zeichnung passt schon nicht mehr zu den Daten.
            }

            var copy = drawing is null ? null : new DrawingText(_package, drawing, language);
            foreach (var (box, line) in boxes.Zip(lines).Where(pair => TextOf(pair.First) != pair.Second.Text))
            {
                var parts = Split(line.Text, Paragraphs(box.Point).Count);
                foreach (var shape in shapes ?? [])
                {
                    shape.Write(box.Id, slice => copy!.Write(slice, parts));
                }

                Write(box.Point, parts, writer);
            }

            shapes?.ForEach(shape => shape.Fit(shapes));
            copy?.DropUnusedLinks();
            writer.DropUnusedLinks();
            return shapes is null;
        }

        var words = boxes.ConvertAll(box => Words(TextOf(box)));
        var wanted = lines.ConvertAll(line => Words(line.Text));
        var pairs = Alignment.Find(boxes.Count, lines.Count, (i, j) => Alignment.Likeness(words[i], wanted[j]) + (isFlat || boxes[i].Level == lines[j].Level ? 0.05 : 0))
            .ToDictionary(pair => pair.New, pair => boxes[pair.Old]);
        var levels = new List<int>();
        for (var index = 0; index < lines.Count; index++)
        {
            // Ohne jede Einrückung hat das Modell die Ebenen wohl nur weggelassen.
            var level = !isFlat ? lines[index].Level : pairs.TryGetValue(index, out var known) ? known.Level : levels.LastOrDefault();
            levels.Add(Math.Min(level, index == 0 ? 0 : levels[^1] + 1));
        }

        var added = _data.Arrange([.. lines.Select((_, index) => (pairs.GetValueOrDefault(index), levels[index]))]);
        foreach (var (point, line) in added.Zip(lines))
        {
            var isNew = !boxes.Exists(box => box.Point == point);
            var parts = Split(line.Text, isNew ? 1 : Paragraphs(point).Count);
            if (isNew || string.Join(Break, Paragraphs(point).Select(paragraph => DrawingText.Read(_package, _part, paragraph))) != line.Text)
            {
                Write(point, parts, writer);
            }
        }

        writer.DropUnusedLinks();
        foreach (var id in _data.LostRelations)
        {
            Pictures.DropIfUnused(_package, _part, id);
        }

        if (drawing is not null)
        {
            DropDrawing(drawing);
        }

        return true;
    }

    private static Dictionary<string, int> Words(string text) =>
        TextChanges.Split(text).Where(word => word.Any(char.IsLetterOrDigit)).GroupBy(word => word).ToDictionary(group => group.Key, group => group.Count());

    private static List<(string Text, int Level)> Lines(string text, List<string> old)
    {
        static int MarginOf(string row) => row.TakeWhile(char.IsWhiteSpace).Sum(sign => sign == '\t' ? 2 : 1);

        var rows = Xml.Clean(text).Split('\n').Where(row => !string.IsNullOrWhiteSpace(row)).ToList();
        var margin = rows.Select(MarginOf).DefaultIfEmpty().Min();
        var hasSigns = old.Exists(line => Bullet().IsMatch(line));
        return
        [
            .. rows.Select(row => (hasSigns ? row.Trim() : Bullet().Replace(row.Trim(), ""), (MarginOf(row) - margin) / 2)),
        ];
    }

    private static List<string> Split(string text, int count) => text == Blank ? [""] : count > 1 ? [.. text.Split(Break)] : [text];

    private static void Write(XElement point, List<string> texts, DrawingText writer)
    {
        if (point.Element(D + "t") is not { } body)
        {
            body = new XElement(D + "t", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"));
            point.Element(D + "extLst")?.AddBeforeSelf(body);
            if (body.Parent is null)
            {
                point.Add(body);
            }
        }

        if (body.Element(A + "p") is null)
        {
            body.Add(new XElement(A + "p"));
        }

        writer.Write([.. body.Elements(A + "p")], texts);
        if (texts.Exists(text => text.Length > 0))
        {
            point.Element(D + "prSet")?.Set("phldr", null); // Sonst zeigt Office weiter den Hinweis zum Ausfüllen.
        }
    }

    // Zeichnung

    /// <summary>Der Teil mit der fertigen Zeichnung.</summary>
    public string? DrawingPart()
    {
        var id = _data.Root.Descendants().FirstOrDefault(node => node.Name.LocalName == "dataModelExt")?.Get("relId");
        return _package.Relation(_owner, id) is { IsExternal: false, Kind: "diagramDrawing" } relation && _package.Contains(relation.Target) ? relation.Target : null;
    }

    /// <summary>Ohne die fertige Zeichnung ordnet Office die Felder beim Öffnen selbst an.</summary>
    private void DropDrawing(string drawing)
    {
        foreach (var note in _data.Root.Descendants().Where(node => node.Name.LocalName == "dataModelExt").ToList())
        {
            var extension = note.Parent!;
            var list = extension.Parent;
            (extension.Name.LocalName == "ext" ? extension : note).Remove();
            if (list is { HasElements: false, Name.LocalName: "extLst" })
            {
                list.Remove();
            }
        }

        _package.Unrelate(_owner, drawing);
        if (!_package.Names.Any(name => _package.Relations(name).Any(relation => !relation.IsExternal && relation.Target.Equals(drawing, StringComparison.OrdinalIgnoreCase))))
        {
            _package.Remove(Package.RelationsPart(drawing));
            _package.Remove(drawing);
        }
    }

    [GeneratedRegex(@"^[-*•]\s+")]
    private static partial Regex Bullet();
}

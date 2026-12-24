using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>
/// Die Darstellungspunkte eines SmartArt. Office berechnet sie aus dem Layout. Damit auch andere Programme die neuen
/// Felder zeigen, entstehen sie hier nach dem Vorbild der Nachbarn.
/// </summary>
internal sealed partial class SmartArtShapes
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace D = Ns.Dgm;

    /// <summary>Ein Darstellungspunkt an seinem Platz.</summary>
    private sealed class Mark(XElement point)
    {
        public XElement Point { get; } = point;

        public string Id => Point.Get("modelId") ?? "";

        /// <summary>Das Feld oder der Übergang, zu dem er gehört.</summary>
        public string Subject => Point.Element(D + "prSet")?.Get("presAssocID") ?? "";

        public string Name => Point.Element(D + "prSet")?.Get("presName") ?? "";

        public Mark? Parent { get; set; }

        public XElement? Link { get; set; }

        /// <summary>Der wievielte Durchgang durch die Felder, und der Platz innerhalb eines Feldes.</summary>
        public (int Pass, int Place) Order { get; set; }
    }

    private readonly XElement _root;
    private readonly string _top;
    private readonly List<SmartArtBox> _old;
    private readonly List<Mark> _marks = [];
    private readonly List<XElement> _shows;
    private readonly Dictionary<string, (string Box, int Kind)> _owners = [];
    private readonly bool _endsOpen; // Ob auch hinter dem letzten Feld noch ein Übergang steht.
    private readonly HashSet<Mark> _reversed = [];
    private readonly HashSet<string> _numbered; // Namen wie text_2, in denen steht, zum wievielten Feld die Form gehört.
    private readonly HashSet<string> _shared; // Arten von Formen, von denen mehrere dieselbe Nummer tragen.

    /// <param name="root">Das Datenmodell.</param>
    /// <param name="old">Die bisherigen Felder.</param>
    /// <param name="top">Der oberste Punkt.</param>
    public SmartArtShapes(XElement root, List<SmartArtBox> old, string top)
    {
        (_root, _old, _top) = (root, old, top);
        _owners[top] = (top, 1);
        old.ForEach(Own);
        var points = (root.Element(D + "ptLst")?.Elements(D + "pt") ?? []).Where(point => point.Get("type") == "pres").Select(point => new Mark(point))
            .DistinctBy(mark => mark.Id).ToDictionary(mark => mark.Id);
        _shows = [.. Links("presOf")];
        foreach (var link in Links("presParOf"))
        {
            if (points.TryGetValue(link.Get("srcId") ?? "", out var parent) && points.TryGetValue(link.Get("destId") ?? "", out var child) && child.Link is null)
            {
                (child.Parent, child.Link) = (parent, link);
            }
        }

        var children = points.Values.Where(mark => mark.Parent is not null).ToLookup(mark => mark.Parent!);
        void Walk(Mark mark)
        {
            _marks.Add(mark);
            var (pass, seen, before) = (0, new Dictionary<string, int>(), "");
            var own = OwnerOf(mark).Box;
            foreach (var child in children[mark].OrderBy(child => child.Link.Int("srcOrd")))
            {
                var box = OwnerOf(child).Box;
                if (box != own && box != before && seen.ContainsKey(box))
                {
                    pass++;
                    seen.Clear();
                }

                seen[box] = seen.GetValueOrDefault(box, -1) + 1;
                child.Order = (pass, seen[box]);
                before = box;
                Walk(child);
            }

            var places = children[mark].OrderBy(child => child.Link.Int("srcOrd")).Select(child => _old.FindIndex(box => box.Id == OwnerOf(child).Box)).Where(place => place >= 0).Distinct().ToList();
            if (places.Count > 1 && places.Zip(places.Skip(1)).All(pair => pair.First > pair.Second))
            {
                _reversed.Add(mark);
            }
        }

        foreach (var mark in points.Values.Where(mark => mark.Parent is null).ToList())
        {
            Walk(mark);
        }

        _shared = _marks.Select(mark => mark.Point.Element(D + "prSet")).OfType<XElement>().Where(node => node.Int("presStyleCnt") > 0)
            .GroupBy(node => node.Get("presStyleLbl") ?? "").Where(group => group.GroupBy(node => node.Get("presStyleIdx")).Any(same => same.Count() > 1)).Select(group => group.Key).ToHashSet();
        _numbered = Numbers(old).Where(entry => entry.Mark.Name.Any(char.IsAsciiDigit)).GroupBy(entry => Bare(entry.Mark.Name))
            .Where(group => group.Select(entry => entry.Number).Distinct().Count() > 1 && group.All(entry => Number().Match(entry.Mark.Name).Value == $"{entry.Number}"))
            .Select(group => group.Key).ToHashSet();
        _endsOpen = old.GroupBy(box => box.Parent).Any(group => group.Count() > 1 && _marks.Exists(mark => mark.Subject == group.Last().ToNext));
    }

    public List<string> LostRelations { get; } = [];

    public static string NewId() => $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}";

    public static IEnumerable<string> RelationsOf(XElement point) =>
        point.Descendants().Attributes().Where(attribute => attribute.Name.Namespace == Ns.R).Select(attribute => attribute.Value);

    /// <summary>Ein neues Feld zeigt nicht das Bild seines Vorbilds.</summary>
    public static void DropPictures(XElement point) => point.Descendants(A + "blipFill").ToList().ForEach(node => node.Remove());

    private IEnumerable<XElement> Links(string type) => (_root.Element(D + "cxnLst")?.Elements(D + "cxn") ?? []).Where(link => link.Get("type") == type);

    private void Own(SmartArtBox box) => (_owners[box.FromParent], _owners[box.ToNext], _owners[box.Id]) = ((box.Id, 0), (box.Id, 2), (box.Id, 1));

    private (string Box, int Kind) OwnerOf(Mark mark) => _owners.GetValueOrDefault(mark.Subject, ("", 1));

    // Neu ordnen

    /// <param name="now">Die Felder in ihrer neuen Ordnung.</param>
    /// <param name="gone">Gelöschte Felder.</param>
    /// <param name="renewed">Neue und umgehängte Felder mit ihrem Vorbild.</param>
    /// <param name="origin">Zu jedem Feld das alte, dessen Stelle im Baum es einnimmt.</param>
    public void Arrange(List<SmartArtBox> now, List<SmartArtBox> gone, Dictionary<string, SmartArtBox?> renewed, Dictionary<string, string> origin)
    {
        if (_marks.Count == 0)
        {
            return;
        }

        var before = _marks.ToList();
        var shown = _shows.ConvertAll(link => (From: link.Get("srcId") ?? "", To: before.Find(mark => mark.Id == link.Get("destId")), Link: link)).Where(entry => entry.To is not null).ToList();
        var touched = gone.Select(box => box.Parent).ToHashSet();
        foreach (var box in gone.Concat(now.Where(box => renewed.ContainsKey(box.Id) && _old.Exists(old => old.Id == box.Id))))
        {
            touched.Add(_old.Find(old => old.Id == box.Id)!.Parent);
            Forget(box.Ids);
        }

        now.ForEach(Own);
        foreach (var box in now.Where(box => renewed.ContainsKey(box.Id)))
        {
            touched.Add(box.Parent);
            if (renewed[box.Id] is { } model)
            {
                Copy(model, box, kinds: [0, 1]);
            }

            // Ohne Vorbild steht der Text als Unterpunkt in der Form des übergeordneten Feldes.
            if (!_shows.Exists(link => link.Get("srcId") == box.Id) && _shows.Find(link => link.Get("srcId") == box.Parent && box.Parent != _top) is { } above)
            {
                _shows.Add(NewLink(above, box.Id, above.Get("destId")!));
            }
        }

        foreach (var children in now.GroupBy(box => box.Parent).Where(group => touched.Contains(group.Key)))
        {
            var all = children.ToList();
            foreach (var (index, box) in all.Index())
            {
                var (has, needs) = (_marks.Exists(mark => mark.Subject == box.ToNext), index < all.Count - 1 || _endsOpen);
                if (has && !needs)
                {
                    Forget([box.ToNext]);
                }
                else if (needs && !has)
                {
                    var models = _old.Where(old => before.Exists(mark => mark.Subject == old.ToNext)).ToList();
                    if ((models.Find(old => old.Parent == origin.GetValueOrDefault(box.Parent)) ?? models.Find(old => old.Level == box.Level)) is { } model)
                    {
                        Copy(model, box, kinds: [2]);
                    }
                }
            }
        }

        Finish(now);
        return;

        void Copy(SmartArtBox model, SmartArtBox box, int[] kinds)
        {
            var copies = new Dictionary<Mark, Mark>();
            string? Subject(string old) => OwnedBy(old) is var (owner, kind) && owner == model.Id && kinds.Contains(kind) ? box.Ids[kind == 1 ? 0 : kind == 0 ? 1 : 2] : null;
            foreach (var mark in before)
            {
                if (Subject(mark.Subject) is not { } subject || mark.Parent is null || (copies.GetValueOrDefault(mark.Parent) ?? Counterpart(mark.Parent)) is not { } parent)
                {
                    continue;
                }

                var point = new XElement(mark.Point);
                point.Set("modelId", NewId());
                var properties = point.Element(D + "prSet")!;
                properties.Set("presAssocID", subject);
                properties.Attributes().Where(attribute => attribute.Name.LocalName.StartsWith("custLin", StringComparison.Ordinal) || attribute.Name.LocalName.StartsWith("custRad", StringComparison.Ordinal)).Remove();
                DropPictures(point);
                var copy = new Mark(point) { Parent = parent, Order = mark.Order, Link = NewLink(mark.Link!, parent.Id, point.Get("modelId")!) };
                copies[mark] = copy;
                _marks.Add(copy);
            }

            foreach (var (from, to, link) in shown)
            {
                if (Subject(from) is { } subject && (copies.GetValueOrDefault(to!) ?? Free(to!)) is { } target)
                {
                    _shows.Add(NewLink(link, subject, target.Id));
                }
            }

            // Manche Layouts haben feste Plätze, je einen für jedes Feld. Dann gehört das neue Feld in den nächsten freien.
            Mark? Free(Mark old)
            {
                var place = Counterpart(old);
                var siblings = _old.Where(other => other.Parent == model.Parent).Select(other => other.Id).ToHashSet();
                var users = shown.Where(entry => entry.To == old && siblings.Contains(entry.From)).Select(entry => entry.From).Distinct().Count();
                return place is null || siblings.Count < 2 || users != 1 || !_shows.Exists(link => link.Get("destId") == place.Id) ? place
                    : _marks.Find(mark => mark.Parent == place.Parent && Bare(mark.Name) == Bare(place.Name) && !_shows.Exists(link => link.Get("destId") == mark.Id));
            }

            // Derselbe Platz im neuen Teil des Baums: im selben oder im entsprechenden übergeordneten Feld.
            Mark? Counterpart(Mark old)
            {
                var (owner, kind) = OwnedBy(old.Subject);
                var place = owner == _top ? _top : owner == model.Parent ? box.Parent : owner == model.Id ? box.Id : owner;
                return place == owner && _marks.Contains(old) ? old
                    : _marks.Find(mark => mark.Name == old.Name && OwnerOf(mark) == (place, kind));
            }
        }

        (string Box, int Kind) OwnedBy(string subject) => _owners.GetValueOrDefault(subject, ("", 1));
    }

    /// <summary>Zu jeder Form, das wievielte Feld seiner Ebene sie zeigt.</summary>
    private List<(Mark Mark, int Number)> Numbers(List<SmartArtBox> boxes)
    {
        var numbers = boxes.GroupBy(box => box.Parent).SelectMany(group => group.Select((box, index) => (box.Id, Number: index + 1))).ToDictionary(entry => entry.Id, entry => entry.Number);
        return [.. _marks.Select(mark => (mark, Number: numbers.GetValueOrDefault(OwnerOf(mark).Box))).Where(entry => entry.Number > 0)];
    }

    private static string Bare(string name) => string.Concat(name.Where(sign => !char.IsAsciiDigit(sign)));

    private static XElement NewLink(XElement model, string from, string to)
    {
        var link = new XElement(model);
        link.Set("modelId", NewId());
        link.Set("srcId", from);
        link.Set("destId", to);
        return link;
    }

    private void Forget(IReadOnlyCollection<string> subjects)
    {
        foreach (var mark in _marks.Where(mark => subjects.Contains(mark.Subject)).ToList())
        {
            LostRelations.AddRange(RelationsOf(mark.Point));
            _marks.Remove(mark);
        }

        _shows.RemoveAll(link => subjects.Contains(link.Get("srcId")));
    }

    /// <summary>Schreibt Reihenfolge, Zählung und Verbindungen so, wie Office sie ablegt.</summary>
    private void Finish(List<SmartArtBox> now)
    {
        var places = now.Index().ToDictionary(entry => entry.Item.Id, entry => entry.Index);
        var children = _marks.Where(mark => mark.Parent is not null).ToLookup(mark => mark.Parent!);
        var order = new List<Mark>();
        void Walk(Mark mark)
        {
            order.Add(mark);
            var own = OwnerOf(mark).Box;
            var all = children[mark].ToList();
            bool IsFixed(Mark child) => OwnerOf(child).Box is var box && (box == own || !places.ContainsKey(box));
            var first = all.Where(child => !IsFixed(child)).Select(child => child.Link.Int("srcOrd")).DefaultIfEmpty(int.MaxValue).Min();
            var sorted = all.OrderBy(child => !IsFixed(child) ? 1 : child.Link.Int("srcOrd") < first ? 0 : 2)
                .ThenBy(child => IsFixed(child) ? child.Link.Int("srcOrd") : child.Order.Pass)
                .ThenBy(child => IsFixed(child) ? 0 : _reversed.Contains(mark) ? -places[OwnerOf(child).Box] : places[OwnerOf(child).Box])
                .ThenBy(child => child.Order.Place).ToList();
            foreach (var (index, child) in sorted.Index())
            {
                child.Link!.Set("srcOrd", index);
                Walk(child);
            }
        }

        foreach (var mark in _marks.Where(mark => mark.Parent is null).ToList())
        {
            Walk(mark);
        }

        foreach (var (mark, number) in Numbers(now).Where(entry => _numbered.Contains(Bare(entry.Mark.Name))))
        {
            mark.Point.Element(D + "prSet")!.Set("presName", Number().Replace(mark.Name, $"{number}", 1));
        }

        // Gleich aussehende Formen sind durchnummeriert, damit Office ihnen der Reihe nach Farben geben kann. Gehören zu
        // einem Feld mehrere davon, tragen sie dieselbe Nummer. Die Anzahl 0 bedeutet, dass Office nicht mitzählt.
        foreach (var group in order.Select(mark => mark.Point.Element(D + "prSet")).OfType<XElement>().Where(node => node.Get("presStyleIdx") is not null && node.Int("presStyleCnt") > 0).GroupBy(node => node.Get("presStyleLbl")))
        {
            var numbers = new Dictionary<string, int>();
            foreach (var node in group)
            {
                var name = _shared.Contains(group.Key ?? "") ? Bare(node.Get("presName") ?? "") : "";
                node.Set("presStyleIdx", numbers[name] = numbers.GetValueOrDefault(name, -1) + 1);
            }

            foreach (var node in group)
            {
                node.Set("presStyleCnt", numbers.Values.Max() + 1);
            }
        }

        var known = order.Select(mark => mark.Id).ToHashSet();
        var points = _root.Element(D + "ptLst")!;
        points.Elements(D + "pt").Where(point => point.Get("type") == "pres").Remove();
        var end = points.Elements(D + "pt").Last();
        end.AddAfterSelf(order.Select(mark => mark.Point));
        var subjects = points.Elements(D + "pt").Select(point => point.Get("modelId")).ToHashSet();

        var links = _root.Element(D + "cxnLst")!;
        links.Elements(D + "cxn").Where(link => link.Get("type") is "presOf" or "presParOf").Remove();
        var shows = _shows.Where(link => known.Contains(link.Get("destId") ?? "") && subjects.Contains(link.Get("srcId"))).ToList();
        foreach (var group in shows.GroupBy(link => link.Get("destId")))
        {
            foreach (var (index, link) in group.OrderBy(link => places.GetValueOrDefault(_owners.GetValueOrDefault(link.Get("srcId") ?? "").Box ?? "", -1)).ThenBy(link => link.Int("destOrd")).Index())
            {
                link.Set("destOrd", index);
            }
        }

        foreach (var group in shows.GroupBy(link => link.Get("srcId")))
        {
            foreach (var (index, link) in group.OrderBy(link => order.FindIndex(mark => mark.Id == link.Get("destId"))).Index())
            {
                link.Set("srcOrd", index);
            }
        }

        links.Add(shows);
        links.Add(order.Select(mark => mark.Link).OfType<XElement>());
    }

    [GeneratedRegex(@"\d+")]
    private static partial Regex Number();
}

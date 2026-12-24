using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Ein Feld eines SmartArt mit seiner Verbindung zum übergeordneten Feld.</summary>
internal sealed record SmartArtBox(XElement Point, XElement Link, int Level)
{
    public string Id => Point.Get("modelId") ?? "";

    public string Parent => Link.Get("srcId") ?? "";

    /// <summary>Punkte für den Übergang vom übergeordneten und zum nächsten Feld, etwa Linien und Pfeile.</summary>
    public string FromParent => Link.Get("parTransId") ?? "";

    public string ToNext => Link.Get("sibTransId") ?? "";

    public string[] Ids => [Id, FromParent, ToNext];
}

/// <summary>
/// Das Datenmodell eines SmartArt: ein Baum aus Feldern und ein zweiter aus Darstellungspunkten, die sagen, welche Form
/// welches Feld zeigt.
/// </summary>
internal sealed class SmartArtData(XElement root)
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace D = Ns.Dgm;

    private readonly Dictionary<string, XElement> _points = (root.Element(D + "ptLst")?.Elements(D + "pt") ?? [])
        .DistinctBy(point => point.Get("modelId") ?? "").ToDictionary(point => point.Get("modelId") ?? "");

    public XElement Root => root;

    /// <summary>Bilder und Links, die vielleicht niemand mehr verwendet.</summary>
    public List<string> LostRelations { get; } = [];

    private IEnumerable<XElement> Links(string type) => (root.Element(D + "cxnLst")?.Elements(D + "cxn") ?? []).Where(link => (link.Get("type") ?? "parOf") == type);

    private string? Top => _points.Values.FirstOrDefault(point => point.Get("type") == "doc")?.Get("modelId");

    /// <summary>Die Felder von oben nach unten, wie sie im Textbereich von Office stehen.</summary>
    public List<SmartArtBox> Boxes()
    {
        var children = Links("parOf").ToLookup(link => link.Get("srcId") ?? "");
        var (boxes, seen) = (new List<SmartArtBox>(), new HashSet<string>());
        void Walk(string parent, int level)
        {
            foreach (var link in children[parent].OrderBy(link => link.Int("srcOrd")))
            {
                if (level < 50 && _points.TryGetValue(link.Get("destId") ?? "", out var point) && seen.Add(link.Get("destId")!))
                {
                    boxes.Add(new SmartArtBox(point, link, level));
                    Walk(link.Get("destId")!, level + 1);
                }
            }
        }

        if (Top is { } top)
        {
            Walk(top, 0);
        }

        return boxes;
    }

    /// <summary>Die Felder, deren Text eine Form zeigt, in ihrer Reihenfolge.</summary>
    public List<XElement> ShownIn(string? shape) =>
    [
        .. Links("presOf").Where(link => link.Get("destId") == shape).OrderBy(link => link.Int("destOrd")).ThenBy(link => link.Int("srcOrd"))
            .Select(link => _points.GetValueOrDefault(link.Get("srcId") ?? "")).OfType<XElement>(),
    ];

    // Felder hinzufügen, entfernen und umhängen

    /// <summary>Bringt die Felder in eine neue Ordnung.</summary>
    /// <param name="wanted">Zu jeder Zeile das vorhandene Feld, oder nichts für ein neues, und die Ebene.</param>
    /// <returns>Der Punkt zu jeder Zeile.</returns>
    public List<XElement> Arrange(IReadOnlyList<(SmartArtBox? Known, int Level)> wanted)
    {
        var old = Boxes();
        var shapes = new SmartArtShapes(root, old, Top!);
        var kept = wanted.Select(entry => entry.Known?.Id).OfType<string>().ToHashSet();
        var (now, renewed, open) = (new List<SmartArtBox>(), new Dictionary<string, SmartArtBox?>(), new List<string> { Top! });
        var origin = new Dictionary<string, string> { [Top!] = Top! };
        var last = -1;
        foreach (var (known, level) in wanted)
        {
            var parent = open[level];
            open.RemoveRange(level + 1, open.Count - level - 1);
            last = known is null ? last : old.IndexOf(known);
            var box = known is null ? null : known with { Level = level };
            if (known is null || known.Parent != parent || renewed.ContainsKey(parent))
            {
                // Vorbild ist das nächste Feld an derselben Stelle des Baums, sonst eines derselben Ebene.
                var others = old.Where(other => other != known && other.Point.Get("type") != "asst").OrderBy(other => Math.Abs(old.IndexOf(other) - Math.Max(last, 0))).ToList();
                var model = others.Find(other => other.Parent == origin[parent]) ?? others.Find(other => other.Level == level);
                box ??= Create(model ?? old[0], level);
                renewed[box.Id] = model;
                origin[box.Id] = known?.Id ?? model?.Id ?? "";
                box.Link.Set("srcId", parent);
            }
            else
            {
                origin[box!.Id] = box.Id;
            }

            now.Add(box);
            open.Add(box.Id);
        }

        foreach (var children in now.GroupBy(box => box.Parent))
        {
            foreach (var (index, box) in children.Index())
            {
                box.Link.Set("srcOrd", index);
            }
        }

        var gone = old.Where(box => !kept.Contains(box.Id)).ToList();
        foreach (var box in gone)
        {
            box.Link.Remove();
            box.Ids.Select(id => _points.GetValueOrDefault(id)).OfType<XElement>().Distinct().ToList().ForEach(Remove);
        }

        shapes.Arrange(now, gone, renewed, origin);
        LostRelations.AddRange(shapes.LostRelations);
        return now.ConvertAll(box => box.Point);
    }

    private void Remove(XElement point)
    {
        LostRelations.AddRange(SmartArtShapes.RelationsOf(point));
        point.Remove();
        _points.Remove(point.Get("modelId") ?? "");
    }

    /// <summary>Ein neues Feld, das aussieht wie sein Vorbild, mit seinen Übergängen.</summary>
    private SmartArtBox Create(SmartArtBox model, int level)
    {
        var list = root.Element(D + "ptLst")!;
        var place = list.Elements(D + "pt").FirstOrDefault(point => point.Get("type") == "pres");
        var link = SmartArtShapes.NewId();
        XElement Copy(string id, string type)
        {
            var copy = _points.TryGetValue(id, out var known) ? new XElement(known) : new XElement(D + "pt", new XElement(D + "prSet"), new XElement(D + "spPr"));
            copy.Set("modelId", SmartArtShapes.NewId());
            copy.Set("type", type.Length > 0 ? type : null);
            copy.Set("cxnId", type.Length > 0 ? link : null);
            copy.Element(D + "prSet")?.Set("phldr", null);
            copy.Element(D + "prSet")?.Set("phldrT", null);
            SmartArtShapes.DropPictures(copy);
            if (type.Length > 0)
            {
                copy.Element(D + "t")?.ReplaceWith(new XElement(D + "t", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p")));
            }
            else
            {
                copy.Element(D + "t")?.Elements(A + "p").Skip(1).Remove();
            }

            if (place is null)
            {
                list.Add(copy);
            }
            else
            {
                place.AddBeforeSelf(copy);
            }

            _points[copy.Get("modelId")!] = copy;
            return copy;
        }

        var (box, from, to) = (Copy(model.Id, ""), Copy(model.FromParent, "parTrans"), Copy(model.ToNext, "sibTrans"));
        var line = new XElement(
            D + "cxn", new XAttribute("modelId", link), new XAttribute("srcId", ""), new XAttribute("destId", box.Get("modelId")!), new XAttribute("srcOrd", 0),
            new XAttribute("destOrd", 0), new XAttribute("parTransId", from.Get("modelId")!), new XAttribute("sibTransId", to.Get("modelId")!));
        root.Element(D + "cxnLst")!.Add(line);
        return new SmartArtBox(box, line, level);
    }
}

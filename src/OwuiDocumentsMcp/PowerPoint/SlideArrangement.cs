using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Ordnet Folien neu und löscht sie, samt allem, was auf sie verweist.</summary>
internal sealed class SlideArrangement(Presentation deck)
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private readonly List<Entry> _existing = deck.SlideEntries();

    private Package Package => deck.Package;

    /// <summary>Folien aus der Datei und neue Folien in ihrer endgültigen Reihenfolge. Was fehlt, ist gelöscht.</summary>
    /// <param name="places">Die Reihenfolge.</param>
    /// <param name="added">Die Einträge der neuen Folien.</param>
    public void Apply(IReadOnlyList<SlidePlace> places, IReadOnlyList<XElement> added)
    {
        var ids = places.Select(place => place.New is { } index ? added[index] : _existing[place.Old!.Value - 1].Node).ToList();
        if (deck.Root.Element(P + "sldIdLst") is { } list)
        {
            list.ReplaceNodes(ids);
        }

        ArrangeSections([.. ids.Select(node => node.Long("id"))]);
        var kept = places.Select(place => place.Old).OfType<int>().ToHashSet();
        var used = kept.Select(number => _existing[number - 1].Part).ToHashSet();
        var gone = _existing.Where((entry, index) => !kept.Contains(index + 1) && !used.Contains(entry.Part)).ToList();
        if (gone.Count > 0)
        {
            Delete(gone, ids.Count);
        }
    }

    // Abschnitte

    /// <summary>
    /// Jeder Abschnitt umfasst Folien, die hintereinander liegen. Verschobene Folien gehören danach zu dem Abschnitt, in
    /// dem sie gelandet sind.
    /// </summary>
    private void ArrangeSections(List<long> ids)
    {
        foreach (var list in deck.Root.Descendants().Where(node => node.Name.LocalName == "sectionLst").ToList())
        {
            var space = list.Name.Namespace;
            var sections = list.Elements(space + "section").ToList();
            if (sections.Count == 0)
            {
                continue;
            }

            var known = sections.SelectMany((section, index) => section.Descendants(space + "sldId").Select(node => (Id: node.Long("id"), Section: index)))
                .DistinctBy(entry => entry.Id).ToDictionary(entry => entry.Id, entry => entry.Section);
            var wanted = ids.ConvertAll(id => known.GetValueOrDefault(id, -1));
            for (var index = 0; index < wanted.Count; index++)
            {
                if (wanted[index] < 0)
                {
                    // Neue Folien gehören zu dem Abschnitt davor, ganz vorn zum ersten.
                    wanted[index] = index > 0 ? wanted[index - 1] : wanted.Find(section => section >= 0);
                }
            }

            // Ein ganzer Abschnitt, der umgezogen ist, zieht mit seinem Namen um.
            var middles = new double[sections.Count];
            for (var section = 0; section < sections.Count; section++)
            {
                var places = Enumerable.Range(0, wanted.Count).Where(index => wanted[index] == section).ToList();
                middles[section] = places.Count > 0 ? (places[(places.Count - 1) / 2] + places[places.Count / 2]) / 2.0 : section > 0 ? middles[section - 1] : -1;
            }

            var order = Enumerable.Range(0, sections.Count).OrderBy(section => middles[section]).ToList();
            var owners = Contiguous(wanted.ConvertAll(order.IndexOf), sections.Count);
            foreach (var (place, section) in order.Index())
            {
                sections[section].Elements(space + "sldIdLst").Remove();
                sections[section].AddFirst(new XElement(
                    space + "sldIdLst", ids.Where((_, index) => owners[index] == place).Select(id => new XElement(space + "sldId", new XAttribute("id", id)))));
            }

            list.ReplaceNodes(order.Select(section => sections[section]));
        }
    }

    /// <summary>Teilt eine Folge in zusammenhängende Abschnitte, sodass möglichst wenige Einträge den Abschnitt wechseln.</summary>
    private static int[] Contiguous(List<int> wanted, int count)
    {
        var cost = new int[wanted.Count + 1, count];
        for (var index = wanted.Count - 1; index >= 0; index--)
        {
            for (var section = count - 1; section >= 0; section--)
            {
                var stay = cost[index + 1, section] + (wanted[index] == section ? 0 : 1);
                cost[index, section] = section + 1 < count ? Math.Min(stay, cost[index, section + 1]) : stay;
            }
        }

        var owners = new int[wanted.Count];
        for (var (index, section) = (0, 0); index < wanted.Count;)
        {
            if (section + 1 < count && cost[index, section + 1] < cost[index + 1, section] + (wanted[index] == section ? 0 : 1))
            {
                section++;
            }
            else
            {
                owners[index++] = section;
            }
        }

        return owners;
    }

    // Löschen

    private void Delete(List<Entry> gone, int count)
    {
        var parts = gone.Select(entry => entry.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var numbers = gone.Select(entry => entry.Node.Get("id")).ToHashSet();
        foreach (var owner in Package.Names.Where(name => !name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !parts.Contains(name)).ToList())
        {
            foreach (var relation in Package.Relations(owner).Where(relation => !relation.IsExternal && parts.Contains(relation.Target)).ToList())
            {
                Forget(Package.Tree(owner), relation.Id);
                Package.DropRelation(owner, relation.Id);
            }

            // Ein Folienzoom zeigt ein Bild der Folie und springt zu ihr.
            if (owner.StartsWith("ppt/slides/", StringComparison.OrdinalIgnoreCase) && Package.Read(owner).AsSpan().IndexOf("sldZmObj"u8) >= 0)
            {
                Package.Tree(owner).Descendants().Where(node => node.Name.LocalName == "sldZmObj" && numbers.Contains(node.Get("sldId")))
                    .Select(node => node.Ancestors().Last(outer => outer.Name == Ns.Mc + "AlternateContent" || outer.Name == P + "graphicFrame")).ToList()
                    .ForEach(node => node.Remove());
            }
        }

        RepairShow(count);
        Package.RemoveUnused();
    }

    /// <summary>Entfernt Links auf eine Folie und ihre Einträge in Listen.</summary>
    private static void Forget(XElement root, string id)
    {
        foreach (var node in root.Descendants().Where(node => node.Attributes().Any(attribute => attribute.Name.Namespace == Ns.R && attribute.Value == id)).ToList())
        {
            if (node.Name.LocalName.StartsWith("hlink", StringComparison.Ordinal) || node.Name.LocalName is "sld" or "sldId")
            {
                node.Remove();
            }
        }
    }

    /// <summary>Leere zielgruppenorientierte Präsentationen entfallen, und der Bereich für die Vorführung endet mit der letzten Folie.</summary>
    private void RepairShow(int count)
    {
        var shows = deck.Root.Element(P + "custShowLst");
        var empty = shows?.Elements(P + "custShow").Where(show => !show.Descendants(P + "sld").Any()).ToList() ?? [];
        var lost = empty.Select(show => show.Get("id")).ToHashSet();
        empty.ForEach(show => show.Remove());
        if (shows?.HasElements == false)
        {
            shows.Remove();
        }

        foreach (var show in Package.Related(deck.Main, "presProps").Select(part => Package.Tree(part).Element(P + "showPr")).OfType<XElement>())
        {
            if (show.Element(P + "custShow") is { } custom && lost.Contains(custom.Get("id")))
            {
                custom.ReplaceWith(new XElement(P + "sldAll"));
            }

            if (show.Element(P + "sldRg") is { } range && range.Int("end") > count)
            {
                if (range.Int("st") > count)
                {
                    range.ReplaceWith(new XElement(P + "sldAll"));
                }
                else
                {
                    range.Set("end", count);
                }
            }
        }
    }
}

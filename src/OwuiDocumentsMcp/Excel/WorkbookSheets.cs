using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Blätter löschen, umbenennen und umsortieren.</summary>
internal sealed partial class WorkbookEditor
{
    private List<XElement> AllSheetNodes => [.. _workbook.Element(Ns.S + "sheets")?.Elements() ?? []];

    private static void CheckName(string name)
    {
        if (name.Length is 0 or > 31 || name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 || name[0] == '\'' || name[^1] == '\'')
        {
            throw new DocumentException($"'{name}' is not a valid sheet name (at most 31 characters, none of []:*?/\\).");
        }
    }

    /// <summary>Alter und neuer Name der Blätter, die dieser Aufruf umbenannt hat.</summary>
    private readonly Dictionary<string, string> _renamed = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Das Blatt mit diesem Namen. Ist es im selben Aufruf umbenannt worden, passt auch der alte.</summary>
    private XElement SheetNode(string name, string place) =>
        AllSheetNodes.Find(node => name.Trim().Equals(node.Get("name"), StringComparison.OrdinalIgnoreCase))
        ?? (_renamed.TryGetValue(name.Trim(), out var current) ? AllSheetNodes.Find(node => current.Equals(node.Get("name"), StringComparison.OrdinalIgnoreCase)) : null)
        ?? throw new DocumentException($"{place}: there is no sheet '{name}'. Sheets: {string.Join(", ", AllSheetNodes.Select(node => node.Get("name")))}.");

    // Löschen

    public void DeleteSheets(IReadOnlyCollection<string> names)
    {
        var nodes = names.Select(name => SheetNode(name, "delete_sheets")).Distinct().ToList();
        if (AllSheetNodes.Except(nodes).All(node => node.Get("state") is "hidden" or "veryHidden"))
        {
            throw new DocumentException("delete_sheets: Excel needs at least one visible sheet.");
        }

        foreach (var node in nodes)
        {
            DeleteSheet(node);
        }
    }

    private void DeleteSheet(XElement node)
    {
        var name = node.Get("name") ?? "";
        var before = AllSheetNodes.Select(other => other.Get("name") ?? "").ToList();
        var index = before.IndexOf(name);
        if (Package.Relation(_main, node.Get(Ns.R + "id")) is not { } relation)
        {
            node.Remove();
            return;
        }

        var tables = Package.Related(relation.Target, "table").Select(Package.Tree).ToList();
        if (FeedsSlicer(null, node.Get("sheetId")) || tables.Exists(table => FeedsSlicer(table.Get("id"))))
        {
            throw new DocumentException($"delete_sheets: slicers use data on '{name}'. Delete this sheet in Excel.");
        }

        var caches = Package.Related(relation.Target, "pivotTable").SelectMany(part => Package.Related(part, "pivotCacheDefinition")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        node.Remove();
        _sheets.Remove(name);
        Package.DropRelation(_main, relation.Id);
        MapIndices(old => old == index ? null : old > index ? old - 1 : old);
        foreach (var view in _workbook.Descendants(Ns.S + "customWorkbookView").Where(view => view.Get("activeSheetId") == node.Get("sheetId")))
        {
            view.Set("activeSheetId", AllSheetNodes[0].Get("sheetId"));
        }

        Package.RemoveUnused();
        DropCaches(caches);
        Rewrite(formula =>
        {
            var text = Formulas.MapSheets(formula.Text, known => WithoutSheet(known, name, before));
            return tables.Aggregate(text, (current, table) => Formulas.MapColumns(current, table.Get("displayName") ?? "", null));
        });
    }

    /// <summary>Ein Bezug über mehrere Blätter wie Januar:März!B2 geht mit den übrigen weiter.</summary>
    private static string? WithoutSheet(string known, string name, List<string> order)
    {
        if (known.Equals(name, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var ends = known.Split(':');
        if (ends.Length != 2 || !ends.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            return known;
        }

        int Find(string end) => order.FindIndex(sheet => sheet.Equals(end, StringComparison.OrdinalIgnoreCase));
        var (first, last) = (Find(ends[0]), Find(ends[1]));
        if (first < 0 || last < 0 || first == last)
        {
            return null;
        }

        var step = Math.Sign(last - first);
        first += ends[0].Equals(name, StringComparison.OrdinalIgnoreCase) ? step : 0;
        last -= ends[1].Equals(name, StringComparison.OrdinalIgnoreCase) ? step : 0;
        return first == last ? order[first] : $"{order[first]}:{order[last]}";
    }

    /// <summary>Entfernt die Zwischenspeicher gelöschter Pivottabellen, wenn keine andere sie mehr braucht.</summary>
    private void DropCaches(IEnumerable<string> caches)
    {
        var used = Sheets().SelectMany(sheet => Package.Related(sheet.Part, "pivotTable")).SelectMany(part => Package.Related(part, "pivotCacheDefinition"))
            .Concat(Package.Related(_main, "slicerCache")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var relation in Package.Relations(_main).Where(relation => caches.Contains(relation.Target, StringComparer.OrdinalIgnoreCase) && !used.Contains(relation.Target)).ToList())
        {
            _workbook.Element(Ns.S + "pivotCaches")?.Elements().Where(node => node.Get(Ns.R + "id") == relation.Id).Remove();
            Package.DropRelation(_main, relation.Id);
        }

        if (_workbook.Element(Ns.S + "pivotCaches") is { HasElements: false } empty)
        {
            empty.Remove();
        }

        Package.RemoveUnused();
    }

    /// <summary>Ob Datenschnitte eine Tabelle oder die Pivottabellen eines Blattes filtern.</summary>
    public bool FeedsSlicer(string? tableId, string? sheetId = null) =>
        Package.Relations(_main).Where(relation => relation.Kind is "slicerCache" or "timelineCache" or "timelineCacheDefinition" && Package.Contains(relation.Target))
            .SelectMany(relation => Package.Tree(relation.Target).Descendants())
            .Any(node => (tableId is not null && node.Name.LocalName == "tableSlicerCache" && node.Get("tableId") == tableId)
                || (sheetId is not null && node.Name.LocalName == "pivotTable" && node.Get("tabId") == sheetId));

    /// <summary>Namen und Ansichten nennen Blätter mit ihrer Stelle in der Mappe, ab 0 gezählt.</summary>
    private void MapIndices(Func<int, int?> change)
    {
        foreach (var name in DefinedNameNodes.Where(node => node.Get("localSheetId") is not null).ToList())
        {
            if (change(name.Int("localSheetId")) is { } index)
            {
                name.Set("localSheetId", index);
            }
            else
            {
                name.Remove();
            }
        }

        if (_workbook.Element(Ns.S + "definedNames") is { HasElements: false } empty)
        {
            empty.Remove();
        }

        var nodes = AllSheetNodes;
        foreach (var view in _workbook.Descendants(Ns.S + "workbookView"))
        {
            view.Set("firstSheet", null);
            var active = change(view.Int("activeTab")) ?? Math.Min(view.Int("activeTab"), nodes.Count - 1);
            if (nodes.ElementAtOrDefault(active) is not { } shown || shown.Get("state") is "hidden" or "veryHidden")
            {
                active = Math.Max(0, nodes.FindIndex(node => node.Get("state") is not ("hidden" or "veryHidden")));
            }

            view.Set("activeTab", active == 0 ? null : active);
            // Sind mehrere Blätter ausgewählt, ändert eine Eingabe in Excel alle zugleich.
            for (var index = 0; index < nodes.Count; index++)
            {
                if (Package.Relation(_main, nodes[index].Get(Ns.R + "id")) is { } relation && Package.Contains(relation.Target))
                {
                    Package.Tree(relation.Target).Elements(Ns.S + "sheetViews").Elements().FirstOrDefault()?.Set("tabSelected", index == active ? 1 : null);
                }
            }
        }
    }

    // Umbenennen und ordnen

    private void RenameSheet(SheetEditor sheet, string name)
    {
        CheckName(name);
        var old = sheet.Name;
        var node = SheetNode(old, "new_name");
        if (AllSheetNodes.Exists(other => other != node && name.Equals(other.Get("name"), StringComparison.OrdinalIgnoreCase)))
        {
            throw new DocumentException($"new_name: there is already a sheet '{name}'.");
        }

        string Rename(string known) => string.Join(':', known.Split(':').Select(part => part.Equals(old, StringComparison.OrdinalIgnoreCase) ? name : part));
        Rewrite(formula => Formulas.MapSheets(formula.Text, Rename));
        foreach (var source in PivotSources().Where(source => old.Equals(source.Get("sheet"), StringComparison.OrdinalIgnoreCase) && source.Get(Ns.R + "id") is null))
        {
            source.Set("sheet", name);
        }

        node.Set("name", name);
        _sheets.Remove(old);
        _sheets[name] = sheet;
        sheet.Rename(name);
        _renamed[old] = name;
    }

    /// <summary>Bringt die Blätter in eine neue Reihenfolge. Nicht genannte folgen dahinter wie bisher.</summary>
    public void OrderSheets(IEnumerable<string> names)
    {
        var before = AllSheetNodes;
        var after = names.Select(name => SheetNode(name, "sheet_order")).Distinct().ToList();
        after.AddRange(before.Except(after));
        before.ForEach(node => node.Remove());
        _workbook.Element(Ns.S + "sheets")!.Add(after);
        MapIndices(old => old < before.Count ? after.IndexOf(before[old]) : null);
    }
}

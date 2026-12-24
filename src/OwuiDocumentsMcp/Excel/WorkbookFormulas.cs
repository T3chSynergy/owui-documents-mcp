using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Eine Formel irgendwo in der Mappe, als Text eines Elements oder Attributs.</summary>
/// <param name="Node">Das Element oder Attribut.</param>
/// <param name="Sheet">Das Blatt, das für Bezüge ohne Blattnamen gilt.</param>
/// <param name="Place">Wo sie steht, für Meldungen an das Modell.</param>
internal sealed record WorkbookFormula(XObject Node, string Sheet, string Place)
{
    public string Text
    {
        get => Node is XAttribute attribute ? attribute.Value : ((XElement)Node).Value;
        set
        {
            if (Node is XAttribute attribute)
            {
                attribute.Value = value;
            }
            else
            {
                ((XElement)Node).Value = value;
            }
        }
    }

    /// <summary>Die Zelle, in der die Formel steht.</summary>
    public XElement? Cell => Node is XElement { Name.LocalName: "f" } node && node.Parent?.Name == Ns.S + "c" ? node.Parent : null;

    /// <summary>Ob es die Stelle noch gibt. Sie kann inzwischen selbst gelöscht sein.</summary>
    public bool IsInUse => Node is XAttribute { Parent: not null } || (Node is XElement { Parent: not null } && (Cell is null || Cell.Parent?.Parent is not null));

    /// <summary>Sprungziele von Links. Ein Ziel, das es nicht mehr gibt, bleibt stehen wie in Excel.</summary>
    public bool IsLink => Node is XAttribute { Name.LocalName: "location" };
}

internal sealed partial class WorkbookEditor
{
    /// <summary>Alle Formeln der Mappe: Zellen, Regeln, Tabellen, Diagramme, Steuerelemente, Links und Namen.</summary>
    public IEnumerable<WorkbookFormula> AllFormulas()
    {
        foreach (var sheet in Sheets())
        {
            foreach (var node in sheet.Root.Descendants())
            {
                if (node.Name == Ns.S + "f")
                {
                    if (node.Value.Length > 0)
                    {
                        yield return new WorkbookFormula(node, sheet.Name, $"{sheet.Name}!{node.Parent?.Get("r")}");
                    }
                }
                else if (node.Name == Ns.Xm + "f" || (node.Name.Namespace == Ns.S && node.Name.LocalName is "formula" or "formula1" or "formula2"))
                {
                    yield return new WorkbookFormula(node, sheet.Name, $"a rule on sheet {sheet.Name}");
                }
                else if (node.Name == Ns.S + "hyperlink" && node.Attribute("location") is { } link)
                {
                    yield return new WorkbookFormula(link, sheet.Name, $"a link on sheet {sheet.Name}");
                }
            }

            foreach (var node in sheet.Tables().SelectMany(table => table.Descendants()).Where(node => node.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
            {
                yield return new WorkbookFormula(node, sheet.Name, $"a table on sheet {sheet.Name}");
            }

            foreach (var part in Package.Related(sheet.Part, "ctrlProp"))
            {
                foreach (var link in Package.Tree(part).Attributes().Where(node => node.Name.LocalName is "fmlaLink" or "fmlaRange" or "fmlaGroup" or "fmlaTxbx"))
                {
                    yield return new WorkbookFormula(link, sheet.Name, $"a control on sheet {sheet.Name}");
                }
            }

            foreach (var formula in Drawn(sheet.Part, sheet.Name))
            {
                yield return formula;
            }
        }

        foreach (var part in Package.Related(_main, "chartsheet"))
        {
            foreach (var formula in Drawn(part, ""))
            {
                yield return formula;
            }
        }

        foreach (var node in DefinedNameNodes)
        {
            yield return new WorkbookFormula(node, "", $"the name {node.Get("name")}");
        }
    }

    /// <summary>Bezüge in Diagrammen und in Formen, die den Inhalt einer Zelle zeigen.</summary>
    private IEnumerable<WorkbookFormula> Drawn(string sheetPart, string sheet)
    {
        foreach (var drawing in Package.Related(sheetPart, "drawing"))
        {
            foreach (var text in Package.Tree(drawing).Descendants().Attributes("textlink").Where(text => text.Value.Length > 0))
            {
                yield return new WorkbookFormula(text, sheet, $"a shape on sheet {sheet}");
            }

            foreach (var chart in Package.Related(drawing, "chart").Concat(Package.Related(drawing, "chartEx")).Select(Package.Tree))
            {
                var place = ChartReader.Title(chart) is { Length: > 0 } title ? $"the chart '{title}'" : $"a chart on sheet {sheet}";
                foreach (var node in chart.Descendants().Where(node => node.Name.LocalName is "f" or "sqref" && !node.HasElements && node.Value.Length > 0))
                {
                    yield return new WorkbookFormula(node, sheet, place);
                }
            }
        }
    }

    /// <summary>Bereiche, aus denen Pivottabellen ihre Daten lesen.</summary>
    public IEnumerable<XElement> PivotSources() =>
        Package.Related(_main, "pivotCacheDefinition").SelectMany(part => Package.Tree(part).Descendants())
            .Where(node => node.Name.LocalName is "worksheetSource" or "rangeSet");

    private readonly List<WorkbookFormula> _lost = [];

    /// <summary>Ändert alle Formeln und merkt sich die, denen dabei ein Bezug verloren geht.</summary>
    public void Rewrite(Func<WorkbookFormula, string> change)
    {
        foreach (var formula in AllFormulas().ToList())
        {
            var before = formula.Text;
            var after = change(formula);
            if (after == before)
            {
                continue;
            }

            var isLost = after.Contains(Formulas.Lost, StringComparison.Ordinal) && !before.Contains(Formulas.Lost, StringComparison.Ordinal);
            if (isLost && formula.IsLink)
            {
                continue;
            }

            if (isLost && formula.Node is XElement name && name.Get("name")?.StartsWith("_xlnm.", StringComparison.Ordinal) == true)
            {
                name.Remove(); // Druckbereiche, Drucktitel und Filter
                continue;
            }

            formula.Text = after;
            if (isLost)
            {
                _lost.Add(formula);
            }
        }
    }

    /// <summary>Sagt dem Modell, welche Formeln durch das Löschen einen Bezug verloren haben.</summary>
    public void ReportLost()
    {
        var places = _lost.Where(formula => formula.Text.Contains(Formulas.Lost, StringComparison.Ordinal) && formula.IsInUse).Select(formula => formula.Cell is { } cell ? $"{SheetOf(cell)}!{cell.Get("r")}" : formula.Place).Distinct().ToList();
        if (places.Count > 0)
        {
            Warnings.Add($"The deleted cells were still used by {string.Join(", ", places.Take(10))}{(places.Count > 10 ? $" and {places.Count - 10} more" : "")}. "
                + "These now show #REF!. Correct them or ask the user.");
        }
    }

    private string SheetOf(XElement cell) => Sheets().Find(sheet => sheet.Root == cell.AncestorsAndSelf().Last())?.Name ?? "";
}

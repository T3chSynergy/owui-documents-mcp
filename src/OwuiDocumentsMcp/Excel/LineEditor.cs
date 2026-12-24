using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>
/// Fügt Zeilen oder Spalten in ein Blatt ein oder löscht sie und passt alles an, was auf die Zellen verweist: Formeln,
/// Tabellen, Regeln, Diagramme, Kommentare und Druckeinstellungen.
/// </summary>
internal sealed partial class LineEditor(WorkbookEditor book, SheetEditor sheet, LineShift shift)
{
    /// <summary>Elemente, die ohne Inhalt nicht im Blatt stehen dürfen.</summary>
    private static readonly HashSet<string> Containers =
    [
        "mergeCells", "dataValidations", "conditionalFormattings", "hyperlinks", "ignoredErrors", "protectedRanges", "cellWatches", "rowBreaks",
        "colBreaks", "sparklines", "sparklineGroup", "sparklineGroups", "scenario", "scenarios", "ext", "extLst",
    ];

    private readonly Package _package = book.Package;

    private string Things => shift.IsColumn ? "columns" : "rows";

    public void Run()
    {
        CheckPivots();
        CheckArrays();
        CheckTables();
        MoveRules();
        // Die Formeln brauchen noch die alten Adressen ihrer Zellen.
        book.Rewrite(formula => Formulas.Shift(
            formula.Text, formula.Sheet, shift, formula.Cell?.Get("r") is { } address ? CellRef.Split(address) : null));
        sheet.MoveLines(shift);
        MoveAreas();
        MoveView();
        MoveBreaks();
        MoveTables();
        MovePivots();
        MoveDrawings();
        MoveComments();
    }

    // Was sich nicht teilen lässt

    private void CheckPivots()
    {
        foreach (var place in _package.Related(sheet.Part, "pivotTable").Select(part => _package.Tree(part)))
        {
            if (Bounds(place.Element(Ns.S + "location")) is not { } area)
            {
                continue;
            }

            var (from, to) = Lines(area);
            if (shift.DeletesAny(from, to) || shift.Splits(from, to))
            {
                throw new DocumentException($"{sheet.Name}: the pivot table {place.Get("name")} covers {area}. Its {Things} can only be changed in Excel.");
            }
        }
    }

    private void CheckArrays()
    {
        if (shift.IsRepeat)
        {
            return; // Beim Füllen einer Vorlage wächst der Bereich mit.
        }

        foreach (var cell in sheet.Cells.Values)
        {
            // Ein Ergebnis, das von selbst überläuft (cm), rechnet Excel in jeder Größe neu.
            if (cell.Element(Ns.S + "f") is not { } formula || formula.Get("t") is not ("array" or "dataTable") || cell.Get("cm") is not null
                || Bounds(formula) is not { } area)
            {
                continue;
            }

            var (from, to) = Lines(area);
            // Zu einer Datentabelle gehören auch die Werte links und über ihr.
            from -= formula.Get("t") == "dataTable" ? 1 : 0;
            if ((shift.DeletesAny(from, to) && !shift.DeletesAll(from, to)) || shift.Splits(from, to))
            {
                throw new DocumentException($"{sheet.Name}: one array formula fills {area}. Change its {Things} only together.");
            }
        }
    }

    private void CheckTables()
    {
        foreach (var table in sheet.Tables())
        {
            if (Bounds(table) is not { } area)
            {
                continue;
            }

            var name = table.Get("displayName");
            var (from, to) = Lines(area);
            if (shift.DeletesAny(from, to) && book.FeedsSlicer(table.Get("id")))
            {
                if (shift.IsColumn || shift.DeletesAll(from, to))
                {
                    throw new DocumentException($"{sheet.Name}: slicers use the table {name}. Its {Things} can only be deleted in Excel.");
                }
            }

            if (shift.IsColumn || shift.DeletesAll(from, to))
            {
                continue;
            }

            var headers = table.Int("headerRowCount", 1);
            if (headers > 0 && shift.DeletesAny(from, from))
            {
                throw new DocumentException(
                    $"{sheet.Name}: row {from} is the header of the table {name}. To delete the table, delete all of its rows {from}-{to}.");
            }

            if (shift.DeletesAll(from + headers, to - table.Int("totalsRowCount")))
            {
                throw new DocumentException(
                    $"{sheet.Name}: the table {name} needs at least one row of data. Keep row {from + headers} and empty its cells, "
                    + $"or delete the whole table with its rows {from}-{to}.");
            }
        }
    }

    // Bereiche im Blatt

    private (int From, int To) Lines(Area area) => shift.IsColumn ? (area.Left, area.Right) : (area.Top, area.Bottom);

    private static Area? Bounds(XElement? node)
    {
        try
        {
            return node?.Get("ref") is { Length: > 0 } text ? CellRef.Bounds(text) : null;
        }
        catch (DocumentException)
        {
            return null;
        }
    }

    private Area? Move(Area area, Growth growth)
    {
        var (from, to) = Lines(area);
        return shift.Range(from, to, growth) is not var (first, last)
            ? null
            : shift.IsColumn
                ? area with { Left = first, Right = last }
                : area with { Top = first, Bottom = last };
    }

    /// <summary>Die Bereiche nach der Änderung, durch Leerzeichen getrennt. Leer, wenn keiner bleibt.</summary>
    private string Move(string areas, Growth growth) => string.Join(' ', areas.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(piece =>
    {
        try
        {
            return Move(CellRef.Bounds(piece), growth)?.ToString() ?? "";
        }
        catch (DocumentException)
        {
            // Ganze Spalten wie B:D, die es nur in wenigen Angaben gibt.
            var moved = Formulas.Shift(piece, sheet.Name, shift);
            return moved == Formulas.Lost ? "" : moved;
        }
    }).Where(piece => piece.Length > 0));

    /// <summary>
    /// Formeln in bedingten Formaten und Gültigkeitsregeln gelten für die erste Zelle ihres Bereichs. Wird sie gelöscht,
    /// gilt die Regel ab der nächsten.
    /// </summary>
    private void MoveRules()
    {
        foreach (var rule in sheet.Root.Descendants().Where(node => node.Name.LocalName is "conditionalFormatting" or "dataValidation").ToList())
        {
            if ((rule.Get("sqref") ?? rule.Element(Ns.Xm + "sqref")?.Value) is not { Length: > 0 } areas)
            {
                continue;
            }

            int first;
            try
            {
                first = areas.Split(' ', StringSplitOptions.RemoveEmptyEntries).Min(piece => Lines(CellRef.Bounds(piece)).From);
            }
            catch (DocumentException)
            {
                continue;
            }

            if (shift.Move(first) is not null)
            {
                continue;
            }

            var left = areas.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(piece => Lines(CellRef.Bounds(piece)))
                .Where(lines => !shift.DeletesAll(lines.From, lines.To)).Select(lines => lines.From).Order().FirstOrDefault();
            if (left == 0)
            {
                continue;
            }

            while (shift.Move(left) is null)
            {
                left++;
            }

            foreach (var formula in rule.Descendants().Where(node => node.Name == Ns.Xm + "f" || node.Name.LocalName is "formula" or "formula1" or "formula2" && !node.HasElements))
            {
                formula.Value = shift.IsColumn ? Formulas.Translate(formula.Value, 0, left - first) : Formulas.Translate(formula.Value, left - first);
            }
        }
    }

    private void MoveAreas()
    {
        var gone = new List<XElement>();
        var filter = sheet.Root.Element(Ns.S + "autoFilter");
        var filtered = Bounds(filter);
        foreach (var node in sheet.Root.Descendants().Where(node => node.Name != Ns.S + "c" && node.Name != Ns.S + "row" && node.Name.LocalName != "selection"))
        {
            var kind = node.Name.LocalName;
            if (node.Get("ref") is { Length: > 0 } area)
            {
                // Verbundene Zellen in der letzten Zeile sollen neue Zeilen darunter nicht verschlucken.
                var moved = Move(area, kind is "mergeCell" or "hyperlink" or "f" ? Growth.Never : shift.IsRepeat ? Growth.Always : Growth.Lists);
                node.Set("ref", moved);
                if (moved.Length == 0 || (kind == "mergeCell" && !moved.Contains(':', StringComparison.Ordinal)))
                {
                    gone.Add(node);
                }
            }

            if (node.Get("sqref") is { Length: > 0 } rule)
            {
                var moved = Move(rule, Growth.Always);
                node.Set("sqref", moved);
                if (moved.Length == 0)
                {
                    gone.Add(node);
                }
            }

            if (node.Name == Ns.Xm + "sqref")
            {
                node.Value = Move(node.Value, Growth.Always);
                if (node.Value.Length == 0)
                {
                    gone.Add(node.Parent!);
                }
            }

            if (kind is "cellWatch" or "inputCells" && node.Get("r") is { Length: > 0 } cell)
            {
                var moved = Move(cell, Growth.Never);
                node.Set("r", moved);
                if (moved.Length == 0)
                {
                    gone.Add(node);
                }
            }

            foreach (var name in new[] { "r1", "r2" })
            {
                if (kind == "f" && node.Get(name) is { Length: > 0 } input)
                {
                    node.Set(name, Move(input, Growth.Never) is { Length: > 0 } moved ? moved : input);
                }
            }
        }

        foreach (var node in gone.Where(node => node.Parent is not null))
        {
            RemoveWithEmptyParents(node);
        }

        if (filtered is { } old)
        {
            MoveFilterColumns(filter!, old.Left);
        }

        foreach (var list in sheet.Root.Descendants().Where(node => node.Name.LocalName is "mergeCells" or "dataValidations" && node.Get("count") is not null))
        {
            list.Set("count", list.Elements().Count());
        }

    }

    private void RemoveWithEmptyParents(XElement node)
    {
        var parent = node.Parent;
        node.Remove();
        while (parent is { HasElements: false, Parent: { } next } && parent != sheet.Root && Containers.Contains(parent.Name.LocalName))
        {
            parent.Remove();
            parent = next;
        }
    }

    /// <summary>Die Spalten eines Filters sind ab seinem linken Rand gezählt.</summary>
    private void MoveFilterColumns(XElement filter, int oldLeft)
    {
        if (!shift.IsColumn || Bounds(filter) is not { } area)
        {
            return;
        }

        foreach (var column in filter.Elements(Ns.S + "filterColumn").ToList())
        {
            if (shift.Move(oldLeft + column.Int("colId")) is { } moved)
            {
                column.Set("colId", moved - area.Left);
            }
            else
            {
                column.Remove();
            }
        }
    }

    // Ansicht und Druck

    private void MoveView()
    {
        foreach (var view in sheet.Root.Elements(Ns.S + "sheetViews").Elements(Ns.S + "sheetView"))
        {
            var first = view.Get("topLeftCell") is { } top ? Lines(CellRef.Bounds(top)).From : 1;
            if (view.Element(Ns.S + "pane") is { } pane)
            {
                var split = shift.IsColumn ? "xSplit" : "ySplit";
                if (pane.Get("state") is "frozen" or "frozenSplit" && pane.Int(split) is var fixedLines and > 0)
                {
                    var left = shift.Range(first, first + fixedLines - 1, Growth.Never) is var (from, to) ? to - from + 1 : 0;
                    pane.Set(split, left > 0 ? left : null);
                }

                MoveCell(pane, "topLeftCell");
                if (pane.Get("xSplit") is null && pane.Get("ySplit") is null)
                {
                    pane.Remove();
                    view.Elements(Ns.S + "selection").Skip(1).Remove();
                    view.Element(Ns.S + "selection")?.Set("pane", null);
                }
            }

            MoveCell(view, "topLeftCell");
            foreach (var selection in view.Elements(Ns.S + "selection"))
            {
                MoveCell(selection, "activeCell");
                selection.Set("activeCellId", null);
                if (selection.Get("sqref") is not null)
                {
                    selection.Set("sqref", selection.Get("activeCell") ?? "A1");
                }
            }
        }
    }

    private void MoveCell(XElement node, string name)
    {
        if (node.Get(name) is { Length: > 0 } address)
        {
            var (row, column) = CellRef.Split(address);
            node.Set(name, shift.IsColumn ? CellRef.Address(row, shift.MoveOrNext(column)) : CellRef.Address(shift.MoveOrNext(row), column));
        }
    }

    private void MoveBreaks()
    {
        if (sheet.Root.Element(Ns.S + (shift.IsColumn ? "colBreaks" : "rowBreaks")) is not { } breaks)
        {
            return;
        }

        // Der Umbruch steht hinter der Zeile oder Spalte mit dieser Nummer.
        var seen = new HashSet<int>();
        foreach (var node in breaks.Elements(Ns.S + "brk").ToList())
        {
            var moved = shift.Range(1, Math.Max(1, node.Int("id")), Growth.Never) is var (_, last) ? last : 0;
            node.Set("id", moved);
            if (moved == 0 || !seen.Add(moved))
            {
                node.Remove();
            }
        }

        breaks.Set("count", breaks.Elements().Count());
        breaks.Set("manualBreakCount", breaks.Elements().Count(node => node.Flag("man")));
        if (!breaks.HasElements)
        {
            breaks.Remove();
        }
    }

    // Tabellen und Pivottabellen

    private void MoveTables()
    {
        foreach (var part in _package.Related(sheet.Part, "table"))
        {
            var table = _package.Tree(part);
            if (Bounds(table) is not { } old)
            {
                continue;
            }

            var hasTotals = table.Int("totalsRowCount") > 0;
            var growth = shift.IsRepeat ? Growth.Always : hasTotals && !shift.IsColumn ? Growth.Never : Growth.Lists;
            if (Move(old, growth) is not { } area)
            {
                sheet.RemoveTable(part);
                continue;
            }

            if (!shift.IsColumn && hasTotals && shift.Move(old.Bottom) is null)
            {
                table.Set("totalsRowCount", null);
                table.Set("totalsRowShown", 0);
            }

            foreach (var node in table.DescendantsAndSelf().Where(node => node.Get("ref") is { Length: > 0 }).ToList())
            {
                var moved = node == table ? area.ToString() : Move(node.Get("ref")!, growth);
                node.Set("ref", moved);
                if (moved.Length == 0)
                {
                    node.Remove();
                }
            }

            if (shift.IsColumn)
            {
                MoveTableColumns(table, old, area);
            }
        }
    }

    private void MoveTableColumns(XElement table, Area old, Area area)
    {
        if (table.Element(Ns.S + "autoFilter") is { } filter)
        {
            MoveFilterColumns(filter, old.Left);
        }

        if (table.Element(Ns.S + "tableColumns") is not { } columns)
        {
            return;
        }

        var nodes = columns.Elements(Ns.S + "tableColumn").ToList();
        if (shift.Count > 0)
        {
            var number = nodes.Max(node => node.Int("id")) + 1;
            var before = nodes.ElementAtOrDefault(shift.After - old.Left);
            // Den Namen bekommt die Spalte danach aus ihrer Kopfzelle.
            var added = Enumerable.Range(number, area.Right - area.Left + 1 - nodes.Count).Select(id =>
                new XElement(Ns.S + "tableColumn", new XAttribute("id", id), new XAttribute("name", $"Column{id}"))).ToList();
            if (added.Count > 0 && before is not null)
            {
                before.AddAfterSelf(added);
            }
        }
        else
        {
            var name = table.Get("displayName") ?? "";
            var gone = nodes.Where((_, index) => shift.Move(old.Left + index) is null).ToList();
            var names = gone.Select(TableColumnName).ToHashSet(StringComparer.OrdinalIgnoreCase);
            gone.ForEach(node => node.Remove());
            if (names.Count > 0)
            {
                book.Rewrite(formula => Formulas.MapColumns(formula.Text, name, column => names.Contains(column) ? null : column));
            }
        }

        columns.Set("count", columns.Elements().Count());
    }

    /// <summary>Der Name einer Tabellenspalte. Umbrüche stehen als _x000a_ in der Datei.</summary>
    public static string TableColumnName(XElement column) =>
        CodedSign().Replace(column.Get("name") ?? "", match => ((char)int.Parse(match.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());

    private void MovePivots()
    {
        foreach (var node in _package.Related(sheet.Part, "pivotTable").Select(part => _package.Tree(part).Element(Ns.S + "location")))
        {
            if (Bounds(node) is { } area)
            {
                node!.Set("ref", Move(area, Growth.Never));
            }
        }

        foreach (var source in book.PivotSources().Where(node => sheet.Name.Equals(node.Get("sheet"), StringComparison.OrdinalIgnoreCase) && node.Get(Ns.R + "id") is null))
        {
            if (Bounds(source) is { } area && Move(area, Growth.Lists) is { } moved)
            {
                source.Set("ref", moved);
            }
        }
    }

    // Diagramme, Bilder und Steuerelemente

    private void MoveDrawings()
    {
        foreach (var part in _package.Related(sheet.Part, "drawing"))
        {
            var root = _package.Tree(part);
            var gone = root.Elements().Where(IsGone).ToList();
            if (gone.Count > 0)
            {
                gone.ForEach(node => node.Remove());
                var used = root.Descendants().Attributes().Where(node => node.Name.Namespace == Ns.R).Select(node => node.Value).ToHashSet();
                foreach (var relation in _package.Relations(part).Where(relation => !used.Contains(relation.Id)).ToList())
                {
                    _package.DropRelation(part, relation.Id);
                }

                _package.RemoveUnused();
                book.Warnings.Add($"{sheet.Name}: {gone.Count} pictures, charts or shapes inside the deleted {Things} were deleted too.");
            }

            foreach (var anchor in root.Elements())
            {
                MoveAnchor(anchor, Ns.Xdr, anchor.Get("editAs"));
            }
        }

        // Steuerelemente und eingebettete Objekte tragen ihre Lage im Blatt selbst.
        foreach (var anchor in sheet.Root.Descendants(Ns.S + "anchor"))
        {
            MoveAnchor(anchor, Ns.S, anchor.Flag("moveWithCells") ? anchor.Flag("sizeWithCells") ? null : "oneCell" : "absolute");
        }
    }

    private bool IsGone(XElement anchor)
    {
        if (shift.Count > 0 || anchor.Get("editAs") is "oneCell" or "absolute" || Edge(anchor.Element(Ns.Xdr + "from")) is not { } from
            || Edge(anchor.Element(Ns.Xdr + "to")) is not { } to)
        {
            return false;
        }

        // Eine Form, die genau am Anfang einer Zeile endet, liegt nicht mehr in ihr.
        var isAtStart = anchor.Element(Ns.Xdr + "to")!.Element(Ns.Xdr + (shift.IsColumn ? "colOff" : "rowOff"))?.Value is "0" && to > from;
        return shift.DeletesAll(from, isAtStart ? to - 1 : to);
    }

    /// <summary>Zeile oder Spalte einer Ecke, ab 1 gezählt wie überall sonst.</summary>
    private int? Edge(XElement? corner) =>
        corner?.Elements().FirstOrDefault(node => node.Name.LocalName == (shift.IsColumn ? "col" : "row")) is { } line && int.TryParse(line.Value, CultureInfo.InvariantCulture, out var number)
            ? number + 1
            : null;

    private void MoveAnchor(XElement anchor, XNamespace space, string? editAs)
    {
        var (from, to) = (anchor.Element(space + "from"), anchor.Element(space + "to"));
        if (editAs == "absolute" || Edge(from) is not { } start)
        {
            return;
        }

        var moved = shift.MoveOrNext(start);
        SetEdge(from!, moved, isReset: shift.Move(start) is null);
        if (Edge(to) is { } end)
        {
            // Formen, die nur mitwandern, behalten ihre Größe.
            SetEdge(to!, editAs == "oneCell" ? end + moved - start : shift.MoveOrNext(end), isReset: editAs != "oneCell" && shift.Move(end) is null);
        }
    }

    private void SetEdge(XElement corner, int line, bool isReset)
    {
        var name = shift.IsColumn ? "col" : "row";
        corner.Elements().First(node => node.Name.LocalName == name).Value = Digits(line - 1);
        if (isReset && corner.Elements().FirstOrDefault(node => node.Name.LocalName == name + "Off") is { } offset)
        {
            offset.Value = "0";
        }
    }

    // Kommentare

    private void MoveComments()
    {
        var comments = _package.Related(sheet.Part, "comments").Concat(_package.Related(sheet.Part, "threadedComment"))
            .SelectMany(part => _package.Tree(part).Descendants()).Where(node => node.Name.LocalName is "comment" or "threadedComment").ToList();
        foreach (var comment in comments)
        {
            var moved = Move(comment.Get("ref") ?? "", Growth.Never);
            if (moved.Length == 0)
            {
                comment.Remove();
            }

            comment.Set("ref", moved);
        }

        foreach (var part in _package.Related(sheet.Part, "vmlDrawing"))
        {
            // Die Kästchen der Kommentare stehen in VML, das nicht immer gültiges XML ist.
            _package.Write(part, Encoding.UTF8.GetBytes(CommentBox().Replace(Encoding.UTF8.GetString(_package.Read(part)), MoveBox)));
        }
    }

    private string MoveBox(Match box)
    {
        var line = shift.IsColumn ? CommentColumn() : CommentRow();
        var text = box.Value;
        var from = 0;
        if (line.Match(text) is { Success: true } place)
        {
            from = int.Parse(place.Groups[2].Value, CultureInfo.InvariantCulture) + 1;
            if (shift.Move(from) is not { } moved)
            {
                return "";
            }

            text = line.Replace(text, $"${{1}}{Digits(moved - 1)}$3");
        }

        return BoxAnchor().Replace(text, match =>
        {
            var numbers = match.Groups[2].Value.Split(',').Select(number => int.TryParse(number, CultureInfo.InvariantCulture, out var known) ? known : 0).ToList();
            if (numbers.Count != 8)
            {
                return match.Value;
            }

            // Spalte, Abstand, Zeile, Abstand der linken oberen Ecke, danach dasselbe für die rechte untere
            var index = shift.IsColumn ? 0 : 2;
            var start = from > 0 ? from : numbers[index] + 1;
            var delta = shift.MoveOrNext(start) - start;
            (numbers[index], numbers[index + 4]) = (Math.Max(0, numbers[index] + delta), Math.Max(0, numbers[index + 4] + delta));
            return match.Groups[1].Value + string.Join(", ", numbers) + match.Groups[3].Value;
        });
    }

    private static string Digits(int number) => number.ToString(CultureInfo.InvariantCulture);

    [GeneratedRegex(@"<v:shape\b[^>]*>.*?</v:shape\s*>", RegexOptions.Singleline)]
    private static partial Regex CommentBox();

    [GeneratedRegex(@"(<x:Row>\s*)(\d{1,8})(\s*</x:Row>)")]
    private static partial Regex CommentRow();

    [GeneratedRegex(@"(<x:Column>\s*)(\d{1,8})(\s*</x:Column>)")]
    private static partial Regex CommentColumn();

    [GeneratedRegex(@"(<x:Anchor>)([^<]*)(</x:Anchor>)")]
    private static partial Regex BoxAnchor();

    [GeneratedRegex("_x([0-9A-Fa-f]{4})_")]
    private static partial Regex CodedSign();
}

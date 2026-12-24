using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Zeilen und Spalten in einem vorhandenen Blatt einfügen und löschen.</summary>
internal sealed partial class SheetEditor
{
    private const int MaxInserted = 10_000;

    /// <summary>Alle Nummern meinen das Blatt vor der Änderung, auch wenn mehreres auf einmal passiert.</summary>
    public void Arrange(SheetInput input)
    {
        var rows = string.IsNullOrWhiteSpace(input.DeleteRows) ? [] : Selection.Parse(input.DeleteRows, LastLine(isColumn: false), $"{Name}: delete_rows", "rows");
        var columns = string.IsNullOrWhiteSpace(input.DeleteColumns) ? [] : ColumnsIn(input.DeleteColumns);
        ExpectKept(input, rows, columns);
        Arrange(isColumn: false, [.. (input.InsertRows ?? []).Select(entry => (entry.AfterRow, entry.Rows))], rows);
        Arrange(isColumn: true, [.. (input.InsertColumns ?? []).Select(entry => (ColumnIn(entry.AfterColumn, "after_column"), entry.Columns))], columns);
    }

    /// <summary>Lehnt Inhalte ab, die mit den gelöschten Zeilen und Spalten gleich wieder verschwänden.</summary>
    private void ExpectKept(SheetInput input, List<int> rows, List<int> columns)
    {
        void Expect(string place, int row, int column, object? value)
        {
            if (Placeholders.AsText(value).Length > 0 && (rows.Contains(row) || columns.Contains(column)))
            {
                throw Selection.Deleted($"{Name}: {place}", rows.Contains(row) ? $"row {row}" : $"column {CellRef.ColumnName(column)}");
            }
        }

        if (rows.Count == 0 && columns.Count == 0)
        {
            return;
        }

        foreach (var (address, value) in input.Cells ?? [])
        {
            var (row, column) = CellRef.Split(address);
            Expect($"'{address}' in cells", row, column, value);
        }

        var (top, left) = CellRef.Split(input.Start);
        foreach (var (y, line) in (input.Rows ?? []).Index())
        {
            foreach (var (x, value) in line.Index())
            {
                Expect($"rows[{y}][{x}]", top + y, left + x, value);
            }
        }

        foreach (var (key, value) in (input.InsertRows ?? []).SelectMany(entry => entry.Rows).SelectMany(line => line))
        {
            Expect($"'{key}' in insert_rows", 0, Key(key, isColumn: false), value);
        }

        foreach (var (key, value) in (input.InsertColumns ?? []).SelectMany(entry => entry.Columns).SelectMany(line => line))
        {
            Expect($"'{key}' in insert_columns", Key(key, isColumn: true), 0, value);
        }
    }

    private void Arrange(bool isColumn, List<(int After, List<Dictionary<string, object?>> Lines)> inserts, List<int> deleted)
    {
        // Von hinten nach vorn, damit die Nummern davor stimmen.
        foreach (var group in inserts.GroupBy(entry => entry.After).OrderByDescending(group => group.Key))
        {
            Insert(isColumn, group.Key, [.. group.SelectMany(entry => entry.Lines)]);
        }

        if (deleted.Count > 0)
        {
            Delete(isColumn, deleted.Select(line => line + inserts.Where(entry => entry.After < line).Sum(entry => entry.Lines.Count)));
        }
    }

    private int LastLine(bool isColumn) => isColumn
        ? Math.Max(
            Cells.Keys.Select(key => key.Column).Append(1).Max(),
            Root.Elements(Ns.S + "cols").Elements().Select(node => node.Int("max")).Where(last => last < CellRef.MaxColumn).Append(1).Max())
        : _rowNumbers.Count > 0 ? _rowNumbers.Max : 1;

    private int ColumnIn(string? text, string place)
    {
        var name = (text ?? "").Trim().TrimStart('$');
        return name is "" or "0"
            ? 0
            : CellRef.ColumnNumber(name) is var number and > 0
                ? number
                : throw new DocumentException($"{Name}: '{text}' in {place} is not a column such as C.");
    }

    private List<int> ColumnsIn(string text)
    {
        var columns = new SortedSet<int>();
        var last = LastLine(isColumn: true);
        foreach (var part in text.Trim('[', ']', ' ').Replace('–', '-').Replace(':', '-').Replace(';', ',').Split(','))
        {
            var ends = part.Split('-').Select(end => ColumnIn(end, "delete_columns")).ToList();
            if (ends.Count > 2 || ends.Contains(0) || ends[0] > ends[^1])
            {
                throw new DocumentException($"{Name}: '{text}' in delete_columns is not a selection such as 'C' or 'C,F-G'.");
            }

            if (ends[^1] > last)
            {
                throw new DocumentException($"{Name}: column {CellRef.ColumnName(ends[^1])} in delete_columns is empty. The last used one is {CellRef.ColumnName(last)}.");
            }

            columns.UnionWith(Enumerable.Range(ends[0], ends[^1] - ends[0] + 1));
        }

        return [.. columns];
    }

    // Löschen

    public void Delete(bool isColumn, IEnumerable<int> lines)
    {
        var shift = LineShift.Delete(Name, isColumn, lines);
        // Eine laufende Summe wie =B5+C6 verliert mit Zeile 5 ihren Vorgänger. War sie überall gleich ausgefüllt, geht sie
        // mit der Zeile davor weiter.
        var filled = new Dictionary<XElement, XElement>();
        foreach (var (from, to) in shift.Deleted)
        {
            foreach (var (key, cell) in Line(to + 1, isColumn))
            {
                if (Cells.GetValueOrDefault(isColumn ? (key, from - 1) : (from - 1, key)) is { } before && HasSamePattern(before, cell))
                {
                    filled[cell] = before;
                }
            }
        }

        _book.Shift(this, shift);
        foreach (var (cell, before) in filled)
        {
            var formula = cell.Element(F)!;
            var text = before.Element(F)!.Value;
            if (formula.Value.Contains(Formulas.Lost, StringComparison.Ordinal) && !text.Contains(Formulas.Lost, StringComparison.Ordinal))
            {
                formula.Value = isColumn ? Formulas.Translate(text, 0, 1) : Formulas.Translate(text, 1);
            }
        }
    }

    /// <summary>Die Zellen einer Zeile oder Spalte mit ihrer Nummer in der anderen Richtung.</summary>
    private IEnumerable<(int Key, XElement Cell)> Line(int number, bool isColumn)
    {
        if (!isColumn)
        {
            return Rows.TryGetValue(number, out var row) ? [.. row.Elements(C).Select(cell => (CellRef.Split(cell.Get("r")!).Column, cell))] : [];
        }

        return [.. from row in _rowNumbers where Cells.ContainsKey((row, number)) select (row, Cells[(row, number)])];
    }

    private static string? PatternOf(XElement? cell)
    {
        if (cell?.Element(F) is not { } formula || formula.Get("t") is not null || formula.Value.Length == 0)
        {
            return null;
        }

        var (row, column) = CellRef.Split(cell.Get("r")!);
        return Formulas.Pattern(formula.Value, row, column);
    }

    private static bool HasSamePattern(XElement? one, XElement? other) => PatternOf(one) is { } pattern && pattern == PatternOf(other);

    // Einfügen

    /// <summary>Fügt leere Zeilen oder Spalten ein, die aussehen wie die davor.</summary>
    public void InsertEmpty(bool isColumn, int after, int count) => Insert(isColumn, after, [.. Enumerable.Range(0, count).Select(_ => new Dictionary<string, object?>())]);

    private void Insert(bool isColumn, int after, List<Dictionary<string, object?>> lines)
    {
        if (after < 0 || after > LastLine(isColumn) + 1)
        {
            throw new DocumentException(isColumn
                ? $"{Name}: after_column is beyond the used columns. The last one is {CellRef.ColumnName(LastLine(isColumn))}."
                : $"{Name}: after_row {after} is beyond the used rows. The last one is {LastLine(isColumn)}. Append with `rows` and `start` instead.");
        }

        if (lines.Count is 0 or > MaxInserted)
        {
            throw new DocumentException($"{Name}: pass between 1 and {MaxInserted} new {(isColumn ? "columns" : "rows")}, each with its cell values.");
        }

        // Die erste Zeile unter einer Kopfzeile sieht aus wie die Daten darunter, jede andere wie die Zeile davor.
        var isFirst = after > 0 && IsHeader(after, isColumn);
        var sample = after == 0 ? 0 : isFirst ? after + 1 : after;
        var looks = Line(sample, isColumn).ToList();
        var filled = looks.Where(entry => IsFilled(entry.Key, sample, isColumn)).Select(entry => entry.Key).ToHashSet();
        var next = isFirst
            ? []
            : looks.Where(entry => HasSamePattern(entry.Cell, Cells.GetValueOrDefault(isColumn ? (entry.Key, after + 1) : (after + 1, entry.Key))))
                .Select(entry => (entry.Key, entry.Cell, Next: Cells[isColumn ? (entry.Key, after + 1) : (after + 1, entry.Key)])).ToList();
        var merges = isColumn ? [] : (Root.Element(Ns.S + "mergeCells")?.Elements().Select(node => CellRef.Bounds(node.Get("ref") ?? "")) ?? [])
            .Where(area => area.Top == sample && area.Bottom == sample).ToList();
        _book.Shift(this, LineShift.Insert(Name, isColumn, after, lines.Count, isFirst: isFirst));
        var place = isFirst ? sample + lines.Count : sample;
        var values = lines.Select(line => line.ToDictionary(entry => Key(entry.Key, isColumn), entry => entry.Value)).ToList();
        for (var index = 0; index < lines.Count; index++)
        {
            var number = after + 1 + index;
            if (!isColumn && Rows.TryGetValue(place, out var row))
            {
                var added = RowNode(number);
                foreach (var name in new[] { "s", "customFormat", "ht", "customHeight" })
                {
                    added.Set(name, row.Get(name));
                }
            }

            foreach (var (key, cell) in looks)
            {
                var added = Cell(isColumn ? key : number, isColumn ? number : key);
                added.Set("s", cell.Get("s"));
                if (values[index].Count > 0 && filled.Contains(key))
                {
                    var formula = cell.Element(F)!.Value;
                    added.Add(new XElement(F, isColumn ? Formulas.Translate(formula, 0, number - place) : Formulas.Translate(formula, number - place)));
                }
            }

            foreach (var area in merges)
            {
                Root.Ensure(Ns.S + "mergeCells", Order).Add(new XElement(
                    Ns.S + "mergeCell", new XAttribute("ref", area with { Top = number, Bottom = number })));
            }
        }

        _merged = null;
        if (merges.Count > 0)
        {
            var list = Root.Element(Ns.S + "mergeCells")!;
            list.Set("count", list.Elements().Count());
        }

        // Eine laufende Summe in der Zeile dahinter schließt an die letzte neue Zeile an.
        foreach (var (key, cell, follower) in next.Where(entry => filled.Contains(entry.Key) && values.TrueForAll(line => line.Count > 0 && !line.ContainsKey(entry.Key))))
        {
            var formula = cell.Element(F)!.Value;
            follower.Element(F)!.Value = isColumn ? Formulas.Translate(formula, 0, lines.Count + 1) : Formulas.Translate(formula, lines.Count + 1);
        }

        for (var index = 0; index < lines.Count; index++)
        {
            foreach (var (key, value) in values[index])
            {
                Set(isColumn ? key : after + 1 + index, isColumn ? after + 1 + index : key, value);
            }
        }
    }

    private int Key(string text, bool isColumn)
    {
        // Manche Modelle schreiben die ganze Adresse, also B13 statt B oder 13.
        var part = isColumn ? text.Trim().TrimStart('$').TrimStart([.. Letters]).TrimStart('$') : text.Trim().TrimStart('$').TrimEnd([.. Digits]).TrimEnd('$');
        var number = isColumn ? int.TryParse(part, CultureInfo.InvariantCulture, out var row) && row <= CellRef.MaxRow ? row : 0 : CellRef.ColumnNumber(part);
        return number > 0
            ? number
            : throw new DocumentException(isColumn
                ? $"{Name}: '{text}' in insert_columns is not a row number. Example: {{'1': 'Discount', '2': 0.1}}."
                : $"{Name}: '{text}' in insert_rows is not a column letter. Example: {{'A': 'Item 4', 'C': 3}}.");
    }

    private const string Digits = "0123456789";
    private const string Letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";

    /// <summary>Ob in einer Zeile oder Spalte nur Überschriften stehen und dahinter Zahlen oder Formeln kommen.</summary>
    private bool IsHeader(int number, bool isColumn)
    {
        if (!isColumn && Tables().Any(table => table.Int("headerRowCount", 1) > 0 && CellRef.Bounds(table.Get("ref") ?? "A1").Top == number))
        {
            return true;
        }

        static bool IsText(XElement cell) => cell.Element(F) is null && cell.Get("t") is "s" or "inlineStr" or "str";
        var own = Line(number, isColumn).Select(entry => entry.Cell).Where(cell => cell.HasElements).ToList();
        return own.Count > 0 && own.TrueForAll(IsText) && Line(number + 1, isColumn).Any(entry => entry.Cell.HasElements && !IsText(entry.Cell));
    }

    /// <summary>
    /// Ob die Formel zu einer ausgefüllten Reihe gehört und in neuen Zeilen weitergeht. Eine Summe unter einer Liste tut
    /// das nicht.
    /// </summary>
    private bool IsFilled(int key, int number, bool isColumn)
    {
        XElement? At(int line) => Cells.GetValueOrDefault(isColumn ? (key, line) : (line, key));
        if (PatternOf(At(number)) is not { } pattern)
        {
            return false;
        }

        var steps = (isColumn ? ColumnStep() : RowStep()).Matches(pattern);
        return HasSamePattern(At(number), At(number - 1)) || HasSamePattern(At(number), At(number + 1))
            || (steps.Count > 0 && steps.All(step => step.Groups[1].Value == "0"));
    }

    // Tabellen

    /// <summary>Entfernt eine Excel-Tabelle. Ihre Zellen bleiben.</summary>
    public void RemoveTable(string part)
    {
        var name = _book.Package.Tree(part).Get("displayName") ?? "";
        foreach (var relation in _book.Package.Relations(Part).Where(relation => !relation.IsExternal && relation.Target.Equals(part, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            Root.Element(Ns.S + "tableParts")?.Elements().Where(node => node.Get(Ns.R + "id") == relation.Id).Remove();
            _book.Package.DropRelation(Part, relation.Id);
        }

        if (Root.Element(Ns.S + "tableParts") is { } parts)
        {
            parts.Set("count", parts.Elements().Count());
            if (!parts.HasElements)
            {
                parts.Remove();
            }
        }

        _book.Package.RemoveUnused();
        _book.Rewrite(formula => Formulas.MapColumns(formula.Text, name, null));
    }

    /// <summary>
    /// Bringt die Spaltennamen der Tabellen auf den Stand ihrer Kopfzeilen. Weichen sie ab, hält Excel die Datei für
    /// beschädigt.
    /// </summary>
    public void SyncHeaders()
    {
        foreach (var table in Tables().Where(table => table.Int("headerRowCount", 1) > 0 && table.Get("ref") is { Length: > 0 }))
        {
            var area = CellRef.Bounds(table.Get("ref")!);
            var columns = table.Element(Ns.S + "tableColumns")?.Elements(Ns.S + "tableColumn").ToList() ?? [];
            var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (node, index) in columns.Select((node, index) => (node, index)))
            {
                var old = LineEditor.TableColumnName(node);
                var text = HeaderText(area.Top, area.Left + index);
                var name = text.Length > 0 ? text : old;
                for (var number = 2; !names.Add(name); number++)
                {
                    name = $"{(text.Length > 0 ? text : old)}{number}";
                }

                if (name != text)
                {
                    Set(area.Top, area.Left + index, "'" + name);
                }

                if (name != old)
                {
                    node.Set("name", name.Replace("\n", "_x000a_", StringComparison.Ordinal));
                    renamed.TryAdd(old, name);
                }
            }

            if (renamed.Count > 0)
            {
                _book.Rewrite(formula => Formulas.MapColumns(formula.Text, table.Get("displayName") ?? "", column => renamed.GetValueOrDefault(column, column)));
            }
        }
    }

    /// <summary>Der Inhalt einer Zelle, wie er in der Datei steht: Text, Zahl oder das gespeicherte Ergebnis.</summary>
    public string TextAt(int row, int column)
    {
        var cell = Cells.GetValueOrDefault((row, column));
        return cell?.Get("t") switch
        {
            "s" => _book.SharedString(cell.Element(V)?.Value ?? "")?.Descendants(T).Where(node => node.Parent?.Name.LocalName != "rPh").TextOf() ?? "",
            "inlineStr" => cell.Descendants(T).TextOf(),
            _ => cell?.Element(V)?.Value ?? "",
        };
    }

    /// <summary>Der Text einer Kopfzelle. Zahlen und Formeln werden dabei zu Text, wie es Excel in Tabellen verlangt.</summary>
    private string HeaderText(int row, int column)
    {
        var text = TextAt(row, column);
        if (text.Length > 0 && Cells.GetValueOrDefault((row, column)) is { } cell && cell.Get("t") is not ("s" or "inlineStr") && cell.Element(F) is null)
        {
            Set(row, column, "'" + text);
        }

        return text.ReplaceLineEndings("\n");
    }

    [GeneratedRegex(@"R\[(-?\d+)\]")]
    private static partial Regex RowStep();

    [GeneratedRegex(@"C\[(-?\d+)\]")]
    private static partial Regex ColumnStep();

    /// <summary>Verschiebt und entfernt die Zellen. Alles, was auf sie verweist, passt <see cref="LineEditor"/> an.</summary>
    public void MoveLines(LineShift shift)
    {
        // Ganz am Rand stehen manchmal leere, nur formatierte Zellen. Sie fallen weg wie in Excel.
        var max = shift.IsColumn ? CellRef.MaxColumn : CellRef.MaxRow;
        foreach (var ((row, column), cell) in Cells.Where(entry => shift.Move(shift.IsColumn ? entry.Key.Column : entry.Key.Row) > max).ToList())
        {
            if (cell.HasElements)
            {
                throw new DocumentException($"{Name}: {CellRef.Address(row, column)} would move beyond the end of an Excel sheet.");
            }

            cell.Remove();
        }

        foreach (var (number, row) in Rows.ToList())
        {
            var line = shift.IsColumn ? number : shift.Move(number);
            if (line is null || line > CellRef.MaxRow)
            {
                row.Remove();
                continue;
            }

            row.Set("r", line);
            row.Set("spans", null);
            foreach (var cell in row.Elements(C).ToList())
            {
                var column = CellRef.Split(cell.Get("r")!).Column;
                if ((shift.IsColumn ? shift.Move(column) : column) is { } moved)
                {
                    cell.Set("r", CellRef.Address(line.Value, moved));
                }
                else
                {
                    cell.Remove();
                }
            }
        }

        if (shift.IsColumn && Root.Element(Ns.S + "cols") is { } columns)
        {
            foreach (var node in columns.Elements().ToList())
            {
                if (shift.Range(node.Int("min"), node.Int("max"), Growth.Always) is var (first, last))
                {
                    node.Set("min", first);
                    node.Set("max", last);
                }
                else
                {
                    node.Remove();
                }
            }

            if (!columns.HasElements)
            {
                columns.Remove();
            }
        }

        Index();
    }
}

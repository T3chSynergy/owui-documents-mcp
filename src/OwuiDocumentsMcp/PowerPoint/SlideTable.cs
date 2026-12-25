using System.Globalization;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Ändert Zellen, Zeilen und Spalten einer vorhandenen Tabelle auf einer Folie.</summary>
internal sealed partial class SlideTable
{
    /// <summary>Trennt Absätze und Zeilen einer Zelle, so wie read_pptx sie zeigt.</summary>
    private const string Break = " / ";

    private static readonly XNamespace A = Ns.A;

    /// <summary>Verbundene Zellen. Zeilen und Spalten sind über ihre Elemente gemerkt, damit sie Änderungen überstehen.</summary>
    private sealed record Region(XElement Origin, List<XElement> Rows, List<XElement> Columns);

    private readonly XElement _table;
    private readonly DrawingText _writer;
    private readonly string _place;
    private readonly List<Region> _regions = [];

    /// <summary>Was dieser Aufruf in Zellen schreibt.</summary>
    private readonly List<(XElement Cell, string Place)> _written = [];

    public SlideTable(XElement table, DrawingText writer, string place)
    {
        (_table, _writer, _place) = (table, writer, place);
        var (rows, columns) = (Rows, Columns);
        foreach (var (y, row) in rows.Index())
        {
            foreach (var (x, cell) in Cells(row).Index().Where(cell => cell.Index < columns.Count && !IsCovered(cell.Item)))
            {
                var (height, width) = (Math.Max(cell.Int("rowSpan", 1), 1), Math.Max(cell.Int("gridSpan", 1), 1));
                if (height > 1 || width > 1)
                {
                    _regions.Add(new Region(cell, [.. rows.Skip(y).Take(height)], [.. columns.Skip(x).Take(width)]));
                }
            }
        }
    }

    private List<XElement> Rows => [.. _table.Elements(A + "tr")];

    private List<XElement> Columns => [.. _table.Element(A + "tblGrid")?.Elements(A + "gridCol") ?? []];

    /// <summary>Höhe aller Zeilen zusammen.</summary>
    public long Height => Rows.Sum(row => row.Long("h"));

    private static List<XElement> Cells(XElement row) => [.. row.Elements(A + "tc")];

    private static bool IsCovered(XElement cell) => cell.Flag("hMerge") || cell.Flag("vMerge");

    /// <summary>Alle Nummern in den Angaben meinen die Tabelle, wie das Modell sie gelesen hat.</summary>
    public void Change(SlideTableInput change)
    {
        var (rows, columns) = (Rows, Columns);
        foreach (var (address, text) in change.Cells ?? [])
        {
            var cell = Find(rows, address);
            Write(cell, text);
            if (!string.IsNullOrWhiteSpace(text))
            {
                _written.Add((cell, $"cells: '{address}'"));
            }
        }

        if (change.AddRows is { Count: > 0 } added)
        {
            AddRows(rows, added, Position(change.AfterRow, rows.Count, "after_row"));
        }

        if (change.AddColumns is { Count: > 0 } more)
        {
            // Kleine Modelle schreiben eine neue Spalte gern Zeile für Zeile: [["Q4"], ["43"], ["54"]].
            if (more.Count > 1 && more.Count == Rows.Count && more.TrueForAll(values => values.Count == 1))
            {
                throw new DocumentException(
                    $"{_place}.add_columns has {more.Count} columns with one value each, and the table has {more.Count} rows. This looks like one column written row by row. "
                    + "Write one list per new column, with a value for every row: [[\"heading\", \"row 2\", \"row 3\"]]. If you do mean columns that only have a heading, give them \"\" for the other rows.");
            }

            AddColumns(rows, columns, more, Position(change.AfterColumn, columns.Count, "after_column"));
        }

        Remove(change.DeleteRows, rows, "delete_rows", "rows", change.AddRows is { Count: > 0 }, row => row.Remove());
        Remove(change.DeleteColumns, columns, "delete_columns", "columns", change.AddColumns is { Count: > 0 }, column =>
        {
            var index = Columns.IndexOf(column);
            Rows.ForEach(row => Cells(row).ElementAtOrDefault(index)?.Remove());
            column.Remove();
        });
        Merge();
        ExpectKept(rows, columns);
        KeepWidth(columns.Sum(column => column.Long("w")));
    }

    /// <summary>Lehnt Inhalte ab, die mit den gelöschten Zeilen und Spalten gleich wieder verschwänden.</summary>
    private void ExpectKept(List<XElement> rows, List<XElement> columns)
    {
        var (keptRows, keptColumns) = (Rows, Columns);
        foreach (var (cell, place) in _written.Where(entry => entry.Cell.Parent?.Parent != _table))
        {
            // Der Text einer verbundenen Zelle rückt in ihren Rest.
            if (_regions.Exists(region => region.Origin == cell && region.Rows.Exists(keptRows.Contains) && region.Columns.Exists(keptColumns.Contains)))
            {
                continue;
            }

            var row = rows.IndexOf(cell.Parent ?? cell);
            throw Selection.Deleted($"{_place}.{place}", row >= 0 ? $"row {row + 1}" : $"column {Selection.Show(columns.Index().Where(column => !keptColumns.Contains(column.Item)).Select(column => column.Index + 1))}");
        }
    }

    private int Position(int? after, int count, string name) =>
        after is null ? count : after >= 0 && after <= count ? after.Value : throw new DocumentException($"{_place}.{name} must be between 0 and {count}.");

    private void Remove(string? wanted, List<XElement> all, string name, string kind, bool addsMore, Action<XElement> delete)
    {
        if (string.IsNullOrWhiteSpace(wanted))
        {
            return;
        }

        var numbers = Selection.Parse(wanted, all.Count, $"{_place}.{name}", kind);
        if (numbers.Count == all.Count && !addsMore)
        {
            throw new DocumentException($"{_place}.{name} takes all {kind}. Use delete to remove the table.");
        }

        numbers.ForEach(number => delete(all[number - 1]));
    }

    private XElement Find(List<XElement> rows, string address)
    {
        var match = Address().Match(address.Trim());
        var number = match.Success ? int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture) : 0;
        var column = match.Groups[1].Value.ToUpperInvariant().Aggregate(0, (sum, letter) => (sum * 26) + letter - 'A' + 1) - 1;
        if (number < 1 || number > rows.Count || Cells(rows[number - 1]).ElementAtOrDefault(column) is not { } cell)
        {
            throw new DocumentException($"{_place}.cells: '{address}' is not a cell of this table. Use column letter and row number such as B3. The table has {rows.Count} rows and {Columns.Count} columns.");
        }

        return IsCovered(cell) ? throw new DocumentException($"{_place}.cells: '{address}' is part of a merged cell. Use its top left cell.") : cell;
    }

    private void Write(XElement cell, string text)
    {
        if (cell.Element(A + "txBody") is not { } body)
        {
            body = new XElement(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p"));
            cell.AddFirst(body);
        }

        var paragraphs = body.Elements(A + "p").ToList();
        var lines = Xml.Clean(text).Trim().Split('\n', StringSplitOptions.TrimEntries).SelectMany(line => paragraphs.Count > 1 ? line.Split(Break) : [line]).ToList();
        _writer.Write(paragraphs, lines);
    }

    // Zeilen und Spalten

    private void AddRows(List<XElement> rows, List<List<object?>> added, int after)
    {
        // Eine Zeile nach den Überschriften soll aussehen wie die Zeilen darunter.
        var model = after <= 1 && rows.Count > 1 ? rows[1] : rows[Math.Max(after, 1) - 1];
        var last = after == 0 ? null : rows[after - 1];
        var open = Columns.Count(column => IsOpen(model, column));
        foreach (var (index, values) in added.Index())
        {
            var row = new XElement(model);
            Renew(row);
            foreach (var region in _regions.ToList())
            {
                // Mitten in einer verbundenen Zelle gehört die neue Zeile dazu.
                var place = last is null ? -1 : region.Rows.IndexOf(last);
                if (place >= 0 && place < region.Rows.Count - 1)
                {
                    region.Rows.Insert(place + 1, row);
                }
                else if (region.Rows.Count == 1 && region.Rows[0] == model && values.Count <= open)
                {
                    _regions.Add(new Region(Cells(row)[Columns.IndexOf(region.Columns[0])], [row], [.. region.Columns]));
                }
            }

            Fill([.. Cells(row).Select((cell, column) => (cell, IsOpen(row, Columns[Math.Min(column, Columns.Count - 1)])))], values, $"add_rows[{index}]", "columns");
            if (last is null)
            {
                rows[0].AddBeforeSelf(row);
            }
            else
            {
                last.AddAfterSelf(row);
            }

            last = row;
        }
    }

    private void AddColumns(List<XElement> rows, List<XElement> columns, List<List<object?>> added, int after)
    {
        // Die erste Spalte sieht oft anders aus als die übrigen.
        var model = after <= 1 && columns.Count > 1 ? 1 : Math.Max(after, 1) - 1;
        var last = after == 0 ? null : columns[after - 1];
        var open = Rows.Count(row => IsOpen(row, columns[model]));
        foreach (var (index, values) in added.Index())
        {
            var column = new XElement(columns[model]);
            Renew(column);
            var place = last is null ? 0 : Columns.IndexOf(last) + 1;
            var cells = new List<XElement>();
            foreach (var row in Rows)
            {
                var all = Cells(row);
                var cell = new XElement(Cells(row)[Columns.IndexOf(columns[model])]);
                cells.Add(cell);
                if (place == 0)
                {
                    all[0].AddBeforeSelf(cell);
                }
                else
                {
                    all[place - 1].AddAfterSelf(cell);
                }
            }

            foreach (var region in _regions.ToList())
            {
                var inner = last is null ? -1 : region.Columns.IndexOf(last);
                if (inner >= 0 && inner < region.Columns.Count - 1)
                {
                    region.Columns.Insert(inner + 1, column);
                }
                else if (region.Columns.Count == 1 && region.Columns[0] == columns[model] && values.Count <= open)
                {
                    _regions.Add(new Region(cells[Rows.IndexOf(region.Rows[0])], [.. region.Rows], [column]));
                }
            }

            if (last is null)
            {
                columns[0].AddBeforeSelf(column);
            }
            else
            {
                last.AddAfterSelf(column);
            }

            // Werte gibt es für die Zeilen, die das Modell kennt, und danach für die neuen.
            var order = rows.Concat(Rows.Except(rows)).ToList();
            Fill([.. order.Select(row => (cells[Rows.IndexOf(row)], IsOpen(row, column)))], values, $"add_columns[{index}]", "rows");
            last = column;
        }
    }

    private bool IsOpen(XElement row, XElement column) =>
        !_regions.Exists(region => region.Rows.Contains(row) && region.Columns.Contains(column) && (region.Rows[0] != row || region.Columns[0] != column));

    /// <summary>
    /// Schreibt die Werte in die neuen Zellen. Teile verbundener Zellen nehmen keinen Wert auf. Das Modell lässt sie weg
    /// oder gibt sie leer oder mit dem Zeichen an, mit dem read_pptx sie zeigt.
    /// </summary>
    private void Fill(List<(XElement Cell, bool IsOpen)> cells, List<object?> values, string name, string kind)
    {
        var open = cells.FindAll(cell => cell.IsOpen);
        if (values.Count > cells.Count)
        {
            throw new DocumentException($"{_place}.{name} has {values.Count} values, but the table has {cells.Count} {kind}.");
        }

        var takers = values.Count > open.Count ? cells : open;
        foreach (var (cell, isOpen) in cells)
        {
            var text = Placeholders.AsText(values.ElementAtOrDefault(takers.FindIndex(taker => taker.Cell == cell)));
            text = text.Trim() == "^" ? "" : text;
            if (!isOpen && takers == cells && !string.IsNullOrWhiteSpace(text))
            {
                throw new DocumentException($"{_place}.{name}: '{text}' would be part of a merged cell. Leave this value empty.");
            }

            cell.Element(A + "txBody")?.Elements(A + "p").Skip(1).Remove();
            Write(cell, isOpen ? text : "");
            if (isOpen && !string.IsNullOrWhiteSpace(text))
            {
                _written.Add((cell, $"{name}: '{text}'"));
            }
        }
    }

    /// <summary>PowerPoint kennt Zeilen und Spalten an einer Nummer, die nur einmal vorkommen darf.</summary>
    private static void Renew(XElement node)
    {
        foreach (var id in node.Element(A + "extLst")?.Descendants().Where(id => id.Name.LocalName is "rowId" or "colId") ?? [])
        {
            id.Set("val", (uint)RandomNumberGenerator.GetInt32(1, int.MaxValue));
        }
    }

    /// <summary>Trägt die verbundenen Zellen neu ein, soweit ihre Zeilen und Spalten noch da sind.</summary>
    private void Merge()
    {
        var (rows, columns) = (Rows, Columns);
        foreach (var cell in rows.SelectMany(Cells))
        {
            new[] { "rowSpan", "gridSpan", "hMerge", "vMerge" }.ToList().ForEach(name => cell.Set(name, null));
        }

        foreach (var region in _regions)
        {
            var (height, width) = (region.Rows.FindAll(rows.Contains), region.Columns.FindAll(columns.Contains));
            if (height.Count == 0 || width.Count == 0)
            {
                continue;
            }

            var first = Cells(height[0])[columns.IndexOf(width[0])];
            if (first != region.Origin)
            {
                // Die Zelle mit dem Text ist gelöscht. Ihr Inhalt rückt in die nächste.
                first.ReplaceNodes(region.Origin.Elements());
            }

            foreach (var (y, row) in height.Index())
            {
                foreach (var (x, column) in width.Index())
                {
                    var cell = Cells(row)[columns.IndexOf(column)];
                    cell.Set("rowSpan", y == 0 && height.Count > 1 ? height.Count : null);
                    cell.Set("gridSpan", x == 0 && width.Count > 1 ? width.Count : null);
                    cell.Set("hMerge", x > 0 ? 1 : null);
                    cell.Set("vMerge", y > 0 ? 1 : null);
                }
            }
        }
    }

    /// <summary>Die Tabelle behält ihre Breite, auch wenn sie mehr oder weniger Spalten hat.</summary>
    private void KeepWidth(long width)
    {
        var columns = Columns;
        var now = columns.Sum(column => column.Long("w"));
        if (now > 0 && width > 0 && now != width)
        {
            columns.ForEach(column => column.Set("w", (long)(column.Long("w") * (double)width / now)));
        }
    }

    [GeneratedRegex(@"^([A-Za-z]{1,2})(\d{1,4})$")]
    private static partial Regex Address();
}

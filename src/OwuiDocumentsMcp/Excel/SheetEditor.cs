using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Ändert ein Tabellenblatt direkt in seinem XML.</summary>
internal sealed partial class SheetEditor
{
    private static readonly string[] Order =
    [
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
        "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
        "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
        "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
        "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
        "webPublishItems", "tableParts", "extLst",
    ];

    private static readonly XName Row = Ns.S + "row";
    private static readonly XName C = Ns.S + "c";
    private static readonly XName V = Ns.S + "v";
    private static readonly XName F = Ns.S + "f";
    private static readonly XName T = Ns.S + "t";

    private readonly WorkbookEditor _book;
    private readonly bool _isNew;
    private readonly XElement _data;
    private readonly SortedSet<int> _rowNumbers = [];
    private List<Area>? _merged;

    public SheetEditor(WorkbookEditor book, string name, string part, bool isNew = false)
    {
        (_book, Name, Part, _isNew) = (book, name, part, isNew);
        Root = book.Package.Tree(part);
        _data = Root.Ensure(Ns.S + "sheetData", Order);
        Index();
        ExpandSharedFormulas();
    }

    public string Name { get; }

    public string Part { get; }

    public XElement Root { get; }

    public Dictionary<int, XElement> Rows { get; } = [];

    public Dictionary<(int Row, int Column), XElement> Cells { get; } = [];

    /// <summary>Baut die Verzeichnisse der Zeilen und Zellen neu auf, auch nachdem Zeilen verschoben wurden.</summary>
    public void Index()
    {
        Rows.Clear();
        Cells.Clear();
        _rowNumbers.Clear();
        _merged = null;
        var number = 0;
        foreach (var row in _data.Elements(Row))
        {
            number = row.Int("r", number + 1);
            row.Set("r", number);
            var column = 0;
            foreach (var cell in row.Elements(C))
            {
                column = cell.Get("r") is { } address ? CellRef.Split(address).Column : column + 1;
                cell.Set("r", CellRef.Address(number, column));
                Cells[(number, column)] = cell;
            }

            Rows[number] = row;
            _rowNumbers.Add(number);
        }
    }

    /// <summary>Gibt jeder Zelle ihre eigene Formel, damit sich einzelne ändern lassen, ohne die Nachbarn zu stören.</summary>
    private void ExpandSharedFormulas()
    {
        var masters = new Dictionary<string, (int Row, int Column, string Formula)>();
        foreach (var ((row, column), cell) in Cells)
        {
            if (cell.Element(F) is not { } node || node.Get("t") != "shared")
            {
                continue;
            }

            var id = node.Get("si") ?? "";
            if (node.Value.Length > 0)
            {
                masters[id] = (row, column, node.Value);
            }
            else if (masters.TryGetValue(id, out var master))
            {
                node.Value = Formulas.Translate(master.Formula, row - master.Row, column - master.Column);
            }

            node.Set("t", null);
            node.Set("si", null);
            node.Set("ref", null);
        }
    }

    // Zellen

    private XElement RowNode(int number)
    {
        if (Rows.TryGetValue(number, out var row))
        {
            return row;
        }

        row = new XElement(Row, new XAttribute("r", number));
        if (_rowNumbers.Count > 0 && number < _rowNumbers.Max)
        {
            Rows[_rowNumbers.GetViewBetween(number, int.MaxValue).Min].AddBeforeSelf(row);
        }
        else
        {
            _data.Add(row);
        }

        _rowNumbers.Add(number);
        return Rows[number] = row;
    }

    public XElement Cell(int row, int column)
    {
        if (Cells.TryGetValue((row, column), out var cell))
        {
            return cell;
        }

        var parent = RowNode(row);
        cell = new XElement(C, new XAttribute("r", CellRef.Address(row, column)));
        if (InheritedStyle(parent, column) is var style and > 0)
        {
            cell.Set("s", style);
        }

        // Meist wird von links nach rechts geschrieben, deshalb beginnt die Suche hinten.
        XElement? next = null;
        for (var node = parent.LastNode; node is not null; node = node.PreviousNode)
        {
            if (node is XElement other && other.Name == C)
            {
                if (CellRef.Split(other.Get("r")!).Column < column)
                {
                    break;
                }

                next = other;
            }
            else if (node is XElement extension)
            {
                next = extension;
            }
        }

        if (next is null)
        {
            parent.Add(cell);
        }
        else
        {
            next.AddBeforeSelf(cell);
        }

        parent.Set("spans", null);
        return Cells[(row, column)] = cell;
    }

    private int InheritedStyle(XElement row, int column) =>
        row.Flag("customFormat")
            ? row.Int("s")
            : Root.Element(Ns.S + "cols")?.Elements().FirstOrDefault(node => node.Int("min") <= column && column <= node.Int("max")).Int("style") ?? 0;

    /// <summary>
    /// Der Text einer Zelle als änderbare Knoten, falls er Platzhalter enthält. Text aus der gemeinsamen Tabelle
    /// wird dafür in die Zelle kopiert.
    /// </summary>
    public List<XElement> TextNodes(XElement cell)
    {
        if (cell.Get("t") == "s")
        {
            if (cell.Element(V) is not { } value || _book.SharedString(value.Value) is not { } entry
                || !entry.Descendants(T).TextOf().Contains("{{", StringComparison.Ordinal))
            {
                return [];
            }

            value.Remove();
            cell.Add(new XElement(Ns.S + "is", entry.Elements().Where(node => node.Name.LocalName is "t" or "r")));
            cell.Set("t", "inlineStr");
        }

        return cell.Get("t") == "inlineStr" ? [.. cell.Descendants(T)] : [];
    }

    public void Set(int row, int column, object? value, int style = 0)
    {
        var where = $"{Name}!{CellRef.Address(row, column)}";
        _merged ??= [.. Root.Element(Ns.S + "mergeCells")?.Elements().Select(node => CellRef.Bounds(node.Get("ref") ?? "")) ?? []];
        foreach (var area in _merged)
        {
            if (area.Contains(row, column) && (area.Top, area.Left) != (row, column))
            {
                if (value is null)
                {
                    return;
                }

                throw new DocumentException(
                    $"{where} is covered by the merged cell {area}. Write to {CellRef.Address(area.Top, area.Left)}.");
            }
        }

        var cell = Cell(row, column);
        if (style > 0 && cell.Int("s") == 0)
        {
            cell.Set("s", style);
        }

        cell.RemoveNodes();
        foreach (var name in new[] { "t", "cm", "vm" })
        {
            cell.Set(name, null);
        }

        switch (value)
        {
            case null:
                break;
            case bool flag:
                cell.Set("t", "b");
                cell.Add(new XElement(V, flag ? 1 : 0));
                break;
            case long number:
                cell.Add(new XElement(V, number.ToString(CultureInfo.InvariantCulture)));
                break;
            case double number when !double.IsFinite(number):
                throw new DocumentException($"{where}: this is not a number that Excel can store.");
            case double number:
                cell.Add(new XElement(V, number.ToString("R", CultureInfo.InvariantCulture)));
                break;
            case string { Length: > 1 } formula when formula[0] == '=':
                var (stored, warning) = Formulas.Prepare(formula, where, _book.DefinedNames);
                if (warning is not null)
                {
                    _book.Warnings.Add(warning);
                }

                cell.Add(new XElement(F, stored));
                break;
            case string text when NumberFormats.ParseDate(text, _book.Date1904) is var (moment, hasTime):
                cell.Add(new XElement(V, moment.ToString("R", CultureInfo.InvariantCulture)));
                if (!NumberFormats.IsDate(_book.Styles.NumberFormat(cell.Int("s"))))
                {
                    cell.Set("s", _book.Styles.DeriveDate(cell.Int("s"), hasTime));
                }

                break;
            default:
                SetText(cell, value as string ?? Placeholders.AsText(value), where);
                break;
        }
    }

    private static void SetText(XElement cell, string text, string where)
    {
        // Ein führender Apostroph kennzeichnet in Excel Text, der keine Formel sein soll.
        text = Xml.Clean(text.StartsWith('\'') ? text[1..] : text);
        if (text.Length > 32_767)
        {
            throw new DocumentException($"{where}: a cell holds at most 32,767 characters.");
        }

        var node = new XElement(T, text);
        node.PreserveSpace();
        cell.Set("t", "inlineStr");
        cell.Add(new XElement(Ns.S + "is", node));
    }

    private void Restyle(int row, int column, string? numberFormat, string? look)
    {
        var cell = Cell(row, column);
        cell.Set("s", _book.Styles.Derive(cell.Int("s"), numberFormat, look));
    }

    // Eingaben des Modells anwenden

    public void Apply(SheetInput input)
    {
        Area? block = null;
        if (input.Rows is { Count: > 0 } rows && rows.Max(row => row.Count) is var columns and > 0)
        {
            var (top, left) = CellRef.Split(input.Start);
            block = new Area(top, left, top + rows.Count - 1, left + columns - 1);
            if (block.Value.Bottom > CellRef.MaxRow || block.Value.Right > CellRef.MaxColumn)
            {
                throw new DocumentException($"{Name}: the rows reach beyond the end of an Excel sheet.");
            }

            WriteBlock(block.Value, rows);
            if (!_isNew && !input.AsTable)
            {
                GrowTables(block.Value);
            }
        }

        foreach (var (address, value) in input.Cells ?? [])
        {
            var (row, column) = CellRef.Split(address);
            Set(row, column, value);
        }

        if (block is { } written && _isNew && input.Header)
        {
            for (var column = written.Left; column <= written.Right; column++)
            {
                Restyle(written.Top, column, null, "header");
            }

            Freeze(written.Top);
        }

        foreach (var (area, code) in input.NumberFormats ?? [])
        {
            var header = block is { } known && (input.Header || input.AsTable) ? known.Top : 0;
            foreach (var (row, column) in CellsIn(area, header))
            {
                Restyle(row, column, code, null);
            }
        }

        foreach (var (text, look) in input.Styles ?? [])
        {
            var area = CellRef.Bounds(CellRef.WithoutSheet(text));
            if (area.Size > 100_000)
            {
                throw new DocumentException($"{Name}!{text} is too large for a style.");
            }

            foreach (var (row, column) in Positions(area))
            {
                Restyle(row, column, null, look);
            }
        }

        if (input.AsTable)
        {
            if (block is not { } table || table.Bottom == table.Top)
            {
                throw new DocumentException($"{Name}: as_table needs `rows` with a header and at least one data row.");
            }

            AddTable(table, input.Rows![0]);
        }

        if (_isNew)
        {
            FitColumns();
        }

        foreach (var (name, width) in input.ColumnWidths ?? [])
        {
            var ends = name.Trim().Split(':');
            var (first, last) = (CellRef.ColumnNumber(ends[0]), CellRef.ColumnNumber(ends[^1]));
            if (first == 0 || last < first)
            {
                throw new DocumentException($"{Name}: '{name}' in column_widths is not a column such as A.");
            }

            for (var column = first; column <= last; column++)
            {
                SetWidth(column, Math.Clamp(width, 1, 255));
            }
        }

        var index = 0;
        foreach (var chart in input.Charts ?? [])
        {
            AddChart(chart, index++);
        }
    }

    private void WriteBlock(Area block, List<List<object?>> rows)
    {
        // In einer vorbereiteten Tabelle gibt die erste Zeile das Aussehen für alle Zeilen darunter vor.
        var looks = new int[block.Right - block.Left + 1];
        for (var column = block.Left; column <= block.Right; column++)
        {
            looks[column - block.Left] = Cells.TryGetValue((block.Top, column), out var cell) ? cell.Int("s") : 0;
        }

        for (var row = 0; row < rows.Count; row++)
        {
            for (var column = 0; column < rows[row].Count; column++)
            {
                if (rows[row][column] is { } value)
                {
                    Set(block.Top + row, block.Left + column, value, looks[column]);
                }
            }
        }
    }

    private static IEnumerable<(int Row, int Column)> Positions(Area area)
    {
        for (var row = area.Top; row <= area.Bottom; row++)
        {
            for (var column = area.Left; column <= area.Right; column++)
            {
                yield return (row, column);
            }
        }
    }

    /// <summary>Zellen eines Bereichs. Bei ganzen Spalten wie "C" alle vorhandenen unter der Kopfzeile.</summary>
    private List<(int Row, int Column)> CellsIn(string text, int header)
    {
        var letters = CellRef.WithoutSheet(text).Replace("$", "", StringComparison.Ordinal).Trim();
        var ends = letters.Split(':');
        if (ends.Length <= 2 && ends.All(end => end.Length > 0 && end.All(char.IsAsciiLetter)))
        {
            var (first, last) = (CellRef.ColumnNumber(ends[0]), CellRef.ColumnNumber(ends[^1]));
            return [.. Cells.Keys.Where(key => key.Column >= first && key.Column <= last && key.Row > header).Order()];
        }

        var area = CellRef.Bounds(letters);
        return area.Size <= 200_000
            ? [.. Positions(area)]
            : throw new DocumentException($"{Name}!{text} is too large. Address the whole column, for example 'C'.");
    }

    private void Freeze(int row)
    {
        var views = Root.Ensure(Ns.S + "sheetViews", Order);
        var view = views.Elements().FirstOrDefault();
        if (view is null)
        {
            views.Add(view = new XElement(Ns.S + "sheetView", new XAttribute("workbookViewId", 0)));
        }

        var cell = $"A{row + 1}";
        view.RemoveNodes();
        view.Add(
            new XElement(
                Ns.S + "pane",
                new XAttribute("ySplit", row),
                new XAttribute("topLeftCell", cell),
                new XAttribute("activePane", "bottomLeft"),
                new XAttribute("state", "frozen")),
            new XElement(
                Ns.S + "selection",
                new XAttribute("pane", "bottomLeft"),
                new XAttribute("activeCell", cell),
                new XAttribute("sqref", cell)));
    }

    private void SetWidth(int column, double width)
    {
        var cols = Root.Ensure(Ns.S + "cols", Order);
        var node = cols.Elements().FirstOrDefault(known => known.Int("min") <= column && column <= known.Int("max"));
        if (node is null)
        {
            node = new XElement(Ns.S + "col");
            var next = cols.Elements().FirstOrDefault(known => known.Int("min") > column);
            if (next is null)
            {
                cols.Add(node);
            }
            else
            {
                next.AddBeforeSelf(node);
            }
        }
        else
        {
            // Die Angabe gilt oft für mehrere Spalten. Die Nachbarn behalten ihre Breite.
            var (low, high) = (node.Int("min"), node.Int("max"));
            if (low < column)
            {
                var before = new XElement(node);
                before.Set("max", column - 1);
                node.AddBeforeSelf(before);
            }

            if (high > column)
            {
                var after = new XElement(node);
                after.Set("min", column + 1);
                node.AddAfterSelf(after);
            }
        }

        node.Set("min", column);
        node.Set("max", column);
        node.Set("width", width.ToString("0.##", CultureInfo.InvariantCulture));
        node.Set("customWidth", 1);
    }

    private void FitColumns()
    {
        var widths = new SortedDictionary<int, int>();
        foreach (var ((_, column), cell) in Cells)
        {
            var longest = 11;
            if (cell.Element(F) is null)
            {
                var text = cell.Descendants(T).TextOf() is { Length: > 0 } inline ? inline : cell.Element(V)?.Value ?? "";
                longest = text.Split('\n').Max(line => line.Length);
            }

            widths[column] = Math.Max(widths.GetValueOrDefault(column), longest);
        }

        foreach (var (column, longest) in widths)
        {
            SetWidth(column, Math.Clamp(longest * 1.1 + 3, 10, 60));
        }
    }

    // Tabellen

    public List<XElement> Tables() => [.. _book.Package.Related(Part, "table").Select(_book.Package.Tree)];

    /// <summary>Zeilen direkt unter einer Tabelle werden Teil von ihr, wie beim Tippen in Excel.</summary>
    private void GrowTables(Area block)
    {
        foreach (var table in Tables())
        {
            var area = CellRef.Bounds(table.Get("ref") ?? "");
            if (block.Left > area.Right || block.Right < area.Left || block.Top < area.Top || block.Top > area.Bottom + 1
                || block.Bottom <= area.Bottom)
            {
                continue;
            }

            if (table.Int("totalsRowCount") > 0)
            {
                throw new DocumentException(
                    $"The table {table.Get("displayName")} ends with a total row at line {area.Bottom}. Rows cannot be added "
                    + "behind it. Ask for a template in which a {{list.field}} row repeats.");
            }

            for (var column = area.Left; column <= area.Right; column++)
            {
                var above = Cells.GetValueOrDefault((area.Bottom, column));
                var formula = above?.Element(F)?.Value;
                for (var row = area.Bottom + 1; row <= block.Bottom; row++)
                {
                    var cell = Cell(row, column);
                    if (above?.Get("s") is { } style)
                    {
                        cell.Set("s", style);
                    }

                    if (!string.IsNullOrEmpty(formula) && !cell.HasElements)
                    {
                        cell.Add(new XElement(F, Formulas.Translate(formula, row - area.Bottom)));
                    }
                }
            }

            var grown = (area with { Bottom = block.Bottom }).ToString();
            table.Set("ref", grown);
            table.Element(Ns.S + "autoFilter")?.Set("ref", grown);
        }
    }

    private void AddTable(Area block, List<object?> header)
    {
        var names = header.Select(value => Placeholders.AsText(value).Trim()).ToList();
        if (names.Count != block.Right - block.Left + 1 || names.Any(name => name.Length == 0)
            || names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Count)
        {
            throw new DocumentException($"{Name}: a table needs a unique, non-empty name for every column.");
        }

        foreach (var table in Tables())
        {
            var other = CellRef.Bounds(table.Get("ref") ?? "");
            if (other.Top <= block.Bottom && other.Bottom >= block.Top && other.Left <= block.Right && other.Right >= block.Left)
            {
                throw new DocumentException($"{Name}: the new table overlaps with {table.Get("displayName")}.");
            }
        }

        for (var index = 0; index < names.Count; index++)
        {
            Set(block.Top, block.Left + index, "'" + names[index]);
        }

        var package = _book.Package;
        var existing = package.Names.Where(name => name.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            .Select(package.Tree).ToList();
        var number = existing.Select(table => table.Int("id")).Append(0).Max() + 1;
        var taken = existing.Select(table => table.Get("displayName") ?? "").Concat(_book.DefinedNames).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var basis = NotInNames().Replace(Name, "_").Trim('_');
        var display = $"{(basis.Length == 0 ? "Table" : char.IsAsciiDigit(basis[0]) ? "T_" + basis : basis)}_{number}";
        while (!taken.Add(display))
        {
            display += "_";
        }

        var style = new XElement(
            Ns.S + "tableStyleInfo",
            new XAttribute("name", "TableStyleMedium2"),
            new XAttribute("showFirstColumn", 0),
            new XAttribute("showLastColumn", 0),
            new XAttribute("showRowStripes", 1),
            new XAttribute("showColumnStripes", 0));
        var root = new XElement(
            Ns.S + "table",
            new XAttribute("id", number),
            new XAttribute("name", display),
            new XAttribute("displayName", display),
            new XAttribute("ref", block),
            new XAttribute("totalsRowShown", 0),
            new XElement(Ns.S + "autoFilter", new XAttribute("ref", block)),
            new XElement(
                Ns.S + "tableColumns",
                new XAttribute("count", names.Count),
                names.Select((name, index) => new XElement(
                    Ns.S + "tableColumn", new XAttribute("id", index + 1), new XAttribute("name", name.Replace("\n", "_x000a_", StringComparison.Ordinal))))),
            style);
        var part = package.FreeName("xl/tables/table{0}.xml");
        package.Add(part, root, WorkbookEditor.Spreadsheet + ".table+xml");
        var parts = Root.Ensure(Ns.S + "tableParts", Order);
        Root.Declare("r", Ns.R);
        parts.Add(new XElement(Ns.S + "tablePart", new XAttribute(Ns.R + "id", package.Relate(Part, "table", part))));
        parts.Set("count", parts.Elements().Count());
    }

    // Diagramme

    private void AddChart(SheetChart input, int index)
    {
        if (input.Values.Count == 0)
        {
            throw new DocumentException($"{Name}: a chart needs at least one range in `values`.");
        }

        string Reference(string text, int skip)
        {
            var area = CellRef.Bounds(CellRef.WithoutSheet(text));
            if (area.Left != area.Right && area.Top != area.Bottom)
            {
                throw new DocumentException($"{Name}: the chart range {text} must be one column or one row.");
            }

            area = area.Left == area.Right ? area with { Top = area.Top + skip } : area with { Left = area.Left + skip };
            return area.Top > area.Bottom || area.Left > area.Right
                ? throw new DocumentException($"{Name}: the chart range {text} needs a header cell and at least one value.")
                : $"{CellRef.QuotedSheet(Name)}!{Fixed(area.Top, area.Left)}:{Fixed(area.Bottom, area.Right)}";
        }

        static string Fixed(int row, int column) => string.Create(CultureInfo.InvariantCulture, $"${CellRef.ColumnName(column)}${row}");

        var chart = new ChartBuilder
        {
            Type = input.Type,
            Title = input.Title,
            CategoriesReference = Reference(input.Categories, 0),
            Series =
            [
                .. input.Values.Select(text =>
                {
                    var area = CellRef.Bounds(CellRef.WithoutSheet(text));
                    return new ChartSeries($"{CellRef.QuotedSheet(Name)}!{Fixed(area.Top, area.Left)}", Reference(text, 1));
                }),
            ],
        };

        var package = _book.Package;
        var part = package.FreeName("xl/charts/chart{0}.xml");
        package.Add(part, chart.Build(), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        var drawing = package.Related(Part, "drawing").FirstOrDefault();
        if (drawing is null)
        {
            drawing = package.FreeName("xl/drawings/drawing{0}.xml");
            package.Add(
                drawing,
                new XElement(Ns.Xdr + "wsDr", new XAttribute(XNamespace.Xmlns + "xdr", Ns.Xdr), new XAttribute(XNamespace.Xmlns + "a", Ns.A)),
                "application/vnd.openxmlformats-officedocument.drawing+xml");
            Root.Declare("r", Ns.R);
            Root.Place(new XElement(Ns.S + "drawing", new XAttribute(Ns.R + "id", package.Relate(Part, "drawing", drawing))), Order);
        }

        var (row, column) = input.Position is { } position
            ? CellRef.Split(position)
            : (2 + index * 17, Cells.Keys.Select(key => key.Column).Append(0).Max() + 2);
        var root = package.Tree(drawing);
        var number = root.Descendants(Ns.Xdr + "cNvPr").Select(node => node.Int("id")).Append(1).Max() + 1;
        root.Add(Xml.Parse(string.Create(CultureInfo.InvariantCulture, $"""
            <xdr:oneCellAnchor xmlns:xdr="{Ns.Xdr}" xmlns:a="{Ns.A}" xmlns:r="{Ns.R}" xmlns:c="{Ns.C}"><xdr:from><xdr:col>{column - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="5400000" cy="2900000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{number}" name="Chart {number}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{Ns.C}"><c:chart r:id="{package.Relate(drawing, "chart", part)}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>
            """)));
    }

    // Vorlagenzeilen vervielfachen

    /// <summary>Kopiert eine Zeile in die leeren Zeilen darunter.</summary>
    public void CopyRow(int number, int count)
    {
        var source = Rows[number];
        var merges = Root.Element(Ns.S + "mergeCells");
        var inRow = merges?.Elements().Select(node => CellRef.Bounds(node.Get("ref") ?? ""))
            .Where(area => area.Top == number && area.Bottom == number).ToList() ?? [];
        var last = source;
        for (var offset = 1; offset <= count; offset++)
        {
            var copy = new XElement(source);
            copy.Set("r", number + offset);
            foreach (var cell in copy.Elements(C))
            {
                cell.Set("r", CellRef.Address(number + offset, CellRef.Split(cell.Get("r")!).Column));
                if (cell.Element(F) is { } formula)
                {
                    formula.Value = Formulas.Translate(formula.Value, offset);
                    if (formula.Get("ref") is { } area)
                    {
                        formula.Set("ref", Formulas.Translate(area, offset));
                    }
                }
            }

            last.AddAfterSelf(copy);
            last = copy;
            foreach (var area in inRow)
            {
                merges!.Add(new XElement(
                    Ns.S + "mergeCell", new XAttribute("ref", area with { Top = number + offset, Bottom = number + offset })));
            }
        }

        merges?.Set("count", merges.Elements().Count());
        Index();
    }

    /// <summary>Schiebt die Zeilen unter einer Zeile nach unten, noch ohne Bezüge anzupassen.</summary>
    public void ShiftRows(int row, int count)
    {
        if (_rowNumbers.Count > 0 && _rowNumbers.Max + count > CellRef.MaxRow)
        {
            throw new DocumentException($"{Name}: the rows reach beyond the end of an Excel sheet.");
        }

        foreach (var (number, node) in Rows.Where(entry => entry.Key > row))
        {
            node.Set("r", number + count);
            foreach (var cell in node.Elements(C))
            {
                cell.Set("r", CellRef.Address(number + count, CellRef.Split(cell.Get("r")!).Column));
            }
        }

        Index();
    }

    public void UpdateDimension()
    {
        if (Cells.Count > 0 && Root.Element(Ns.S + "dimension") is { } node)
        {
            node.Set("ref", new Area(
                Cells.Keys.Min(key => key.Row), Cells.Keys.Min(key => key.Column), Cells.Keys.Max(key => key.Row), Cells.Keys.Max(key => key.Column)));
        }
    }

    [GeneratedRegex(@"\W+")]
    private static partial Regex NotInNames();
}

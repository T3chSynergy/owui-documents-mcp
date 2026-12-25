using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Zeigt einem Sprachmodell eine Arbeitsmappe: Aufbau, Werte, Formeln, Formate und alles, was an Zellen hängt.</summary>
internal sealed class WorkbookView(WorkbookContent book)
{
    private const int MaxGroups = 60;
    private const int Listed = 20;

    private readonly CellLooks _looks = new(book.Formats);

    public string Overview()
    {
        var file = book.File;
        var names = file.Package.Names;
        var lines = new List<string>
        {
            $"Excel workbook {file.Name} with {book.Sheets.Count} sheet(s): {string.Join(", ", book.Sheets.Select(s => s.Name))}",
        };
        if (file.HasMacros)
        {
            lines.Add("Contains VBA macros (not shown, and not carried over into new files).");
        }

        if (names.Any(name => name.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase)))
        {
            lines.Add("Contains links to other workbooks. [1]Sheet!A1 in a formula points to one of them.");
        }

        if (names.Any(name => name.StartsWith("xl/pivotTables/", StringComparison.OrdinalIgnoreCase)))
        {
            lines.Add("Contains pivot tables. Their cells hold the last stored result.");
        }

        var defined = book.DefinedNames
            .Where(node => !node.Flag("hidden") && node.Get("name")?.StartsWith("_xlnm.", StringComparison.Ordinal) == false)
            .Select(node => $"{node.Get("name")} = {Formulas.Display(node.Value)}").ToList();
        if (defined.Count > 0)
        {
            lines.Add($"Defined names: {Limited(defined, "names")}");
        }

        var tokens = new Dictionary<string, string>();
        foreach (var sheet in book.Sheets)
        {
            foreach (var (row, cell) in sheet.Cells)
            {
                foreach (var token in cell.Value is string text ? Placeholders.Tokens(text) : [])
                {
                    tokens.TryAdd(token, $"{sheet.Name}!{CellRef.Address(row, cell.Column)}");
                }
            }
        }

        if (tokens.Count > 0)
        {
            lines.Add($"Template placeholders: {string.Join(", ", tokens.Select(t => $"{{{{{t.Key}}}}} in {t.Value}"))}");
        }

        foreach (var sheet in book.Sheets)
        {
            lines.Add("");
            lines.AddRange(SheetOverview(sheet));
        }

        foreach (var (name, kind, part) in book.OtherSheets)
        {
            lines.Add("");
            lines.Add($"## Sheet \"{name}\": {kind switch { "chartsheet" => "a chart without cells", "xlMacrosheet" => "old Excel 4 macros (not shown)", _ => "no cells" }}");
            AddDrawings(lines, part);
        }

        return string.Join('\n', lines);
    }

    public string Read(string? sheetName, string? range, bool showFormats, int limit)
    {
        var sheet = book.Sheet(sheetName);
        if (sheet.Used is not { } used)
        {
            return $"Sheet \"{sheet.Name}\" is empty.";
        }

        var wanted = used;
        if (!string.IsNullOrWhiteSpace(range))
        {
            var asked = Asked(range, used);
            wanted = new Area(asked.Top, asked.Left, Math.Min(asked.Bottom, used.Bottom), Math.Min(asked.Right, used.Right));
            if (wanted.Top > wanted.Bottom || wanted.Left > wanted.Right)
            {
                return $"{range} is empty. Sheet \"{sheet.Name}\" has content in {used}.";
            }
        }

        var (lines, stopped) = Rows(sheet, wanted, showFormats, limit);
        var head = $"Sheet \"{sheet.Name}\", {wanted} (content in {used}). Empty cells are left out.";
        if (stopped is { } row)
        {
            lines.Add($"[Stopped before row {row} because of the length. Continue with range='{wanted with { Top = row }}']");
        }

        return lines.Count > 0 ? $"{head}\n{string.Join('\n', lines)}" : $"{head}\n(no content in this range)";
    }

    private static Area Asked(string range, Area used)
    {
        var letters = CellRef.WithoutSheet(range).Replace("$", "", StringComparison.Ordinal).Trim();
        var ends = letters.Split(':');
        if (ends.Length <= 2 && ends.All(end => end.Length > 0 && end.All(char.IsAsciiLetter)))
        {
            return CellRef.Bounds($"{ends[0]}{used.Top}:{ends[^1]}{used.Bottom}");
        }

        return ends.Length == 2 && ends.All(end => end.Length > 0 && end.All(char.IsAsciiDigit))
            ? CellRef.Bounds($"{CellRef.ColumnName(used.Left)}{ends[0]}:{CellRef.ColumnName(used.Right)}{ends[1]}")
            : CellRef.Bounds(letters);
    }

    private List<string> SheetOverview(WorksheetContent sheet)
    {
        var state = sheet.State == "visible" ? "" : $" ({sheet.State})";
        var lines = new List<string>();
        if (sheet.Used is { } used)
        {
            lines.Add($"## Sheet \"{sheet.Name}\"{state}: content in {used}");
            var first = new Area(used.Top, used.Left, Math.Min(used.Top + 4, used.Bottom), Math.Min(used.Right, used.Left + 25));
            // Ohne die Angabe hält ein Modell die ersten Zeilen leicht für das ganze Blatt.
            var rest = new[] { (Count: used.Bottom - first.Bottom, Name: "rows"), (Count: used.Right - first.Right, Name: "columns") }
                .Where(more => more.Count > 0).Select(more => $"{more.Count} more {more.Name}").ToList();
            lines.Add(rest.Count == 0 ? "All rows:" : $"First rows ({string.Join(" and ", rest)} follow, read_xlsx shows them):");
            lines.AddRange(Rows(sheet, first, showFormats: false, limit: null).Lines);
        }
        else
        {
            lines.Add($"## Sheet \"{sheet.Name}\"{state}: empty");
        }

        AddFormulas(lines, sheet);
        foreach (var part in book.File.Package.Related(sheet.Part, "table"))
        {
            var table = book.File.Package.Tree(part);
            var columns = table.Descendants(Ns.S + "tableColumn").Select(column => column.Get("name"));
            var total = table.Int("totalsRowCount") > 0 ? ", with total row" : "";
            lines.Add($"Table {table.Get("displayName")} in {table.Get("ref")}{total}. Columns: {string.Join(", ", columns)}");
        }

        AddList(lines, "Merged cells", sheet.Setting("mergeCells")?.Elements().Select(node => node.Get("ref") ?? ""), "areas");
        AddDrawings(lines, sheet.Part);
        AddList(lines, "Input rules", sheet.Setting("dataValidations")?.Elements(Ns.S + "dataValidation").Select(rule =>
            $"{rule.Get("sqref")} {rule.Get("type")} {rule.Get("operator")} {rule.Element(Ns.S + "formula1")?.Value} {rule.Element(Ns.S + "formula2")?.Value}"), "rules");
        AddList(lines, "Conditional formats", sheet.Settings.Where(node => node.Name == Ns.S + "conditionalFormatting").SelectMany(area =>
            area.Elements(Ns.S + "cfRule").Select(rule =>
                $"{area.Get("sqref")} {rule.Get("type")} {rule.Get("operator")} {string.Join(' ', rule.Elements(Ns.S + "formula").Select(f => f.Value))}")), "rules");
        AddList(lines, "Comments", sheet.Comments.Select(note => $"{CellRef.Address(note.Key.Row, note.Key.Column)} '{note.Value}'"), "comments");
        var hiddenColumns = sheet.Setting("cols")?.Elements().Where(column => column.Flag("hidden")).Select(column =>
        {
            var (first, last) = (CellRef.ColumnName(column.Int("min")), CellRef.ColumnName(column.Int("max")));
            return first == last ? $"column {first}" : $"columns {first}:{last}";
        }) ?? [];
        AddList(lines, "Hidden", sheet.HiddenRows.Select(row => $"row {row}").Concat(hiddenColumns), "entries");

        var extras = new List<string>();
        if (sheet.Setting("sheetViews")?.Descendants(Ns.S + "pane").FirstOrDefault() is { } pane && pane.Get("state") is "frozen" or "frozenSplit")
        {
            extras.Add($"frozen above and left of {pane.Get("topLeftCell")}");
        }

        if (sheet.Setting("autoFilter") is { } filter)
        {
            extras.Add($"filter on {filter.Get("ref")}");
        }

        if (sheet.Setting("sheetProtection").Flag("sheet"))
        {
            extras.Add("protected");
        }

        var index = book.File.Package.Tree(book.File.Main).Element(Ns.S + "sheets")!.Elements().ToList().FindIndex(node => node.Get("name") == sheet.Name);
        extras.AddRange(book.DefinedNames.Where(node => node.Get("name") == "_xlnm.Print_Area" && node.Int("localSheetId", -1) == index)
            .Select(node => $"print area {node.Value}"));
        if (extras.Count > 0)
        {
            lines.Add($"Also: {string.Join(", ", extras)}");
        }

        return lines;
    }

    private static void AddFormulas(List<string> lines, WorksheetContent sheet)
    {
        var groups = FormulaGroups(sheet);
        if (groups.Count == 0)
        {
            return;
        }

        lines.Add("Formulas (filled-down copies are shown once, with the formula of the first cell):");
        lines.AddRange(groups);
        var cells = sheet.Cells.Where(entry => entry.Cell.Formula is not null).ToList();
        if (cells.All(entry => entry.Cell.Value is null))
        {
            lines.Add("No results are stored for these formulas. Excel calculates them when it opens the file.");
        }

        AddList(lines, "Cells with errors", cells.Where(entry => entry.Cell.Value is CellError)
            .Select(entry => $"{CellRef.Address(entry.Row, entry.Cell.Column)} {((CellError)entry.Cell.Value!).Code}"), "errors");
    }

    private static void AddList(List<string> lines, string title, IEnumerable<string>? items, string what)
    {
        var found = items?.Select(item => string.Join(' ', item.Split(' ', StringSplitOptions.RemoveEmptyEntries))).ToList() ?? [];
        if (found.Count > 0)
        {
            lines.Add($"{title}: {Limited(found, what)}");
        }
    }

    private static string Limited(List<string> items, string what) =>
        string.Join("; ", items.Take(Listed)) + (items.Count > Listed ? $"; and {items.Count - Listed} more {what}" : "");

    /// <summary>Formeln, wobei ausgefüllte Kopien nur einmal erscheinen: "D2:D200: =B2*C2".</summary>
    private static List<string> FormulaGroups(WorksheetContent sheet)
    {
        var runs = new List<(Area Area, string Pattern, string Text)>();
        foreach (var column in sheet.Cells.Where(entry => entry.Cell.Formula is not null).GroupBy(entry => entry.Cell.Column).OrderBy(group => group.Key))
        {
            var isFirst = true;
            foreach (var (row, cell) in column)
            {
                var text = ShowFormula(cell);
                var pattern = cell.FormulaArea is null ? Formulas.Pattern(cell.Formula!, row, cell.Column) : text;
                if (!isFirst && runs[^1] is var last && last.Pattern == pattern && last.Area.Bottom == row - 1)
                {
                    runs[^1] = last with { Area = last.Area with { Bottom = row } };
                }
                else
                {
                    runs.Add((new Area(row, cell.Column, row, cell.Column), pattern, text));
                }

                isFirst = false;
            }
        }

        // Gleiche Abschnitte in Nachbarspalten, also nach rechts ausgefüllte Kopien.
        var merged = new List<(Area Area, string Text)>();
        var open = new Dictionary<(int, int, string), int>();
        foreach (var (area, pattern, text) in runs)
        {
            var key = (area.Top, area.Bottom, pattern);
            if (open.TryGetValue(key, out var index) && merged[index].Area.Right == area.Left - 1)
            {
                merged[index] = (merged[index].Area with { Right = area.Right }, merged[index].Text);
            }
            else
            {
                open[key] = merged.Count;
                merged.Add((area, text));
            }
        }

        var lines = merged.OrderBy(run => run.Area.Top).ThenBy(run => run.Area.Left).Take(MaxGroups)
            .Select(run => $"  {run.Area}: {run.Text}").ToList();
        if (merged.Count > MaxGroups)
        {
            lines.Add($"  and {merged.Count - MaxGroups} more, see read_xlsx");
        }

        return lines;
    }

    private static string ShowFormula(CellContent cell) => cell switch
    {
        { FormulaArea: { } area, Formula.Length: 0 } => $"[what-if data table over {area}]",
        { FormulaArea: { } area } => $"={Formulas.Display(cell.Formula!)} [array formula over {area}]",
        _ => $"={Formulas.Display(cell.Formula!)}",
    };

    private void AddDrawings(List<string> lines, string owner)
    {
        var package = book.File.Package;
        var charts = new List<string>();
        var boxes = new List<string>();
        var images = new List<string>();
        foreach (var part in package.Related(owner, "drawing"))
        {
            foreach (var anchor in package.Tree(part).Elements())
            {
                boxes.AddRange(anchor.Descendants(Ns.Xdr + "txBody")
                    .Select(body => string.Join(" / ", body.Elements(Ns.A + "p").Select(p => p.Descendants(Ns.A + "t").TextOf()).Where(text => text.Length > 0)))
                    .Where(text => text.Length > 0).Select(text => $"'{text}'"));
                var from = anchor.Element(Ns.Xdr + "from");
                var place = int.TryParse(from?.Element(Ns.Xdr + "row")?.Value, CultureInfo.InvariantCulture, out var row)
                    && int.TryParse(from?.Element(Ns.Xdr + "col")?.Value, CultureInfo.InvariantCulture, out var column)
                    && row is >= 0 and < CellRef.MaxRow && column is >= 0 and < CellRef.MaxColumn
                        ? $" at {CellRef.Address(row + 1, column + 1)}"
                        : "";
                images.AddRange(Media.NamesIn(package, part, anchor).Select(image => image + place));
                foreach (var node in anchor.Descendants(Ns.C + "chart"))
                {
                    if (package.Relation(part, node.Get(Ns.R + "id")) is { } relation && package.Contains(relation.Target))
                    {
                        charts.Add("  " + DescribeChart(package.Tree(relation.Target), place));
                    }
                }
            }
        }

        if (charts.Count > 0)
        {
            lines.Add("Charts:");
            lines.AddRange(charts);
        }

        AddList(lines, "Text boxes", boxes, "text boxes");
        AddList(lines, "Images", images, "images");
    }

    private static string DescribeChart(XElement chart, string place)
    {
        static string? Reference(XElement? source) => source?.Descendants(Ns.C + "f").FirstOrDefault()?.Value;

        var title = ChartReader.Title(chart);
        var series = ChartReader.Plots(chart).SelectMany(plot => plot.Node.Elements(Ns.C + "ser")).Select(node =>
        {
            var name = node.Element(Ns.C + "tx") is { } tx ? Reference(tx) ?? tx.Value : "series";
            var labels = Reference(node.Element(Ns.C + "cat") ?? node.Element(Ns.C + "xVal"));
            return $"{name}: values {Reference(node.Element(Ns.C + "val") ?? node.Element(Ns.C + "yVal")) ?? "?"}"
                + (labels is null ? "" : $", labels {labels}");
        });
        return $"{ChartReader.Kind(chart)} chart{place}{(title.Length > 0 ? $" '{title}'" : "")} ({string.Join("; ", series)})";
    }

    /// <summary>Text je Zeile und die Zeile, vor der die Ausgabe wegen ihrer Länge endete.</summary>
    private (List<string> Lines, int? Stopped) Rows(WorksheetContent sheet, Area area, bool showFormats, int? limit)
    {
        var lines = new List<string>();
        var size = 0;
        var commented = sheet.Comments.Keys.Where(key => area.Contains(key.Row, key.Column)).ToLookup(key => key.Row, key => key.Column);
        foreach (var row in sheet.Rows.Keys.Union(commented.Select(group => group.Key)).Where(row => row >= area.Top && row <= area.Bottom).Order())
        {
            var cells = sheet.Rows.TryGetValue(row, out var found) ? found : [];
            var empty = commented[row].Except(cells.Select(cell => cell.Column)).Select(column => new CellContent(column, null, null, 0));
            var texts = cells.Concat(empty).Where(cell => cell.Column >= area.Left && cell.Column <= area.Right).OrderBy(cell => cell.Column)
                .Select(cell => ShowCell(sheet, row, cell, showFormats)).ToList();
            if (texts.Count == 0)
            {
                continue;
            }

            var line = string.Join(" | ", texts);
            if (limit is { } most && lines.Count > 0 && size + line.Length > most)
            {
                return (lines, row);
            }

            lines.Add(line);
            size += line.Length + 1;
        }

        return (lines, null);
    }

    private string ShowCell(WorksheetContent sheet, int row, CellContent cell, bool showFormats)
    {
        var address = CellRef.Address(row, cell.Column);
        var value = Show(cell);
        var text = cell.Formula is null
            ? $"{address}: {value}"
            : $"{address}: {ShowFormula(cell)} → {(cell.Value is null ? "not calculated" : value)}";
        if (showFormats && _looks.Describe(cell.Style) is { Count: > 0 } notes)
        {
            text += $" {{{string.Join(", ", notes)}}}";
        }

        return sheet.Comments.TryGetValue((row, cell.Column), out var comment) ? $"{text} [comment: {comment}]" : text;
    }

    private string Show(CellContent cell) => cell.Value switch
    {
        null => "(empty)",
        bool flag => flag ? "TRUE" : "FALSE",
        CellError error => error.Code,
        double number => _looks.IsDate(cell.Style)
            ? NumberFormats.ShowDate(number, _looks.NumberFormat(cell.Style), book.Date1904) ?? ShowNumber(number)
            : ShowNumber(number),
        _ => $"\"{cell.Value.ToString()!.Replace("\n", "\\n", StringComparison.Ordinal)}\"",
    };

    /// <summary>Zwölf Stellen reichen und verbergen Rundungsreste wie 0.30000000000000004.</summary>
    public static string ShowNumber(double number) =>
        double.IsInteger(number) && Math.Abs(number) < 1e15
            ? number.ToString("0", CultureInfo.InvariantCulture)
            : number.ToString("G12", CultureInfo.InvariantCulture);
}

/// <summary>Aussehen der Zellen aus styles.xml.</summary>
internal sealed class CellLooks
{
    private readonly List<XElement> _formats;
    private readonly List<XElement> _fonts;
    private readonly List<XElement> _fills;
    private readonly Dictionary<int, string> _codes = new(NumberFormats.BuiltIn);
    private readonly Dictionary<int, bool> _dates = [];

    public CellLooks(XElement? styles)
    {
        List<XElement> All(string container) => styles?.Element(Ns.S + container)?.Elements().ToList() ?? [];

        _formats = All("cellXfs");
        _fonts = All("fonts");
        _fills = All("fills");
        foreach (var node in All("numFmts"))
        {
            _codes[node.Int("numFmtId")] = node.Get("formatCode") ?? "General";
        }
    }

    public string NumberFormat(int style) =>
        style >= 0 && style < _formats.Count && _codes.TryGetValue(_formats[style].Int("numFmtId"), out var code) ? code : "General";

    public bool IsDate(int style) =>
        _dates.TryGetValue(style, out var known) ? known : _dates[style] = NumberFormats.IsDate(NumberFormat(style));

    public List<string> Describe(int style)
    {
        var notes = new List<string>();
        if (style < 0 || style >= _formats.Count)
        {
            return notes;
        }

        if (NumberFormat(style) is var code && code != "General")
        {
            notes.Add(code);
        }

        if (_fonts.ElementAtOrDefault(_formats[style].Int("fontId")) is { } font)
        {
            notes.AddRange(new[] { ("b", "bold"), ("i", "italic") }
                .Where(mark => font.Element(Ns.S + mark.Item1) is { } node && node.Flag("val", fallback: true)).Select(mark => mark.Item2));
            if (font.Element(Ns.S + "color")?.Get("rgb") is { Length: >= 6 } color && color is not ("FF000000" or "00000000"))
            {
                notes.Add($"text #{color[^6..]}");
            }
        }

        if (_fills.ElementAtOrDefault(_formats[style].Int("fillId"))?.Element(Ns.S + "patternFill") is { } fill
            && fill.Get("patternType") == "solid" && fill.Element(Ns.S + "fgColor") is { } shade)
        {
            notes.Add(shade.Get("rgb") is { Length: >= 6 } rgb ? $"fill #{rgb[^6..]}" : $"fill theme {shade.Get("theme")}");
        }

        return notes;
    }
}

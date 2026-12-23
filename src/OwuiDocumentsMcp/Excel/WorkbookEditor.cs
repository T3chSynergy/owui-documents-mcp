using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Excel;

/// <summary>
/// Erstellt und ändert Arbeitsmappen direkt in ihren XML-Teilen, damit Vorlagen alles behalten, was sie enthalten.
/// </summary>
internal sealed partial class WorkbookEditor
{
    public const string Spreadsheet = "application/vnd.openxmlformats-officedocument.spreadsheetml";

    /// <summary>Name des Blattes in der leeren Grunddatei. Das erste gewünschte Blatt ersetzt es.</summary>
    private const string BlankSheet = "\u2060";

    private readonly string _main;
    private readonly XElement _workbook;
    private readonly bool _isBlank;
    private readonly List<XElement> _shared;
    private readonly Dictionary<string, SheetEditor> _sheets = [];

    public WorkbookEditor(Package? package)
    {
        _isBlank = package is null;
        Package = package ?? Package.Load(Resource.Read("blank.xlsx"));
        _main = Package.MainPart()!;
        _workbook = Package.Tree(_main);
        Date1904 = _workbook.Element(Ns.S + "workbookPr").Flag("date1904");
        Styles = new CellStyles(StylesRoot());
        _shared = Package.Related(_main, "sharedStrings").FirstOrDefault() is { } part ? [.. Package.Tree(part).Elements(Ns.S + "si")] : [];
        DefinedNames = [.. DefinedNameNodes.Select(node => (node.Get("name") ?? "").ToLowerInvariant())];
    }

    public Package Package { get; }

    public CellStyles Styles { get; }

    public bool Date1904 { get; }

    public List<string> Warnings { get; } = [];

    /// <summary>Benannte Bereiche und Formeln der Mappe, klein geschrieben.</summary>
    public HashSet<string> DefinedNames { get; }

    public IEnumerable<XElement> DefinedNameNodes =>
        _workbook.Element(Ns.S + "definedNames")?.Elements(Ns.S + "definedName") ?? [];

    private XElement StylesRoot()
    {
        if (Package.Related(_main, "styles").FirstOrDefault() is { } part)
        {
            return Package.Tree(part);
        }

        var root = Package.Load(Resource.Read("blank.xlsx")).Tree("xl/styles.xml");
        Package.Add("xl/styles.xml", root, Spreadsheet + ".styles+xml");
        Package.Relate(_main, "styles", "xl/styles.xml");
        return root;
    }

    public XElement? SharedString(string index) =>
        int.TryParse(index, CultureInfo.InvariantCulture, out var number) ? _shared.ElementAtOrDefault(number) : null;

    private List<(string Name, string Part)> SheetNodes() =>
    [
        .. from node in _workbook.Element(Ns.S + "sheets")?.Elements() ?? []
           let relation = Package.Relation(_main, node.Get(Ns.R + "id"))
           where relation?.Kind == "worksheet" && Package.Contains(relation.Target)
           select (node.Get("name") ?? "", relation.Target),
    ];

    public List<SheetEditor> Sheets()
    {
        var nodes = SheetNodes();
        foreach (var (name, part) in nodes)
        {
            if (!_sheets.ContainsKey(name))
            {
                _sheets[name] = new SheetEditor(this, name, part);
            }
        }

        return [.. nodes.Select(node => _sheets[node.Name])];
    }

    public void Apply(IEnumerable<SheetInput> inputs)
    {
        foreach (var input in inputs)
        {
            var name = input.Name.Trim();
            var sheet = Sheets().Find(known => known.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? AddSheet(name);
            sheet.Apply(input);
        }
    }

    private SheetEditor AddSheet(string name)
    {
        if (name.Length is 0 or > 31 || name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 || name[0] == '\'' || name[^1] == '\'')
        {
            throw new DocumentException($"'{name}' is not a valid sheet name (at most 31 characters, none of []:*?/\\).");
        }

        var nodes = _workbook.Element(Ns.S + "sheets")!;
        if (_isBlank && nodes.Elements().First() is var first && first.Get("name") == BlankSheet)
        {
            first.Set("name", name);
            _sheets.Clear();
            return _sheets[name] = new SheetEditor(this, name, SheetNodes()[0].Part, isNew: true);
        }

        var part = Package.FreeName("xl/worksheets/sheet{0}.xml");
        var root = new XElement(Ns.S + "worksheet", new XAttribute(XNamespace.Xmlns + "r", Ns.R), new XElement(Ns.S + "sheetData"));
        Package.Add(part, root, Spreadsheet + ".worksheet+xml");
        _workbook.Declare("r", Ns.R);
        nodes.Add(new XElement(
            Ns.S + "sheet",
            new XAttribute("name", name),
            new XAttribute("sheetId", nodes.Elements().Max(node => node.Int("sheetId")) + 1),
            new XAttribute(Ns.R + "id", Package.Relate(_main, "worksheet", part))));
        return _sheets[name] = new SheetEditor(this, name, part, isNew: true);
    }

    // Platzhalter

    public void Fill(Values values)
    {
        foreach (var sheet in Sheets())
        {
            RepeatRows(sheet, values);
            foreach (var ((row, column), cell) in sheet.Cells.ToList())
            {
                FillCell(sheet, row, column, cell, values);
            }

            foreach (var node in sheet.Root.Element(Ns.S + "headerFooter")?.Elements() ?? [])
            {
                Placeholders.Substitute([node], values);
            }

            foreach (var drawing in Package.Related(sheet.Part, "drawing"))
            {
                foreach (var paragraph in Package.Tree(drawing).Descendants(Ns.A + "p"))
                {
                    Placeholders.Substitute([.. paragraph.Descendants(Ns.A + "t")], values);
                }
            }
        }
    }

    private static void FillCell(SheetEditor sheet, int row, int column, XElement cell, Values values, RowItem? item = null)
    {
        var nodes = sheet.TextNodes(cell);
        var text = nodes.TextOf();
        var tokens = Placeholders.Tokens(text);
        if (tokens.Count == 0)
        {
            return;
        }

        // Steht nur der Platzhalter in der Zelle, übernimmt sie den Wert selbst. So bleiben Zahlen Zahlen.
        if (tokens.Count == 1 && Placeholders.IsAlone(text))
        {
            if (values.TryResolve(tokens[0], item, out var value) && value is not (List<object?> or Dictionary<string, object?>))
            {
                sheet.Set(row, column, value is "" ? null : value);
                return;
            }
        }

        Placeholders.Substitute(nodes, values, item);
    }

    private void RepeatRows(SheetEditor sheet, Values values)
    {
        var found = new SortedDictionary<int, List<string>>();
        foreach (var ((row, _), cell) in sheet.Cells)
        {
            var tokens = Placeholders.Tokens(sheet.TextNodes(cell).TextOf());
            if (tokens.Count > 0)
            {
                (found.TryGetValue(row, out var known) ? known : found[row] = []).AddRange(tokens);
            }
        }

        // Von unten nach oben, damit die Nummern der übrigen Zeilen stimmen.
        foreach (var (row, tokens) in found.Reverse())
        {
            if (values.ListFor(tokens) is not var (name, entries))
            {
                continue;
            }

            var columns = sheet.Cells.Keys.Where(key => key.Row == row).Select(key => key.Column).ToList();
            if (entries.Count > 1)
            {
                InsertRows(sheet, row, entries.Count - 1);
                sheet.CopyRow(row, entries.Count - 1);
            }

            for (var index = 0; index < Math.Max(entries.Count, 1); index++)
            {
                foreach (var column in columns)
                {
                    var cell = sheet.Cells[(row + index, column)];
                    if (entries.Count > 0)
                    {
                        FillCell(sheet, row + index, column, cell, values, new RowItem(name, index, entries[index]));
                    }
                    else if (sheet.TextNodes(cell).Count > 0)
                    {
                        sheet.Set(row, column, null);
                    }
                }
            }
        }
    }

    /// <summary>Fügt unter einer Zeile leere Zeilen ein und passt alles an, was auf die Zeilen danach verweist.</summary>
    public void InsertRows(SheetEditor sheet, int row, int count)
    {
        string Move(string references, bool isRule) => string.Join(' ', references.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(piece =>
        {
            // Eine Regel für die wiederholte Zelle gilt für alle ihre Kopien.
            var area = isRule && !piece.Contains(':', StringComparison.Ordinal) && CellRef.Split(piece).Row == row ? $"{piece}:{piece}" : piece;
            return Formulas.InsertRows(area, sheet.Name, sheet.Name, row, count);
        }));

        void MoveFormula(XElement node, string own)
        {
            if (node.Value.Length > 0)
            {
                node.Value = Formulas.InsertRows(node.Value, own, sheet.Name, row, count);
            }
        }

        var sheets = Sheets();
        sheet.ShiftRows(row, count);
        foreach (var other in sheets)
        {
            foreach (var node in other.Root.Descendants().Where(node =>
                node.Name == Ns.S + "f" || node.Name == Ns.S + "formula" || node.Name == Ns.S + "formula1" || node.Name == Ns.S + "formula2"
                || node.Name == Ns.Xm + "f"))
            {
                MoveFormula(node, other.Name);
            }

            foreach (var chart in Package.Related(other.Part, "drawing").SelectMany(drawing => Package.Related(drawing, "chart")))
            {
                Package.Tree(chart).Descendants(Ns.C + "f").ToList().ForEach(node => MoveFormula(node, other.Name));
            }
        }

        DefinedNameNodes.ToList().ForEach(node => MoveFormula(node, ""));
        foreach (var node in sheet.Root.Descendants().Where(node => node.Name != Ns.S + "c" && node.Name != Ns.S + "row"))
        {
            if (node.Get("ref") is { Length: > 0 } reference
                // Eine verbundene Zelle in der wiederholten Zeile wird kopiert, nicht gestreckt.
                && !(node.Name.LocalName == "mergeCell" && CellRef.Bounds(reference).Bottom == row))
            {
                node.Set("ref", Move(reference, isRule: false));
            }

            if (node.Get("sqref") is { Length: > 0 } rule)
            {
                node.Set("sqref", Move(rule, isRule: true));
            }

            if (node.Name == Ns.Xm + "sqref")
            {
                node.Value = Move(node.Value, isRule: true);
            }

            if (node.Name.LocalName == "brk" && node.Parent?.Name.LocalName == "rowBreaks" && node.Int("id") >= row)
            {
                node.Set("id", node.Int("id") + count);
            }
        }

        foreach (var node in sheet.Tables().SelectMany(table => table.DescendantsAndSelf()).Where(node => node.Get("ref") is not null))
        {
            node.Set("ref", Move(node.Get("ref")!, isRule: false));
        }

        foreach (var node in Package.Related(sheet.Part, "drawing").SelectMany(part => Package.Tree(part).Descendants(Ns.Xdr + "row")))
        {
            if ((int)node >= row)
            {
                node.Value = ((int)node + count).ToString(CultureInfo.InvariantCulture);
            }
        }

        foreach (var node in Package.Related(sheet.Part, "comments").SelectMany(part => Package.Tree(part).Descendants(Ns.S + "comment")))
        {
            node.Set("ref", Move(node.Get("ref") ?? "", isRule: false));
        }

        foreach (var part in Package.Related(sheet.Part, "vmlDrawing"))
        {
            // Die Kästchen der Kommentare stehen in VML, das nicht immer gültiges XML ist.
            var text = CommentRow().Replace(Encoding.UTF8.GetString(Package.Read(part)), match =>
            {
                var line = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
                return $"{match.Groups[1].Value}{(line >= row ? line + count : line)}{match.Groups[3].Value}";
            });
            Package.Write(part, Encoding.UTF8.GetBytes(text));
        }
    }

    // Formeln

    public IEnumerable<(SheetEditor Sheet, XElement Cell)> FormulaCells() =>
        Sheets().SelectMany(sheet => sheet.Cells.Values.Where(cell => cell.Element(Ns.S + "f") is not null).Select(cell => (sheet, cell)));

    /// <summary>Ob Formeln der Mappe andere Dateien oder Dienste verwenden, auch in Namen und bedingten Formaten.</summary>
    public bool ReachesOutside()
    {
        if (Package.Names.Any(name => name.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("xl/connections", StringComparison.OrdinalIgnoreCase)))
        {
            return true;
        }

        string[] names = ["f", "formula", "formula1", "formula2", "definedName"];
        return Sheets().Select(sheet => sheet.Root).Append(_workbook)
            .SelectMany(root => root.Descendants()).Any(node => names.Contains(node.Name.LocalName) && Formulas.ReachesOutside(node.Value));
    }

    /// <summary>Entfernt gespeicherte Ergebnisse, die nicht mehr zu den geänderten Zellen passen.</summary>
    public void ForgetResults()
    {
        foreach (var (_, cell) in FormulaCells())
        {
            cell.Elements(Ns.S + "v").Remove();
            cell.Set("t", null);
        }
    }

    public byte[] Save()
    {
        foreach (var chain in Package.Related(_main, "calcChain"))
        {
            Package.Unrelate(_main, chain);
            Package.Remove(chain);
        }

        // Excel rechnet beim Öffnen alles neu.
        _workbook.Ensure(Ns.S + "calcPr", WorkbookOrder).Set("fullCalcOnLoad", 1);
        foreach (var sheet in _sheets.Values)
        {
            sheet.UpdateDimension();
        }

        Package.UpdateProperties(null, _isBlank);
        return Package.Save();
    }

    private static readonly string[] WorkbookOrder =
    [
        "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences",
        "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing",
        "fileRecoveryPr", "webPublishObjects", "extLst",
    ];

    [GeneratedRegex(@"(<x:Row>\s*)(\d+)(\s*</x:Row>)")]
    private static partial Regex CommentRow();
}

using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Ein Fehlerwert wie #DIV/0!.</summary>
internal sealed record CellError(string Code);

/// <summary>Inhalt einer Zelle. Der Wert ist Text, Zahl (double), Wahrheitswert, <see cref="CellError"/> oder leer.</summary>
internal sealed record CellContent(int Column, object? Value, string? Formula, int Style, string? FormulaArea = null);

/// <summary>Ein Tabellenblatt, zum Lesen aufbereitet.</summary>
internal sealed class WorksheetContent
{
    public required string Name { get; init; }

    public required string Part { get; init; }

    public string State { get; init; } = "visible";

    /// <summary>Zeilen mit Inhalt, aufsteigend, mit aufsteigend sortierten Zellen.</summary>
    public SortedDictionary<int, List<CellContent>> Rows { get; } = [];

    /// <summary>Alles außer den Zellen, z. B. mergeCells oder conditionalFormatting.</summary>
    public List<XElement> Settings { get; } = [];

    public List<int> HiddenRows { get; } = [];

    /// <summary>Kommentare nach Zeile und Spalte.</summary>
    public SortedDictionary<(int Row, int Column), string> Comments { get; } = [];

    public IEnumerable<(int Row, CellContent Cell)> Cells =>
        Rows.SelectMany(row => row.Value.Select(cell => (row.Key, cell)));

    public XElement? Setting(string name) => Settings.Find(node => node.Name == Ns.S + name);

    /// <summary>Der Bereich mit Inhalt. Die gespeicherte Angabe umfasst oft Tausende nur formatierter Zellen.</summary>
    public Area? Used =>
        Rows.Count == 0
            ? null
            : new Area(
                Rows.Keys.First(),
                Rows.Values.Min(cells => cells[0].Column),
                Rows.Keys.Last(),
                Rows.Values.Max(cells => cells[^1].Column));
}

/// <summary>Eine Arbeitsmappe, zum Lesen aufbereitet. Die Zellen werden im Durchlauf gelesen, das spart Speicher.</summary>
internal sealed class WorkbookContent
{
    private readonly XElement _workbook;

    private WorkbookContent(OfficeFile file)
    {
        File = file;
        _workbook = Root(file.Package);
        Date1904 = _workbook.Element(Ns.S + "workbookPr").Flag("date1904");
        Formats = file.Package.Related(file.Main, "styles").FirstOrDefault() is { } styles ? file.Package.Tree(styles) : null;
    }

    public OfficeFile File { get; }

    public bool Date1904 { get; }

    /// <summary>Der Teil styles.xml.</summary>
    public XElement? Formats { get; }

    public List<WorksheetContent> Sheets { get; } = [];

    /// <summary>Blätter ohne Zellen, z. B. ein Diagramm auf einem eigenen Blatt.</summary>
    public List<(string Name, string Kind, string Part)> OtherSheets { get; } = [];

    public IEnumerable<XElement> DefinedNames =>
        _workbook.Element(Ns.S + "definedNames")?.Elements(Ns.S + "definedName") ?? [];

    public static WorkbookContent Load(OfficeFile file)
    {
        var book = new WorkbookContent(file);
        var package = file.Package;
        try
        {
            var shared = package.Related(file.Main, "sharedStrings").FirstOrDefault() is { } part
                ? ReadSharedStrings(package.Read(part))
                : [];
            foreach (var node in book._workbook.Element(Ns.S + "sheets")?.Elements(Ns.S + "sheet") ?? [])
            {
                if (package.Relation(file.Main, node.Get(Ns.R + "id")) is not { } relation || !package.Contains(relation.Target))
                {
                    continue;
                }

                if (relation.Kind != "worksheet")
                {
                    book.OtherSheets.Add((node.Get("name") ?? "", relation.Kind, relation.Target));
                }
                else
                {
                    var sheet = new WorksheetContent
                    {
                        Name = node.Get("name") ?? "",
                        Part = relation.Target,
                        State = node.Get("state") ?? "visible",
                    };
                    ReadSheet(package.Read(sheet.Part), sheet, shared);
                    ReadComments(package, sheet);
                    book.Sheets.Add(sheet);
                }
            }
        }
        catch (XmlException error)
        {
            throw new DocumentException($"{file.Name} is damaged: {error.Message}", error);
        }

        return book;
    }

    /// <summary>Der Teil workbook.xml. Vorabversionen von Excel 2007 schrieben ihn in einem anderen Namensraum.</summary>
    public static XElement Root(Package package) =>
        package.Tree(package.MainPart()!) is var root && root.Name == Ns.S + "workbook"
            ? root
            : throw new DocumentException("The workbook comes from an unknown version of Excel. Ask the user to save it again in Excel.");

    public WorksheetContent Sheet(string? name)
    {
        if (Sheets.Count == 0)
        {
            throw new DocumentException("The workbook has no worksheets.");
        }

        if (string.IsNullOrWhiteSpace(name))
        {
            return Sheets[0];
        }

        return Sheets.Find(sheet => sheet.Name.Equals(name.Trim(), StringComparison.OrdinalIgnoreCase))
            ?? throw new DocumentException(
                $"There is no sheet '{name}'. Sheets: {string.Join(", ", Sheets.Select(sheet => sheet.Name))}");
    }

    private static List<string> ReadSharedStrings(byte[] data)
    {
        var found = new List<string>();
        using var reader = Xml.Open(data);
        reader.MoveToContent();
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
            {
                found.Add(TextOf((XElement)XNode.ReadFrom(reader)));
            }
            else
            {
                reader.Read();
            }
        }

        return found;
    }

    /// <summary>Text eines Eintrags, auch mit wechselnder Formatierung, aber ohne die Lautschrift asiatischer Texte.</summary>
    public static string TextOf(XElement entry) => Unescape(string.Concat(
        entry.Elements().Where(node => node.Name.LocalName is "t" or "r")
            .Select(node => node.Name.LocalName == "t" ? node.Value : node.Element(Ns.S + "t")?.Value)));

    /// <summary>Excel schreibt Steuerzeichen als _x000D_.</summary>
    private static string Unescape(string text) =>
        text.Contains("_x", StringComparison.Ordinal)
            ? text.Replace("_x000D_", "", StringComparison.OrdinalIgnoreCase)
                .Replace("_x000A_", "\n", StringComparison.OrdinalIgnoreCase)
                .Replace("_x0009_", "\t", StringComparison.OrdinalIgnoreCase)
                .Replace("_x005F_", "_", StringComparison.OrdinalIgnoreCase)
            : text;

    private static void ReadSheet(byte[] data, WorksheetContent sheet, List<string> shared)
    {
        using var reader = Xml.Open(data);
        reader.MoveToContent();
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
            }
            else if (reader.LocalName == "sheetData")
            {
                ReadRows(reader, sheet, shared);
            }
            else
            {
                sheet.Settings.Add((XElement)XNode.ReadFrom(reader));
            }
        }
    }

    private static void ReadRows(XmlReader reader, WorksheetContent sheet, List<string> shared)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }

        var masters = new Dictionary<string, (int Row, int Column, string Formula)>();
        var end = reader.Depth;
        var (row, column) = (0, 0);
        reader.Read();
        while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == end))
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                row = int.TryParse(reader.GetAttribute("r"), CultureInfo.InvariantCulture, out var number) ? number : row + 1;
                column = 0;
                if (reader.GetAttribute("hidden") is "1" or "true")
                {
                    sheet.HiddenRows.Add(row);
                }

                reader.Read();
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                column = reader.GetAttribute("r") is { } address ? CellRef.Split(address).Column : column + 1;
                if (ReadCell(reader, row, column, shared, masters) is { } cell)
                {
                    if (!sheet.Rows.TryGetValue(row, out var cells))
                    {
                        sheet.Rows[row] = cells = [];
                    }

                    if (cells.Count > 0 && cells[^1].Column >= column)
                    {
                        throw new DocumentException($"The file is damaged: the cells of row {row} are not in order.");
                    }

                    cells.Add(cell);
                }
            }
            else
            {
                reader.Read();
            }
        }

        reader.Read();
    }

    private static CellContent? ReadCell(
        XmlReader reader, int row, int column, List<string> shared, Dictionary<string, (int Row, int Column, string Formula)> masters)
    {
        var type = reader.GetAttribute("t");
        var style = int.TryParse(reader.GetAttribute("s"), CultureInfo.InvariantCulture, out var number) ? number : 0;
        string? raw = null, inline = null, formula = null, area = null;
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return null;
        }

        var end = reader.Depth;
        reader.Read();
        while (!(reader.NodeType == XmlNodeType.EndElement && reader.Depth == end))
        {
            if (reader.EOF)
            {
                break;
            }

            switch (reader.NodeType == XmlNodeType.Element ? reader.LocalName : "")
            {
                case "v":
                    raw = reader.ReadElementContentAsString();
                    break;
                case "is":
                    inline = TextOf((XElement)XNode.ReadFrom(reader));
                    break;
                case "f":
                    (formula, area) = ReadFormula((XElement)XNode.ReadFrom(reader), row, column, masters);
                    break;
                case "":
                    reader.Read();
                    break;
                default:
                    reader.Skip();
                    break;
            }
        }

        reader.Read();
        var value = Value(type, raw, inline, shared);
        return value is null && formula is null ? null : new CellContent(column, value, formula, style, area);
    }

    /// <summary>Formel ohne "=". Der Bereich ist bei Matrixformeln und Datentabellen gesetzt.</summary>
    private static (string? Formula, string? Area) ReadFormula(
        XElement node, int row, int column, Dictionary<string, (int Row, int Column, string Formula)> masters)
    {
        switch (node.Get("t"))
        {
            case "array":
                return (node.Value, node.Get("ref"));
            case "dataTable":
                return ("", node.Get("ref"));
            case "shared":
                var id = node.Get("si") ?? "";
                if (node.Value.Length > 0)
                {
                    masters[id] = (row, column, node.Value);
                    return (node.Value, null);
                }

                return masters.TryGetValue(id, out var master)
                    ? (Formulas.Translate(master.Formula, row - master.Row, column - master.Column), null)
                    : (null, null);
            default:
                return (node.Value.Length > 0 ? node.Value : null, null);
        }
    }

    public static object? Value(string? type, string? raw, string? inline, IReadOnlyList<string> shared) => type switch
    {
        "inlineStr" => inline,
        _ when raw is null => null,
        "s" => int.TryParse(raw, CultureInfo.InvariantCulture, out var index) && index >= 0 && index < shared.Count ? shared[index] : null,
        "b" => raw.Trim() is "1" or "true",
        "e" => new CellError(raw),
        "str" => Unescape(raw),
        "d" => raw,
        _ => double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : raw.Length > 0 ? raw : null,
    };

    private static void ReadComments(Package package, WorksheetContent sheet)
    {
        foreach (var part in package.Related(sheet.Part, "comments"))
        {
            foreach (var node in package.Tree(part).Descendants(Ns.S + "comment"))
            {
                var text = node.Element(Ns.S + "text") is { } content ? TextOf(content) : "";
                Add(node.Get("ref"), text, replace: true);
            }
        }

        // Neuere Kommentare mit Antworten. Der alte Teil enthält dafür nur einen Hinweis auf neuere Excel-Versionen.
        var threads = new HashSet<string>();
        foreach (var part in package.Related(sheet.Part, "threadedComment"))
        {
            foreach (var node in package.Tree(part).Elements().Where(node => node.Name.LocalName == "threadedComment"))
            {
                var text = node.Elements().FirstOrDefault(child => child.Name.LocalName == "text")?.Value ?? "";
                Add(node.Get("ref"), text, replace: threads.Add(node.Get("ref") ?? ""));
            }
        }

        void Add(string? address, string text, bool replace)
        {
            if (address is null || string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            var key = CellRef.Split(address);
            text = string.Join(' ', text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            sheet.Comments[key] = replace || !sheet.Comments.TryGetValue(key, out var known) ? text : $"{known} / {text}";
        }
    }
}

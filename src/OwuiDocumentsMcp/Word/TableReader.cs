using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Zeigt eine Tabelle zeilenweise. Was mit dem Nachbarn links oder oben verbunden ist, steht als &lt; oder ^ da.</summary>
internal sealed class TableReader(WordParts parts)
{
    private static readonly XNamespace W = Ns.W;

    public (string Head, List<string> Rows) Read(XElement table)
    {
        var rows = new List<string>();
        var width = 0;
        foreach (var row in WordParts.Unwrapped(table, "tr"))
        {
            var cells = new List<string>();
            foreach (var cell in WordParts.Unwrapped(row, "tc"))
            {
                var properties = cell.Element(W + "tcPr");
                var isCovered = properties?.Element(W + "vMerge") is { } merge && merge.Get(W + "val") != "restart";
                cells.Add(isCovered ? "^" : Escaped(CellText(cell)));
                cells.AddRange(Enumerable.Repeat("<", Math.Clamp(properties?.Element(W + "gridSpan").Int(W + "val", 1) ?? 1, 1, 64) - 1));
            }

            width = Math.Max(width, cells.Count);
            rows.Add($"| {string.Join(" | ", cells)} |");
        }

        var style = parts.Styles.ById(table.Element(W + "tblPr")?.Element(W + "tblStyle")?.Get(W + "val"));
        return ($"table with {rows.Count} rows and {width} columns{(style is null ? "" : $", style \"{style.Name}\"")}", rows);
    }

    /// <summary>Eine Tabelle in einer Zelle, so wie sie in der Zeile der äußeren steht.</summary>
    public string Nested(XElement table) => Escaped(Inner(table));

    private string Inner(XElement table) => $"(nested table: {string.Join(" ; ", Read(table).Rows)})";

    private static string Escaped(string text) =>
        text.Replace("\n", "<br>", StringComparison.Ordinal).Replace("|", "\\|", StringComparison.Ordinal);

    private string CellText(XElement cell)
    {
        var texts = new List<string>();
        foreach (var child in cell.Elements())
        {
            if (child.Name == W + "p")
            {
                texts.Add(Text(child));
            }
            else if (child.Name == W + "tbl")
            {
                texts.Add(Inner(child));
            }
            else if (child.Name == W + "sdt")
            {
                texts.AddRange(child.Descendants(W + "p").Select(Text));
            }
        }

        return string.Join("<br>", texts.Where(text => !string.IsNullOrWhiteSpace(text)));
    }

    private string Text(XElement paragraph) => new ParagraphReader(parts.Package, parts.Main, parts.NoteMarks).Read(paragraph);
}

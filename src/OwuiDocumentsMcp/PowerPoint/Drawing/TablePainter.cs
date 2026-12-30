using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Zeichnet eine Tabelle mit ihrer Formatvorlage. Zeilen wachsen wie in PowerPoint mit ihrem Text.</summary>
internal sealed class TablePainter(Brush brush, FontBook fonts, Sheet sheet, XElement? styles, XElement? texts, int slide)
{
    private const float EmuPerPoint = 12_700;
    private const int MaxCells = 5000;

    /// <summary>"Keine Formatvorlage, Tabellenraster".</summary>
    private const string GridOnly = "{5940675A-B579-460E-94D1-54222C63F5DA}";

    private static readonly string[] Sides = ["left", "right", "top", "bottom", "insideH", "insideV"];

    /// <summary>
    /// "Mittlere Formatvorlage 2", die Voreinstellung von PowerPoint, je Akzentfarbe. PowerPoint kennt seine Vorlagen
    /// auswendig und schreibt sie nur in die Datei, wenn jemand eine Tabelle damit bearbeitet hat.
    /// </summary>
    private static readonly Dictionary<string, string> Known = new(StringComparer.OrdinalIgnoreCase)
    {
        ["{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}"] = "dk1",
        ["{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"] = "accent1",
        ["{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}"] = "accent2",
        ["{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}"] = "accent3",
        ["{00A15C55-8517-42AA-B614-E9B94910E393}"] = "accent4",
        ["{7DF18680-E054-41AD-8BC1-D1AEF772440D}"] = "accent5",
        ["{93296810-A885-4BE3-A3E7-6D5BEEA58F35}"] = "accent6",
    };

    /// <summary>Das Wort, das am weitesten über seine Zelle hinausragt.</summary>
    public (string Word, float Share)? Broken { get; private set; }

    /// <summary>Zeichnet die Tabelle ab der linken oberen Ecke und liefert ihre tatsächliche Höhe.</summary>
    public float Draw(XElement table)
    {
        var properties = table.Element(Ns.A + "tblPr");
        var style = Style(properties?.Element(Ns.A + "tableStyleId")?.Value.Trim() ?? "");
        var columns = (table.Element(Ns.A + "tblGrid")?.Elements() ?? []).Select(column => Math.Clamp(column.Long("w") / EmuPerPoint, 0, 10_000)).Take(MaxCells).ToList();
        var rows = table.Elements(Ns.A + "tr").Take(MaxCells / Math.Max(columns.Count, 1)).ToList();
        var cells = new List<Cell>();
        var heights = rows.ConvertAll(row => Math.Clamp(row.Long("h") / EmuPerPoint, 0, 10_000));
        foreach (var (row, node) in rows.Index())
        {
            foreach (var (column, content) in node.Elements(Ns.A + "tc").Take(columns.Count).Index().Where(entry => !entry.Item.Flag("hMerge") && !entry.Item.Flag("vMerge")))
            {
                var cell = new Cell(content, row, column, Math.Clamp(content.Int("rowSpan", 1), 1, rows.Count - row), Math.Clamp(content.Int("gridSpan", 1), 1, columns.Count - column));
                cell.Parts = Parts(cell, properties, style, rows.Count, columns.Count);
                Prepare(cell, columns.Skip(column).Take(cell.Columns).Sum());
                cells.Add(cell);
                if (cell.Rows == 1)
                {
                    heights[row] = Math.Max(heights[row], cell.Needed);
                }
            }
        }

        // Durchsichtige Zellen zeigen den Hintergrund der ganzen Tabelle.
        Fill(SKRect.Create(0, 0, columns.Sum(), heights.Sum()), Brush.FillIn(properties) ?? Brush.FillIn(style?.Element(Ns.A + "tblBg")?.Element(Ns.A + "fill")));
        foreach (var cell in cells)
        {
            cell.Area = SKRect.Create(
                columns.Take(cell.Column).Sum(), heights.Take(cell.Row).Sum(), columns.Skip(cell.Column).Take(cell.Columns).Sum(), heights.Skip(cell.Row).Take(cell.Rows).Sum());
            Fill(cell);
        }

        // Linien liegen über allen Flächen, sonst deckt die nächste Zelle sie halb zu.
        cells.ForEach(cell => Borders(cell, rows.Count, columns.Count));
        cells.ForEach(Text);
        return heights.Sum();
    }

    private XElement? Style(string id)
    {
        if (styles?.Elements().FirstOrDefault(node => node.Get("styleId") == id) is { } found)
        {
            return found;
        }

        if (!Known.TryGetValue(id, out var accent))
        {
            return id.Equals(GridOnly, StringComparison.OrdinalIgnoreCase) ? new XElement(Ns.A + "tblStyle", Part("wholeTbl", null, null, [.. Sides.Select(side => Border(side, 12_700, "tx1"))])) : null;
        }

        XElement Fill(int? tint) => new(
            Ns.A + "fill",
            new XElement(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", accent), tint is null ? null : new XElement(Ns.A + "tint", new XAttribute("val", tint)))));
        static XElement Text(string color, bool isBold) => new(
            Ns.A + "tcTxStyle", isBold ? new XAttribute("b", "on") : null, new XElement(Ns.A + "schemeClr", new XAttribute("val", color)));
        static XElement Border(string side, int width, string color = "lt1") => new(
            Ns.A + side,
            new XElement(Ns.A + "ln", new XAttribute("w", width), new XElement(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", color)))));
        static XElement Part(string name, XElement? text, XElement? fill, params XElement[] borders) =>
            new(Ns.A + name, text, new XElement(Ns.A + "tcStyle", new XElement(Ns.A + "tcBdr", borders), fill));
        return new XElement(
            Ns.A + "tblStyle",
            Part("wholeTbl", Text("dk1", isBold: false), Fill(20_000), [.. Sides.Select(side => Border(side, 12_700))]),
            Part("band1H", null, Fill(40_000)),
            Part("band1V", null, Fill(40_000)),
            Part("firstCol", Text("lt1", isBold: true), Fill(null)),
            Part("lastCol", Text("lt1", isBold: true), Fill(null)),
            Part("firstRow", Text("lt1", isBold: true), Fill(null), Border("bottom", 38_100)),
            Part("lastRow", Text("lt1", isBold: true), Fill(null), Border("top", 38_100)));
    }

    /// <summary>Die Teile der Formatvorlage, die für eine Zelle gelten, der wichtigste zuerst.</summary>
    private static List<StylePart> Parts(Cell cell, XElement? properties, XElement? style, int rows, int columns)
    {
        var (hasHead, hasStart) = (properties.Flag("firstRow"), properties.Flag("firstCol"));
        var (row, column) = (cell.Row - (hasHead ? 1 : 0), cell.Column - (hasStart ? 1 : 0));
        var (isRow, isColumn) = (cell.Row == 0 || cell.Row == rows - 1, cell.Column == 0 || cell.Column == columns - 1);
        var parts = new List<StylePart>();
        void Add(bool applies, string name, bool isWholeRow, bool isWholeColumn)
        {
            if (applies && style?.Element(Ns.A + name) is { } node)
            {
                parts.Add(new StylePart(node, isWholeRow, isWholeColumn));
            }
        }

        Add(isRow && hasHead && cell.Row == 0, "firstRow", true, false);
        Add(isRow && properties.Flag("lastRow") && cell.Row == rows - 1, "lastRow", true, false);
        Add(isColumn && hasStart && cell.Column == 0, "firstCol", false, true);
        Add(isColumn && properties.Flag("lastCol") && cell.Column == columns - 1, "lastCol", false, true);
        Add(properties.Flag("bandRow") && row >= 0, row % 2 == 0 ? "band1H" : "band2H", true, false);
        Add(properties.Flag("bandCol") && column >= 0, column % 2 == 0 ? "band1V" : "band2V", false, true);
        Add(true, "wholeTbl", false, false);
        return parts;
    }

    /// <summary>Bricht den Text der Zelle um und ermittelt so ihre Mindesthöhe.</summary>
    private void Prepare(Cell cell, float width)
    {
        float Margin(string name, long fallback) => Math.Clamp(cell.Properties.Long(name, fallback) / EmuPerPoint, 0, 1000);
        cell.Inset = new SKRect(Margin("marL", 91_440), Margin("marT", 45_720), Margin("marR", 91_440), Margin("marB", 45_720));
        if (cell.Node.Element(Ns.A + "txBody") is not { } body)
        {
            return;
        }

        var lists = new[] { body.Element(Ns.A + "lstStyle") }.Concat(cell.Parts.Select(part => TextStyle.Defaults(part.Node.Element(Ns.A + "tcTxStyle")))).Append(texts).OfType<XElement>().ToList();
        cell.IsTurned = cell.Properties?.Get("vert") is "vert" or "vert270" or "eaVert";
        cell.Text = new TextFlow(fonts, body, new TextStyle(sheet.Theme, lists, slide), cell.IsTurned ? float.PositiveInfinity : width - cell.Inset.Left - cell.Inset.Right);
        if (cell.Text.Broken is { } word && word.Share < (Broken?.Share ?? 1))
        {
            Broken = word;
        }

        cell.Needed = (cell.IsTurned ? cell.Text.Width : cell.Text.Height) + cell.Inset.Top + cell.Inset.Bottom;
    }

    private void Fill(SKRect area, XElement? fill, SKColor? own = null)
    {
        using var builder = new SKPathBuilder();
        builder.AddRect(area);
        using var path = builder.Detach();
        brush.Fill(path, fill, area, sheet.Theme, own is null ? sheet.Part : sheet.Theme.Part, own);
    }

    private void Fill(Cell cell)
    {
        if (Brush.FillIn(cell.Properties) is { } own)
        {
            Fill(cell.Area, own);
            return;
        }

        var style = cell.Parts.Select(part => part.Node.Element(Ns.A + "tcStyle")).FirstOrDefault(node => node?.Element(Ns.A + "fill") is not null || node?.Element(Ns.A + "fillRef") is not null);
        if (style?.Element(Ns.A + "fillRef") is { } reference)
        {
            Fill(cell.Area, sheet.Theme.Fill(reference.Int("idx")), sheet.Theme.Color(reference));
        }
        else
        {
            Fill(cell.Area, Brush.FillIn(style?.Element(Ns.A + "fill")));
        }
    }

    private void Borders(Cell cell, int rows, int columns)
    {
        var area = cell.Area;
        var (isTop, isBottom, isLeft, isRight) = (cell.Row == 0, cell.Row + cell.Rows == rows, cell.Column == 0, cell.Column + cell.Columns == columns);
        Border("lnT", "top", "insideH", isTop, part => part.IsWholeRow, new SKPoint(area.Left, area.Top), new SKPoint(area.Right, area.Top));
        Border("lnB", "bottom", "insideH", isBottom, part => part.IsWholeRow, new SKPoint(area.Left, area.Bottom), new SKPoint(area.Right, area.Bottom));
        Border("lnL", "left", "insideV", isLeft, part => part.IsWholeColumn, new SKPoint(area.Left, area.Top), new SKPoint(area.Left, area.Bottom));
        Border("lnR", "right", "insideV", isRight, part => part.IsWholeColumn, new SKPoint(area.Right, area.Top), new SKPoint(area.Right, area.Bottom));

        void Border(string own, string outside, string inside, bool isEdge, Func<StylePart, bool> endsHere, SKPoint from, SKPoint to)
        {
            var line = cell.Properties?.Element(Ns.A + own);
            var color = (SKColor?)null;
            if (line is null || Brush.FillIn(line) is null)
            {
                var side = cell.Parts.Select(part => part.Node.Element(Ns.A + "tcStyle")?.Element(Ns.A + "tcBdr")?.Element(Ns.A + (isEdge || endsHere(part) ? outside : inside)))
                    .FirstOrDefault(node => node is not null);
                var reference = side?.Element(Ns.A + "lnRef");
                line = side?.Element(Ns.A + "ln") ?? (reference is null ? null : sheet.Theme.Line(reference.Int("idx")));
                color = sheet.Theme.Color(reference);
            }

            using var paint = line is null ? null : Brush.Line([line], sheet.Theme, color);
            if (paint is not null)
            {
                brush.Canvas.DrawLine(from, to, paint);
            }
        }
    }

    private void Text(Cell cell)
    {
        if (cell.Text is not { IsEmpty: false } text)
        {
            return;
        }

        var (area, inset) = (cell.Area, cell.Inset);
        var free = area.Height - inset.Top - inset.Bottom - text.Height;
        var shift = cell.Properties?.Get("anchor") switch { "ctr" => free / 2, "b" => free, _ => 0 };
        using var _ = new SKAutoCanvasRestore(brush.Canvas);
        if (cell.IsTurned)
        {
            brush.Canvas.Translate(area.MidX, area.MidY);
            brush.Canvas.RotateDegrees(cell.Properties?.Get("vert") == "vert270" ? 270 : 90);
            text.Draw(brush.Canvas, new SKRect((-area.Height / 2) + inset.Bottom, -text.Height / 2, (area.Height / 2) - inset.Top, text.Height / 2));
            return;
        }

        text.Draw(brush.Canvas, new SKRect(area.Left + inset.Left, area.Top + inset.Top + Math.Max(shift, 0), area.Right - inset.Right, area.Bottom));
    }

    /// <summary>Teil der Formatvorlage. Kopfzeile und Bänder enden an jeder Zeile, eine erste Spalte an jeder Spalte.</summary>
    private sealed record StylePart(XElement Node, bool IsWholeRow, bool IsWholeColumn);

    private sealed class Cell(XElement node, int row, int column, int rows, int columns)
    {
        public XElement Node => node;

        public XElement? Properties { get; } = node.Element(Ns.A + "tcPr");

        public int Row => row;

        public int Column => column;

        public int Rows => rows;

        public int Columns => columns;

        public List<StylePart> Parts { get; set; } = [];

        public SKRect Area { get; set; }

        /// <summary>Innenabstände, nicht Koordinaten.</summary>
        public SKRect Inset { get; set; }

        public TextFlow? Text { get; set; }

        public bool IsTurned { get; set; }

        /// <summary>Höhe, die der Text mindestens braucht.</summary>
        public float Needed { get; set; }
    }
}

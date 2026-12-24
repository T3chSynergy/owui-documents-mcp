using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>
/// Ergänzt Formate in styles.xml. Jedes neue Format geht von einem vorhandenen aus, damit das Aussehen einer Vorlage
/// erhalten bleibt.
/// </summary>
internal sealed class CellStyles
{
    private static readonly string[] FontOrder =
        ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];

    private static readonly string[] SheetOrder =
        ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];

    private readonly XElement _root;
    private readonly List<XElement> _formats;
    private readonly Dictionary<(int Base, string? Format, string? Look), int> _cache = [];

    public CellStyles(XElement root)
    {
        _root = root;
        _formats = [.. Container("cellXfs").Elements()];
        if (_formats.Count == 0)
        {
            AddFormat(new XElement(Ns.S + "xf"));
        }
    }

    private XElement Container(string name) => _root.Ensure(Ns.S + name, SheetOrder);

    private int Add(string container, XElement node)
    {
        var parent = Container(container);
        parent.Add(node);
        var count = parent.Elements().Count();
        parent.Set("count", count);
        return count - 1;
    }

    private int AddFormat(XElement format)
    {
        _formats.Add(format);
        var parent = Container("cellXfs");
        parent.Add(format);
        parent.Set("count", _formats.Count);
        return _formats.Count - 1;
    }

    public string NumberFormat(int style)
    {
        var number = style < _formats.Count ? _formats[style].Int("numFmtId") : 0;
        return _root.Element(Ns.S + "numFmts")?.Elements().FirstOrDefault(node => node.Int("numFmtId") == number)?.Get("formatCode")
            ?? NumberFormats.BuiltIn.GetValueOrDefault(number, "General");
    }

    /// <summary>Datum in der Sprache des Excel-Benutzers: Format 14 ohne und 22 mit Uhrzeit.</summary>
    public int DeriveDate(int style, bool hasTime) => Derive(style, hasTime ? "#22" : "#14", null);

    /// <summary>Ein Format wie das bisherige, aber mit anderem Zahlenformat oder Aussehen.</summary>
    public int Derive(int style, string? numberFormat, string? look)
    {
        if (_cache.TryGetValue((style, numberFormat, look), out var known))
        {
            return known;
        }

        var format = new XElement(_formats[style < _formats.Count ? style : 0]);
        if (numberFormat is not null)
        {
            format.Set("numFmtId", NumberFormatId(numberFormat));
            format.Set("applyNumberFormat", 1);
        }

        switch (look)
        {
            case "header":
                Font(format, Mark("b"), Color("theme", "0"));
                Fill(format, new XAttribute("theme", 4), new XAttribute("tint", "-0.249977111117893"));
                var alignment = format.Ensure(Ns.S + "alignment", ["alignment", "protection", "extLst"]);
                alignment.Set("vertical", "center");
                alignment.Set("wrapText", 1);
                format.Set("applyAlignment", 1);
                break;
            case "title":
                Font(format, Mark("b"), new XElement(Ns.S + "sz", new XAttribute("val", 14)));
                break;
            case "total":
                Font(format, Mark("b"));
                XElement Side(string name, string? line) => new(
                    Ns.S + name, line is null ? null : new XAttribute("style", line), line is null ? null : new XElement(Ns.S + "color", new XAttribute("auto", 1)));
                format.Set("borderId", Add("borders", new XElement(
                    Ns.S + "border", Side("left", null), Side("right", null), Side("top", "thin"), Side("bottom", "double"), Side("diagonal", null))));
                format.Set("applyBorder", 1);
                break;
            case "input":
                Font(format, Color("rgb", "FF0000FF"));
                Fill(format, new XAttribute("rgb", "FFFFF9DB"));
                break;
            case "note":
                Font(format, Mark("i"), Color("rgb", "FF6B7280"));
                break;
            case "bold":
                Font(format, Mark("b"));
                break;
        }

        return _cache[(style, numberFormat, look)] = AddFormat(format);
    }

    private static XElement Mark(string name) => new(Ns.S + name);

    private static XElement Color(string kind, string value) => new(Ns.S + "color", new XAttribute(kind, value));

    private void Font(XElement format, params XElement[] changes)
    {
        var fonts = Container("fonts").Elements().ToList();
        var font = new XElement(fonts.ElementAtOrDefault(format.Int("fontId")) ?? new XElement(Ns.S + "font"));
        foreach (var change in changes)
        {
            font.Elements(change.Name).Remove();
            font.Place(change, FontOrder);
        }

        format.Set("fontId", Add("fonts", font));
        format.Set("applyFont", 1);
    }

    private void Fill(XElement format, params XAttribute[] color)
    {
        format.Set("fillId", Add("fills", new XElement(
            Ns.S + "fill", new XElement(Ns.S + "patternFill", new XAttribute("patternType", "solid"), new XElement(Ns.S + "fgColor", color)))));
        format.Set("applyFill", 1);
    }

    private int NumberFormatId(string code)
    {
        if (code.StartsWith('#') && int.TryParse(code[1..], out var number) && number is 14 or 22)
        {
            return number;
        }

        foreach (var (id, known) in NumberFormats.BuiltIn)
        {
            if (known == code)
            {
                return id;
            }
        }

        var formats = Container("numFmts");
        if (formats.Elements().FirstOrDefault(node => node.Get("formatCode") == code) is { } found)
        {
            return found.Int("numFmtId");
        }

        var next = formats.Elements().Select(node => node.Int("numFmtId")).Append(163).Max() + 1;
        Add("numFmts", new XElement(Ns.S + "numFmt", new XAttribute("numFmtId", next), new XAttribute("formatCode", code)));
        return next;
    }
}

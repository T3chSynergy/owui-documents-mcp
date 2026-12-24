using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Text eines Absatzes, in dem Formate, Links, Felder, Notizen, Bilder und Änderungen markiert sind.</summary>
internal sealed class ParagraphReader(Package package, string part)
{
    private const double EmuPerCm = 360_000;

    private static readonly XNamespace W = Ns.W;

    private readonly StringBuilder _out = new();
    private readonly Stack<Field> _fields = new();

    private sealed class Field
    {
        public bool HasResult { get; set; }

        public StringBuilder Instruction { get; } = new();

        public StringBuilder Result { get; } = new();
    }

    public string Read(XElement paragraph)
    {
        Walk(paragraph);
        Flush();
        // Felder, die erst in einem späteren Absatz enden, etwa ein Inhaltsverzeichnis.
        foreach (var field in _fields.Reverse())
        {
            _out.Append(field.Result.Length > 0 ? field.Result : $"{{{field.Instruction.ToString().Trim()}}}");
        }

        return _out.ToString();
    }

    private StringBuilder Target => _fields.TryPeek(out var open) ? open.HasResult ? open.Result : open.Instruction : _out;

    private void Emit(string text)
    {
        if (text.Length > 0)
        {
            Flush(text[0]);
            Target.Append(text);
        }
    }

    private readonly MarkedText _text = new();

    private void Write(string text, string look) => _text.Write(text, look);

    /// <summary>Schreibt den gesammelten Text mit seinen Auszeichnungen.</summary>
    /// <param name="next">Das Zeichen danach.</param>
    private void Flush(char next = ' ')
    {
        // Ein echter Umbruch wäre für das Modell nicht von einem neuen Absatz zu unterscheiden.
        Target.Append(_text.Take(Target.Length > 0 ? Target[^1] : ' ', next).Replace("\n", "<br>", StringComparison.Ordinal));
    }

    /// <summary>Fett, kursiv und durchgestrichen als Buchstaben b, i und s.</summary>
    public static string Look(XElement run) =>
        string.Concat(new[] { "b", "i", "strike" }.Where(name => Has(run.Element(W + "rPr"), name)).Select(name => name[0]));

    private void Walk(XElement node)
    {
        foreach (var child in node.Elements())
        {
            if (child.Name.Namespace == Ns.M)
            {
                Emit($"[formula: {child.Descendants(Ns.M + "t").TextOf()}]");
                continue;
            }

            if (child.Name.Namespace != W)
            {
                continue;
            }

            switch (child.Name.LocalName)
            {
                case "r":
                    Run(child);
                    break;
                case "hyperlink":
                    var target = package.Relation(part, child.Get(Ns.R + "id"))?.Target ?? $"#{child.Get(W + "anchor")}";
                    target = target.AsSpan().IndexOfAny(" ()\\") >= 0 ? $"<{target}>" : target;
                    if (IsEntry(child))
                    {
                        Emit($"[{string.Concat(child.Descendants().Where(text => text.Name == W + "t" || text.Name == W + "tab").Select(text => text.Name == W + "tab" ? " " : text.Value))}]({target})");
                    }
                    else
                    {
                        Emit("[");
                        Walk(child);
                        Emit($"]({target})");
                    }

                    break;
                case "ins" or "moveTo":
                    Emit("[+");
                    Walk(child);
                    Emit("+]");
                    break;
                case "del" or "moveFrom":
                    Emit($"[-{child.Descendants().Where(text => text.Name == W + "delText" || text.Name == W + "t").TextOf()}-]");
                    break;
                case "fldSimple":
                    Emit($"{{{child.Get(W + "instr")?.Trim()}: {WordParts.PlainText(child)}}}");
                    break;
                case "commentRangeStart":
                    Emit($"⟦comment {child.Get(W + "id")}: ");
                    break;
                case "commentRangeEnd":
                    Emit("⟧");
                    break;
                // dir und bdo legen die Schreibrichtung fest, etwa bei arabischem Text.
                case "sdt" or "sdtContent" or "smartTag" or "customXml" or "dir" or "bdo":
                    Walk(child);
                    break;
            }
        }
    }

    /// <summary>Ein Eintrag im Inhaltsverzeichnis: ein Link, in dem die Seitenzahl als Feld steht.</summary>
    public static bool IsEntry(XElement hyperlink) => hyperlink.Descendants(W + "fldChar").Any();

    private void Run(XElement run)
    {
        var look = Look(run);
        foreach (var child in run.Elements())
        {
            switch (child.Name.LocalName)
            {
                case "t" when child.Value.Length > 0:
                    Write(child.Value.Replace('\n', ' '), look);
                    break;
                case "tab":
                    Write("\t", look);
                    break;
                case "br" when child.Get(W + "type") == "page":
                    Emit("[page break]");
                    break;
                case "br" or "cr":
                    Write("\n", look);
                    break;
                case "noBreakHyphen":
                    Write("-", look);
                    break;
                case "fldChar":
                    FieldPart(child.Get(W + "fldCharType"));
                    break;
                case "instrText":
                    Emit(child.Value);
                    break;
                case "footnoteReference":
                    Emit($"[^{child.Get(W + "id")}]");
                    break;
                case "endnoteReference":
                    Emit($"[^e{child.Get(W + "id")}]");
                    break;
                case "ruby":
                    Emit($"{RubyText(child, "rubyBase")}({RubyText(child, "rt")})");
                    break;
                case "drawing" or "pict" or "object":
                    Emit(Drawing(child));
                    break;
                case "AlternateContent" when child.Element(Ns.Mc + "Choice") is { } choice:
                    Emit(Drawing(choice));
                    break;
            }
        }
    }

    /// <summary>Grundtext oder Lautschrift eines asiatischen Zeichens.</summary>
    private static string RubyText(XElement ruby, string name) =>
        ruby.Elements(W + name).Descendants(W + "t").TextOf();

    private void FieldPart(string? kind)
    {
        Flush();
        if (kind == "begin")
        {
            _fields.Push(new Field());
        }
        else if (kind == "separate" && _fields.TryPeek(out var open))
        {
            open.HasResult = true;
        }
        else if (kind == "end" && _fields.TryPop(out var field))
        {
            Emit($"{{{field.Instruction.ToString().Trim()}{(field.Result.Length > 0 ? ": " + field.Result : "")}}}");
        }
    }

    /// <summary>Ob ein Zeichenformat wie fett eingeschaltet ist.</summary>
    public static bool Has(XElement? properties, string name) =>
        properties?.Element(W + name) is { } node && node.Get(W + "val") is not ("0" or "false" or "none" or "off");

    /// <summary>Beschreibt ein Bild, Diagramm oder Textfeld. Mit dem Dateinamen am Ende kann sich das Modell ein Bild ansehen.</summary>
    private string Drawing(XElement node)
    {
        var images = string.Concat(Media.NamesIn(package, part, node).Select(image => $", {image}"));
        // Formen in einer Zeichenfläche haben statt eines Textfelds eigenen Text wie in PowerPoint.
        var boxes = node.Descendants(W + "txbxContent")
            .Select(box => string.Join(" / ", box.Descendants(W + "p").Select(WordParts.PlainText).Where(text => text.Length > 0)))
            .Concat(node.Descendants(Ns.A + "p").Select(paragraph => paragraph.Descendants(Ns.A + "t").TextOf()))
            .Where(text => text.Length > 0).ToList();
        if (boxes.Count > 0)
        {
            return $"[text box: {string.Join("; ", boxes)}{images}]";
        }

        var properties = node.Descendants(Ns.Wp + "docPr").FirstOrDefault();
        var name = properties?.Get("descr") is { Length: > 0 } description ? string.Join(' ', description.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) : properties?.Get("name") ?? "";
        var size = node.Descendants(Ns.Wp + "extent").FirstOrDefault() is { } extent
            ? string.Create(CultureInfo.InvariantCulture, $", {extent.Long("cx") / EmuPerCm:0.0} × {extent.Long("cy") / EmuPerCm:0.0} cm")
            : "";
        var isChart = node.Descendants(Ns.A + "graphicData").Any(data => data.Get("uri")?.Contains("drawingml/2006/chart", StringComparison.Ordinal) == true);
        var kind = isChart ? "chart" : node.Descendants(Ns.Dgm + "relIds").Any() ? "SmartArt" : "image";
        return $"[{kind}: {name}{size}{images}]";
    }
}

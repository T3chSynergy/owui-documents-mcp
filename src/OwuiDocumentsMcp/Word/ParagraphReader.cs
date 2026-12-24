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

    // Office zerlegt Text beliebig in Abschnitte. Benachbarte mit demselben Aussehen lesen sich als einer.
    private readonly StringBuilder _text = new();
    private readonly List<(int Start, string Look)> _looks = [];
    private readonly List<string> _signs = []; // Das eigene Aussehen jedes Zeichens.

    private void Write(string text, string look)
    {
        if (_looks.Count == 0)
        {
            _looks.Add((_text.Length, look));
        }
        else if (look != _looks[^1].Look && text.Any(char.IsLetterOrDigit))
        {
            // Leerzeichen und Satzzeichen übernehmen das Aussehen des Wortes daneben.
            var start = _looks[^1].Start;
            if (Enumerable.Range(start, _text.Length - start).Any(index => char.IsLetterOrDigit(_text[index])))
            {
                _looks.Add((_text.Length, look));
            }
            else
            {
                _looks[^1] = (start, look);
            }
        }

        _text.Append(text);
        _signs.AddRange(Enumerable.Repeat(look, text.Length));
    }

    /// <summary>Schreibt den gesammelten Text mit seinen Auszeichnungen.</summary>
    /// <param name="next">Das Zeichen danach.</param>
    private void Flush(char next = ' ')
    {
        var text = _text.ToString();
        var marks = Marks(text, Target.Length > 0 ? Target[^1] : ' ', next);
        _text.Clear();
        _looks.Clear();
        _signs.Clear();
        var place = 0;
        foreach (var (at, mark) in marks)
        {
            Append(text[place..at]);
            Target.Append(mark);
            place = at;
        }

        Append(text[place..]);

        // Ein echter Umbruch wäre für das Modell nicht von einem neuen Absatz zu unterscheiden.
        void Append(string part) => Target.Append(part.Replace("\n", "<br>", StringComparison.Ordinal));
    }

    /// <summary>Die Sternchen und Tilden für fetten, kursiven und durchgestrichenen Text, richtig ineinander geschachtelt.</summary>
    private List<(int At, string Mark)> Marks(string text, char before, char next)
    {
        var spans = new List<(int Start, int End, char Sign)>();
        foreach (var sign in "bis")
        {
            for (var index = 0; index < _looks.Count; index++)
            {
                if (_looks[index].Look.Contains(sign))
                {
                    var start = _looks[index].Start;
                    while (index + 1 < _looks.Count && _looks[index + 1].Look.Contains(sign))
                    {
                        index++;
                    }

                    Add(start, index + 1 < _looks.Count ? _looks[index + 1].Start : text.Length, sign);
                }
            }
        }

        // Was sich nur teilweise überdeckt, wird an der Grenze geteilt.
        for (var index = 0; index < spans.Count; index++)
        {
            var (start, end, sign) = spans[index];
            if (spans.Find(other => other.Start < start && other.End > start && other.End < end) is { End: > 0 } other)
            {
                spans.RemoveAt(index);
                Add(start, other.End, sign);
                Add(other.End, end, sign);
                index = -1;
            }
        }

        // Endet mitten im Wort eine Auszeichnung und beginnt eine andere, wären die Sternchen nicht zu unterscheiden.
        spans.RemoveAll(span => span.Sign != 's' && spans.Exists(other => other.End == span.Start && other.Sign != 's'));
        return [.. spans.Select(span => (At: span.End, IsStart: false, span.Sign, Other: span.Start, Size: span.End - span.Start))
            .Concat(spans.Select(span => (At: span.Start, IsStart: true, span.Sign, Other: span.End, Size: span.Start - span.End)))
            .OrderBy(entry => entry.At).ThenBy(entry => entry.IsStart).ThenBy(entry => entry.Size).ThenBy(entry => entry.IsStart ? entry.Sign : -entry.Sign)
            .Select(entry => (entry.At, entry.Sign switch { 'b' => "**", 'i' => "*", _ => "~~" }))];

        // In Markdown stehen Sternchen direkt am Wort. Ein Satzzeichen dazwischen geht nur, wenn außen Leerraum folgt.
        void Add(int start, int end, char sign)
        {
            while (start < end && !_signs[start].Contains(sign) && !char.IsLetterOrDigit(text[start]))
            {
                start++;
            }

            while (end > start && !_signs[end - 1].Contains(sign) && !char.IsLetterOrDigit(text[end - 1]))
            {
                end--;
            }

            while (start < end && (char.IsWhiteSpace(text[start]) || (!char.IsLetterOrDigit(text[start]) && char.IsLetterOrDigit(start > 0 ? text[start - 1] : before))))
            {
                start++;
            }

            while (end > start && (char.IsWhiteSpace(text[end - 1]) || (!char.IsLetterOrDigit(text[end - 1]) && char.IsLetterOrDigit(end < text.Length ? text[end] : next))))
            {
                end--;
            }

            if (text[start..end].Any(char.IsLetterOrDigit))
            {
                spans.Add((start, end, sign));
            }
        }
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
        return $"[{(isChart ? "chart" : "image")}: {name}{size}{images}]";
    }
}

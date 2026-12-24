using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Markdig.Syntax.Inlines;
using OwuiDocumentsMcp.Word;

namespace OwuiDocumentsMcp.Office;

/// <summary>Schreibt Text in Absätze von PowerPoint-Formen und SmartArt.</summary>
internal sealed partial class DrawingText(Package package, string part, string language)
{
    /// <summary>Steht für einen Zeilenumbruch, den read_pptx als " / " zeigt.</summary>
    private const string Break = " / ";

    private static readonly XNamespace A = Ns.A;

    /// <summary>Ein Wort, dessen Teile verschieden aussehen können, oder etwas Festes wie ein Feld.</summary>
    private sealed record Piece(string Text, List<(string Text, XElement? Look)> Parts, XElement? Fixed = null)
    {
        public XElement? Look => Parts.Count > 0 ? Parts[0].Look : null;
    }

    // Lesen

    /// <summary>Text eines Absatzes mit Auszeichnung, so wie ihn das Modell sieht.</summary>
    public static string Read(Package package, string part, XElement paragraph)
    {
        var (text, marked, target) = (new StringBuilder(), new MarkedText(), (string?)null);
        foreach (var node in paragraph.Elements())
        {
            switch (node.Name.LocalName)
            {
                case "r":
                    var properties = node.Element(A + "rPr");
                    var link = package.Relation(part, properties?.Element(A + "hlinkClick")?.Get(Ns.R + "id")) is { IsExternal: true } relation ? relation.Target : null;
                    if (link != target)
                    {
                        Flush(link is null ? ' ' : '[');
                        text.Append(link is null ? "" : "[");
                        target = link;
                    }

                    marked.Write((node.Element(A + "t")?.Value ?? "").Replace('\n', ' '), LookOf(properties));
                    break;
                case "br":
                    Flush(' ');
                    target = null;
                    text.Append(" / ");
                    break;
                case "fld":
                    Flush('{');
                    target = null;
                    text.Append(CultureInfo.InvariantCulture, $"{{{node.Get("type") ?? "field"}: {node.Element(A + "t")?.Value}}}");
                    break;
            }
        }

        Flush(' ');
        return text.ToString();

        void Flush(char next)
        {
            text.Append(marked.Take(text.Length > 0 ? text[^1] : ' ', target is null ? next : ']'));
            text.Append(target is null ? "" : $"]({target})");
        }
    }

    /// <summary>Fett, kursiv und durchgestrichen als Buchstaben b, i und s.</summary>
    public static string LookOf(XElement? properties) =>
        $"{(properties.Flag("b") ? "b" : "")}{(properties.Flag("i") ? "i" : "")}{(properties?.Get("strike") is null or "noStrike" ? "" : "s")}";

    // Neuer Text

    private readonly record struct Look(bool Bold, bool Italic, bool Strike, string? Link);

    /// <summary>Hängt Text mit Auszeichnung wie **fett** an einen Absatz an.</summary>
    public void Runs(XElement paragraph, string text, int? size = null) => Inline(paragraph, MarkdownText.ParseLine(Xml.Clean(text)), default, size);

    private void Inline(XElement paragraph, ContainerInline? container, Look look, int? size)
    {
        void Add(string text, Look with, bool isCode = false)
        {
            if (text.Length == 0)
            {
                return;
            }

            paragraph.Add(new XElement(
                A + "r",
                new XElement(
                    A + "rPr",
                    new XAttribute("lang", language),
                    size is null ? null : new XAttribute("sz", size * 100),
                    with.Bold ? new XAttribute("b", 1) : null,
                    with.Italic ? new XAttribute("i", 1) : null,
                    with.Strike ? new XAttribute("strike", "sngStrike") : null,
                    isCode ? new XElement(A + "latin", new XAttribute("typeface", "Consolas")) : null,
                    MarkdownText.IsLinkTarget(with.Link)
                        ? new XElement(A + "hlinkClick", new XAttribute(Ns.R + "id", package.RelateExternal(part, "hyperlink", with.Link!)))
                        : null),
                new XElement(A + "t", text)));
        }

        foreach (var node in container ?? Enumerable.Empty<Inline>())
        {
            switch (node)
            {
                case LiteralInline literal:
                    Add(literal.Content.ToString(), look);
                    break;
                case CodeInline code:
                    Add(code.Content, look, isCode: true);
                    break;
                case HtmlEntityInline entity:
                    Add(entity.Transcoded.ToString(), look);
                    break;
                case AutolinkInline link:
                    Add(link.Url, look with { Link = link.IsEmail ? "mailto:" + link.Url : link.Url });
                    break;
                case HtmlInline html when LineBreakTag().IsMatch(html.Tag):
                    paragraph.Add(new XElement(A + "br", size is null ? null : new XElement(A + "rPr", new XAttribute("sz", size * 100))));
                    break;
                case HtmlInline html:
                    Add(html.Tag, look);
                    break;
                case EmphasisInline { DelimiterChar: '~' } strike:
                    Inline(paragraph, strike, look with { Strike = true }, size);
                    break;
                case EmphasisInline emphasis:
                    Inline(paragraph, emphasis, emphasis.DelimiterCount == 2 ? look with { Bold = true } : look with { Italic = true }, size);
                    break;
                case LinkInline link:
                    Inline(paragraph, link, link.IsImage ? look : look with { Link = link.Url }, size);
                    break;
                case ContainerInline inner:
                    Inline(paragraph, inner, look, size);
                    break;
            }
        }
    }

    // Geänderter Text

    public static bool HasText(XElement paragraph) => Words(paragraph).Exists(word => !string.IsNullOrWhiteSpace(word.Text));

    /// <summary>Leert einen Absatz. Seine Schrift merkt er sich.</summary>
    public static void Clear(XElement paragraph)
    {
        var look = paragraph.Elements(A + "r").Select(run => run.Element(A + "rPr")).FirstOrDefault(node => node is not null);
        paragraph.Elements().Where(node => node.Name.LocalName is not ("pPr" or "endParaRPr")).Remove();
        if (look is not null && paragraph.Element(A + "endParaRPr") is null)
        {
            paragraph.Add(new XElement(A + "endParaRPr", look.Attributes(), look.Elements().Where(node => !IsLink(node))));
        }
    }

    /// <summary>Alles, was read_pptx von einem Absatz zeigt. Unbekanntes hat keinen Text und bleibt stehen.</summary>
    private static List<Piece> Words(XElement paragraph)
    {
        var pieces = new List<Piece>();
        var runs = new List<(string Text, XElement? Look)>();
        foreach (var node in paragraph.Elements())
        {
            switch (node.Name.LocalName)
            {
                case "r":
                    runs.Add(((node.Element(A + "t")?.Value ?? "").Replace('\n', ' '), node.Element(A + "rPr")));
                    break;
                case "br":
                    AddFixed(Break, node);
                    break;
                case "fld":
                    AddFixed($"{{{node.Get("type") ?? "field"}: {node.Element(A + "t")?.Value}}}", node);
                    break;
                case not ("pPr" or "endParaRPr"):
                    AddFixed("", node);
                    break;
            }
        }

        Flush();
        return pieces;

        void AddFixed(string text, XElement node)
        {
            Flush();
            pieces.Add(new Piece(text, [], node));
        }

        // Ein Wort kann auf mehrere Abschnitte verteilt sein, etwa mit einem farbigen Anfangsbuchstaben.
        void Flush()
        {
            var (index, offset) = (0, 0);
            foreach (var word in Split(string.Concat(runs.Select(run => run.Text))))
            {
                var parts = new List<(string Text, XElement? Look)>();
                for (var open = word.Length; open > 0;)
                {
                    var (text, look) = runs[index];
                    var length = Math.Min(open, text.Length - offset);
                    if (length > 0)
                    {
                        parts.Add((text.Substring(offset, length), look));
                    }

                    open -= length;
                    offset += length;
                    if (offset == text.Length)
                    {
                        (index, offset) = (index + 1, 0);
                    }
                }

                pieces.Add(new Piece(word, parts));
            }

            runs.Clear();
        }
    }

    private static IEnumerable<string> Split(string text)
    {
        var place = 0;
        foreach (var match in Field().Matches(text).Cast<Match>())
        {
            foreach (var word in TextChanges.Split(text[place..match.Index]))
            {
                yield return word;
            }

            yield return match.Value;
            place = match.Index + match.Length;
        }

        foreach (var word in TextChanges.Split(text[place..]))
        {
            yield return word;
        }
    }

    /// <summary>Bringt mehrere Absätze hintereinander auf neue Texte. Fehlende kommen dazu, überzählige fallen weg.</summary>
    public void Write(List<XElement> paragraphs, List<string> texts)
    {
        for (var index = 0; index < texts.Count; index++)
        {
            if (index == paragraphs.Count)
            {
                paragraphs.Add(new XElement(paragraphs[^1]));
                paragraphs[^2].AddAfterSelf(paragraphs[^1]);
            }

            if (texts[index].Length == 0)
            {
                Clear(paragraphs[index]);
            }
            else
            {
                Rewrite(paragraphs[index], texts[index]);
            }
        }

        paragraphs.Skip(texts.Count).ToList().ForEach(paragraph => paragraph.Remove());
    }

    /// <summary>Gibt einem Absatz neuen Text. Was gleich bleibt, behält sein Aussehen.</summary>
    public void Rewrite(XElement paragraph, string line)
    {
        var old = Words(paragraph);
        var draft = new XElement(A + "p");
        // Zeigte der alte Text Umbrüche als " / ", meint das Modell damit auch im neuen Text Umbrüche.
        var hasBreaks = old.Exists(piece => piece.Fixed?.Name == A + "br");
        var plain = paragraph.Elements(A + "r").Where(run => LinkOf(run.Element(A + "rPr")) is null).Select(run => run.Element(A + "t")).OfType<XElement>().TextOf();
        var text = MarkdownText.KeepSigns(line, [plain]);
        Runs(draft, hasBreaks ? BreakSign().Replace($" {text} ", "<br>").Trim() : text);
        var now = Words(draft);
        var seen = old.Where(piece => piece.Text.Length > 0).ToList();
        if (seen.Count > 0 && now.Count > 0)
        {
            // Leerraum am Rand geht im Aufruf leicht verloren.
            if (string.IsNullOrWhiteSpace(seen[0].Text) && !string.IsNullOrWhiteSpace(now[0].Text))
            {
                now.Insert(0, seen[0] with { Fixed = null });
            }

            if (seen.Count > 1 && string.IsNullOrWhiteSpace(seen[^1].Text) && !string.IsNullOrWhiteSpace(now[^1].Text))
            {
                now.Add(seen[^1] with { Fixed = null });
            }
        }


        // War der ganze Absatz fett und der neue Text hat keine Auszeichnung, dann bleibt er fett.
        var words = old.Where(piece => piece.Fixed is null && piece.Text.Any(char.IsLetterOrDigit)).ToList();
        var isPlain = draft.Descendants(A + "rPr").All(look => !look.Flag("b") && !look.Flag("i"));
        bool Keeps(string sign) => isPlain && words.Count > 0 && words.TrueForAll(piece => piece.Parts.TrueForAll(part => part.Look.Flag(sign)));
        var (bold, italic) = (Keeps("b"), Keeps("i"));

        var result = new List<XElement>();
        var (left, right) = (0, 0);
        void Unknown(int from, int to) => result.AddRange(old[from..to].Where(piece => piece.Text.Length == 0).Select(piece => piece.Fixed!));
        void Add(string text, XElement? look)
        {
            if (result.Count > 0 && result[^1].Name == A + "r" && XNode.DeepEquals(result[^1].Element(A + "rPr"), look))
            {
                result[^1].Element(A + "t")!.Value += text;
            }
            else
            {
                result.Add(new XElement(A + "r", look is null ? null : new XElement(look), new XElement(A + "t", text)));
            }
        }

        var places = Enumerable.Range(0, old.Count).Where(index => old[index].Text.Length > 0).ToList();
        void Same(int toOld)
        {
            for (; left < toOld; left++, right++)
            {
                var piece = seen[left];
                Unknown(left == 0 ? 0 : places[left - 1] + 1, places[left]);
                if (piece.Fixed is not null)
                {
                    result.Add(piece.Fixed);
                }
                else
                {
                    piece.Parts.ForEach(part => Add(part.Text, Adapt(part.Text, part.Look, now[right], bold, italic)));
                }
            }
        }

        foreach (var (start, end, newStart, newEnd) in TextChanges.Between([.. seen.Select(ToToken)], [.. now.Select(ToToken)]))
        {
            Same(start);
            var model = seen.Take(end).Skip(start).Concat(seen.Take(start).Reverse()).Concat(seen.Skip(end)).FirstOrDefault(piece => piece.Fixed is null)?.Look ?? paragraph.Element(A + "endParaRPr");
            for (; right < newEnd; right++)
            {
                if (now[right].Fixed is not null)
                {
                    result.Add(new XElement(A + "br", model is null ? null : new XElement(A + "rPr", model.Attributes(), model.Elements().Where(node => !IsLink(node)))));
                }
                else
                {
                    now[right].Parts.ForEach(part => Add(part.Text, Styled(model, part.Look, bold, italic)));
                }
            }

            for (; left < end; left++)
            {
                Unknown(left == 0 ? 0 : places[left - 1] + 1, places[left]);
            }
        }

        Same(seen.Count);
        Unknown(places.Count == 0 ? 0 : places[^1] + 1, old.Count);
        var links = paragraph.Descendants().Where(IsLink).Select(node => node.Get(Ns.R + "id")).OfType<string>().ToList();
        paragraph.Elements().Where(node => node.Name.LocalName is not ("pPr" or "endParaRPr")).ToList().ForEach(node => node.Remove());
        if (paragraph.Element(A + "endParaRPr") is { } last)
        {
            last.AddBeforeSelf(result);
        }
        else
        {
            paragraph.Add(result);
        }

        _links.UnionWith(links);
        _links.UnionWith(draft.Descendants().Where(IsLink).Select(node => node.Get(Ns.R + "id")).OfType<string>());

        static Token ToToken(Piece piece) => new(piece.Text, "", Field().IsMatch(piece.Text));
    }

    private readonly HashSet<string> _links = [];

    /// <summary>Löst Links, die nach allen Änderungen niemand mehr verwendet.</summary>
    public void DropUnusedLinks()
    {
        foreach (var id in _links)
        {
            Pictures.DropIfUnused(package, part, id);
        }
    }

    // Aussehen

    private static bool IsLink(XElement node) => node.Name.LocalName.StartsWith("hlink", StringComparison.Ordinal) && node.Name.Namespace == A;

    private string? LinkOf(XElement? look) =>
        package.Relation(part, look?.Element(A + "hlinkClick")?.Get(Ns.R + "id")) is { IsExternal: true } link ? link.Target : null;

    /// <summary>Ein Wort, das bleibt, ändert sich nur, wenn das Modell es anders auszeichnet als read_pptx es gezeigt hat.</summary>
    private XElement? Adapt(string text, XElement? look, Piece wanted, bool bold, bool italic)
    {
        if (!text.Any(char.IsLetterOrDigit))
        {
            return look;
        }

        var isSame = look.Flag("b") == (bold || wanted.Look.Flag("b")) && look.Flag("i") == (italic || wanted.Look.Flag("i"))
            && LinkOf(look) == LinkOf(wanted.Look) && LookOf(look).Contains('s') == LookOf(wanted.Look).Contains('s');
        return isSame ? look : Styled(look, wanted.Look, bold, italic, keepsJump: true);
    }

    /// <summary>Schrift, Größe und Farbe vom Vorbild, fett, kursiv, durchgestrichen und Link vom neuen Text.</summary>
    private XElement Styled(XElement? model, XElement? wanted, bool bold, bool italic, bool keepsJump = false)
    {
        var look = new XElement(A + "rPr", model?.Attributes(), model?.Elements());
        if (look.Attribute("lang") is null)
        {
            look.SetAttributeValue("lang", language);
        }

        Switch("b", bold || wanted.Flag("b"));
        Switch("i", italic || wanted.Flag("i"));
        if (LookOf(look).Contains('s') != LookOf(wanted).Contains('s'))
        {
            look.Set("strike", wanted?.Get("strike") ?? "noStrike");
        }

        if (!keepsJump || LinkOf(model) is not null)
        {
            look.Elements().Where(IsLink).Remove();
        }

        foreach (var part in wanted?.Elements().Where(node => node.Name.LocalName is "latin" or "hlinkClick") ?? [])
        {
            look.Elements(part.Name).Remove();
            look.Place(new XElement(part), RunOrder);
        }

        return look;

        void Switch(string name, bool isOn)
        {
            if (isOn != look.Flag(name))
            {
                look.Set(name, isOn ? 1 : 0);
            }
        }
    }

    private static readonly string[] RunOrder =
    [
        "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn",
        "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
    ];

    [GeneratedRegex(@"\{[\w-]+: [^{}]*\}")]
    private static partial Regex Field();

    [GeneratedRegex(@"^<\s*br\s*/?>$", RegexOptions.IgnoreCase)]
    private static partial Regex LineBreakTag();

    [GeneratedRegex(@" / ")]
    private static partial Regex BreakSign();
}

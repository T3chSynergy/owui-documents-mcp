using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Word;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Schreibt neuen Text in eine vorhandene Form. Absätze behalten Einzug und Aufzählung, Wörter ihre Schrift und Farbe.
/// </summary>
internal sealed partial class ShapeText(PresentationEditor editor, PresentationEditor.SlideState slide)
{
    /// <summary>Steht für einen Zeilenumbruch, den read_pptx als " / " zeigt.</summary>
    private const string Break = " / ";

    private static readonly XNamespace A = Ns.A;

    /// <summary>Ein Wort, dessen Teile verschieden aussehen können, oder etwas Festes wie ein Feld.</summary>
    private sealed record Piece(string Text, List<(string Text, XElement? Look)> Parts, XElement? Fixed = null)
    {
        public XElement? Look => Parts.Count > 0 ? Parts[0].Look : null;
    }

    public void Write(Shape shape, string text)
    {
        var body = shape.Text!;
        var old = body.Elements(A + "p").ToList();
        var filled = old.Where(paragraph => Words(paragraph).Exists(word => !string.IsNullOrWhiteSpace(word.Text))).ToList();
        var lines = Lines(text, filled.ConvertAll(paragraph => paragraph.Descendants(A + "t").TextOf().Trim()));
        if (filled.Count == 0)
        {
            editor.Write(slide, shape, lines.ConvertAll(entry => entry.Line));
            return;
        }

        var before = editor.HeightOf(slide, shape, ShapeChanges.LinesOf(body));
        if (lines.Count == 0)
        {
            Clear(old[0]);
            old.Skip(1).ToList().ForEach(paragraph => paragraph.Remove());
            return;
        }

        var (oldWords, newWords) = (filled.ConvertAll(paragraph => Count(paragraph.Descendants(A + "t").TextOf())), lines.ConvertAll(entry => Count(entry.Line.Text)));
        var pairs = Alignment.Find(filled.Count, lines.Count, (i, j) => Alignment.Likeness(oldWords[i], newWords[j]) + 0.01).ToDictionary(pair => pair.New, pair => filled[pair.Old]);
        // Ohne Einrückung und Zeichen hat das Modell die Ebenen wohl nur weggelassen.
        var keepsLevels = lines.TrueForAll(entry => entry is { Margin: 0, Line.Kind: LineKind.Plain });
        var (top, edge) = (filled.Min(LevelOf), filled.Min(ShownMargin));
        var result = new List<XElement>();
        for (var index = 0; index < lines.Count; index++)
        {
            var (line, margin) = lines[index];
            line = line with { Level = line.Level + (line.Kind == LineKind.Plain ? top : 0) };
            var isInPlace = keepsLevels;
            if (pairs.TryGetValue(index, out var paragraph))
            {
                // Auch Leerzeichen am Anfang des alten Textes sehen für das Modell wie eine Ebene aus.
                isInPlace |= line.Kind == LineKind.Plain && margin == ShownMargin(paragraph) - edge;
                Rewrite(paragraph, line);
            }
            else
            {
                // Eine neue Zeile sieht aus wie die nächste Zeile derselben Ebene davor oder, wenn es keine gibt, dahinter.
                var model = (keepsLevels ? null : result.LastOrDefault(node => LevelOf(node) == line.Level) ?? filled.Find(node => LevelOf(node) == line.Level)) ?? result.LastOrDefault() ?? filled[0];
                paragraph = new XElement(model);
                Rewrite(paragraph, line);
            }

            if (!isInPlace)
            {
                SetLevel(paragraph, line.Level);
            }

            Mark(shape, paragraph, line);
            result.Add(paragraph);
        }

        // Leere Absätze zeigt read_pptx nicht. Sie dienen als Abstand und bleiben hinter der Zeile, auf die sie folgten.
        foreach (var spacer in old.Except(filled))
        {
            var above = old.Take(old.IndexOf(spacer)).LastOrDefault(result.Contains);
            if (above is not null || spacer == old[0])
            {
                result.Insert(above is null ? 0 : result.IndexOf(above) + 1, spacer);
            }
        }

        old.ForEach(paragraph => paragraph.Remove());
        body.Add(result);
        Settle(shape, body, before);
    }

    /// <summary>Zerlegt den neuen Text. Anders als bei neuen Folien zählt auch die Einrückung ohne Aufzählungszeichen.</summary>
    private static List<(SlideLine Line, int Margin)> Lines(string text, List<string> old)
    {
        var rows = Xml.Clean(text).Split('\n').Where(row => !string.IsNullOrWhiteSpace(row)).ToList();
        var margin = rows.Select(MarginOf).DefaultIfEmpty().Min();
        return
        [
            .. rows.Select(row =>
            {
                var (level, line) = (Math.Min((MarginOf(row) - margin) / 2, 8), SlideLine.Split(row)[0]);
                // "1. Januar" oder "- 5 %" stand vielleicht schon so im Text und ist dann keine Liste.
                var start = string.Join(' ', row.Replace("*", "", StringComparison.Ordinal).Split((char[]?)null, 3, StringSplitOptions.RemoveEmptyEntries).Take(2));
                line = line.Kind != LineKind.Plain && old.Exists(text => text.Replace("*", "", StringComparison.Ordinal).Trim().StartsWith(start, StringComparison.Ordinal))
                    ? new SlideLine(row.Trim(), level, LineKind.Plain)
                    : line with { Level = level };
                return (line, MarginOf(row) - margin);
            }),
        ];
    }

    private static int MarginOf(string row) => row.TakeWhile(char.IsWhiteSpace).Sum(sign => sign == '\t' ? 2 : 1);

    /// <summary>Einrückung, mit der read_pptx einen Absatz zeigt.</summary>
    private static int ShownMargin(XElement paragraph) => (2 * LevelOf(paragraph)) + MarginOf(paragraph.Descendants(A + "t").TextOf());

    private static int LevelOf(XElement paragraph) => paragraph.Element(A + "pPr").Int("lvl");

    private static void SetLevel(XElement paragraph, int level)
    {
        if (LevelOf(paragraph) != level)
        {
            PresentationEditor.Properties(paragraph).Set("lvl", level == 0 ? null : level);
        }
    }

    /// <summary>Gibt der Zeile ein Zeichen, wenn das Modell eine Aufzählung schreibt und der Absatz noch keine ist.</summary>
    private static void Mark(Shape shape, XElement paragraph, SlideLine line)
    {
        var properties = paragraph.Element(A + "pPr");
        var isOff = properties?.Element(A + "buNone") is not null;
        var isNumber = properties?.Element(A + "buAutoNum") is not null;
        var isBullet = properties?.Elements().Any(node => node.Name.LocalName is "buChar" or "buBlip") == true || (!isOff && !isNumber && shape.Type is "body" or "obj");
        if ((line.Kind == LineKind.Bullet && !isBullet && !isNumber) || (line.Kind == LineKind.Number && !isNumber))
        {
            PresentationEditor.AddBullet(PresentationEditor.Properties(paragraph), line, needsIndent: shape.Type is not ("body" or "obj") || isOff);
        }
    }

    private static Dictionary<string, int> Count(string text) =>
        TextChanges.Split(text).Where(word => word.Any(char.IsLetterOrDigit)).GroupBy(word => word).ToDictionary(group => group.Key, group => group.Count());

    private static void Clear(XElement paragraph)
    {
        var look = paragraph.Elements(A + "r").Select(run => run.Element(A + "rPr")).FirstOrDefault(node => node is not null);
        paragraph.Elements().Where(node => node.Name.LocalName is not ("pPr" or "endParaRPr")).Remove();
        if (look is not null && paragraph.Element(A + "endParaRPr") is null)
        {
            paragraph.Add(new XElement(A + "endParaRPr", look.Attributes(), look.Elements().Where(node => !IsLink(node))));
        }
    }

    // Wörter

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

    private void Rewrite(XElement paragraph, SlideLine line)
    {
        var old = Words(paragraph);
        var draft = new XElement(A + "p");
        // Zeigte der alte Text Umbrüche als " / ", meint das Modell damit auch im neuen Text Umbrüche.
        var hasBreaks = old.Exists(piece => piece.Fixed?.Name == A + "br");
        var plain = paragraph.Elements(A + "r").Where(run => LinkOf(run.Element(A + "rPr")) is null).Select(run => run.Element(A + "t")).OfType<XElement>().TextOf();
        var text = MarkdownText.KeepSigns(line.Text, [plain]);
        editor.Runs(slide, draft, hasBreaks ? BreakSign().Replace($" {text} ", "<br>").Trim() : text);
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
            Pictures.DropIfUnused(editor.Deck.Package, slide.Part, id);
        }
    }

    // Aussehen

    private static bool IsLink(XElement node) => node.Name.LocalName.StartsWith("hlink", StringComparison.Ordinal) && node.Name.Namespace == A;

    private string? LinkOf(XElement? look) =>
        editor.Deck.Package.Relation(slide.Part, look?.Element(A + "hlinkClick")?.Get(Ns.R + "id")) is { IsExternal: true } link ? link.Target : null;

    /// <summary>Ein Wort, das bleibt, ändert sich nur, wenn das Modell es anders auszeichnet als read_pptx es gezeigt hat.</summary>
    private XElement? Adapt(string text, XElement? look, Piece wanted, bool bold, bool italic)
    {
        if (!text.Any(char.IsLetterOrDigit))
        {
            return look;
        }

        var isSame = look.Flag("b") == (bold || wanted.Look.Flag("b")) && look.Flag("i") == (italic || wanted.Look.Flag("i"))
            && LinkOf(look) == LinkOf(wanted.Look) && PresentationView.Look(look).Contains('s') == PresentationView.Look(wanted.Look).Contains('s');
        return isSame ? look : Styled(look, wanted.Look, bold, italic, keepsJump: true);
    }

    /// <summary>Schrift, Größe und Farbe vom Vorbild, fett, kursiv, durchgestrichen und Link vom neuen Text.</summary>
    private XElement Styled(XElement? model, XElement? wanted, bool bold, bool italic, bool keepsJump = false)
    {
        var look = new XElement(A + "rPr", model?.Attributes(), model?.Elements());
        if (look.Attribute("lang") is null)
        {
            look.SetAttributeValue("lang", editor.Language);
        }

        Switch("b", bold || wanted.Flag("b"));
        Switch("i", italic || wanted.Flag("i"));
        if (PresentationView.Look(look).Contains('s') != PresentationView.Look(wanted).Contains('s'))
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

    // Größe

    /// <summary>Passt die Schrift an, wenn der neue Text mehr Platz braucht als der alte.</summary>
    private void Settle(Shape shape, XElement body, double before)
    {
        var lines = ShapeChanges.LinesOf(body);
        var after = editor.HeightOf(slide, shape, lines);
        var properties = body.Element(A + "bodyPr")!;
        if (properties.Element(A + "spAutoFit") is not null)
        {
            // Die Form wächst mit ihrem Text. PowerPoint rechnet das erst nach, wenn jemand den Text bearbeitet.
            var size = shape.Format?.Element(A + "xfrm")?.Element(A + "ext");
            if (size is not null && after > before && before > 0 && properties.Get("vert") is null or "horz")
            {
                size!.Set("cy", (long)(size.Long("cy") * after / before));
            }
        }
        else if (properties.Element(A + "normAutofit") is { } fit && fit.Get("fontScale") is not null)
        {
            // Wie stark PowerPoint den alten Text verkleinert hat, sagt mehr als eine Schätzung.
            var scale = fit.Long("fontScale", 100_000) * Math.Sqrt(before / Math.Max(after, 1));
            fit.Set("fontScale", after == before ? fit.Get("fontScale") : scale > 97_000 ? null : Math.Max((long)scale, 25_000) / 1000 * 1000);
            if (scale < 50_000 && after > before)
            {
                editor.Warnings.Add($"Slide {slide.Number}: the text of \"{shape.Name}\" is too long for its box. Shorten or split it.");
            }
        }
        else if (!shape.IsTitle && after > before)
        {
            editor.Fit(slide, shape, body, lines);
        }
    }

    [GeneratedRegex(@"\{[\w-]+: [^{}]*\}")]
    private static partial Regex Field();

    [GeneratedRegex(@" / ")]
    private static partial Regex BreakSign();
}

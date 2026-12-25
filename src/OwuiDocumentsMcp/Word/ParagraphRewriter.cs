using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Ein Bild, eine Fußnote, ein Feld oder Ähnliches aus dem alten Text, das der neue Text übernehmen kann.</summary>
internal sealed record Keepsake(string Shown, IReadOnlyList<XElement> Nodes);

/// <summary>
/// Bringt einen vorhandenen Absatz auf eine neue Fassung. Geändert wird nur, was anders ist. Schrift, Links, Textmarken
/// und Kommentare der übrigen Wörter bleiben.
/// </summary>
/// <param name="editor">Das Dokument.</param>
/// <param name="keepsakes">Feste Stücke, auf die der neue Text mit <see cref="ParagraphText.FirstMark"/> verweist.</param>
/// <param name="part">Teil des Pakets, in dem der Absatz steht. Ohne Angabe der Textkörper.</param>
internal sealed class ParagraphRewriter(WordEditor editor, IReadOnlyList<Keepsake> keepsakes, string? part = null)
{
    private static readonly XNamespace W = Ns.W;

    private readonly WordParts _parts = editor.Parts;
    private readonly string _part = part ?? editor.Parts.Main;
    private readonly List<string> _shown = [.. keepsakes.Select(keepsake => keepsake.Shown)];

    public ParagraphText Read(XElement paragraph, bool isNew) => new(_parts.Package, _part, paragraph, _parts.NoteMarks, isNew ? _shown : null);

    /// <summary>Wie oft jedes Wort in einem Absatz oder einer Tabelle vorkommt.</summary>
    public Dictionary<string, int> Words(XElement block, bool isNew) =>
        block.DescendantsAndSelf(W + "p").SelectMany(paragraph => Read(paragraph, isNew).Tokens)
            .Where(entry => entry.Token.IsFixed || entry.Token.Text.Any(char.IsLetterOrDigit)).GroupBy(entry => entry.Token.Text)
            .ToDictionary(group => group.Key, group => group.Count());

    /// <summary>Die Wörter jeder Zeile eines Absatzes, der Zeilenumbrüche enthält.</summary>
    public List<Dictionary<string, int>> Lines(XElement paragraph)
    {
        var lines = new List<Dictionary<string, int>> { new() };
        foreach (var (token, _, _) in Read(paragraph, isNew: false).Tokens)
        {
            if (token is { IsFixed: false, Text: "\n" })
            {
                lines.Add([]);
            }
            else if (token.IsFixed || token.Text.Any(char.IsLetterOrDigit))
            {
                lines[^1][token.Text] = lines[^1].GetValueOrDefault(token.Text) + 1;
            }
        }

        return lines;
    }

    public void Rewrite(XElement paragraph, XElement next)
    {
        TakeLook(paragraph, next);
        var (old, now) = (Read(paragraph, isNew: false), Read(next, isNew: true));

        var changes = TextChanges.Between([.. old.Tokens.Select(entry => entry.Token)], [.. now.Tokens.Select(entry => entry.Token)]);
        // Von hinten nach vorn, damit die Positionen der früheren Stellen gültig bleiben.
        foreach (var (start, end, newStart, newEnd) in changes.AsEnumerable().Reverse())
        {
            var isPlace = start == end;
            var first = start > 0 ? isPlace ? old.Tokens[start - 1].End : old.Tokens[start].Start : isPlace && old.Tokens.Count > 0 ? old.Tokens[0].Start : 0;
            var last = isPlace ? first : end == old.Tokens.Count ? old.Units.Count : old.Tokens[end - 1].End;
            var added = newStart == newEnd ? [] : now.Units[now.Tokens[newStart].Start..now.Tokens[newEnd - 1].End];
            var pieces = Pieces(added, link => Model(old, first, last, link) ?? EndOf(paragraph));
            var gone = Isolate(old.Units[first..last]);
            if (gone.Count > 0)
            {
                // Der neue Text folgt auf das erste gelöschte Stück, wie in Word.
                Insert(gone.TakeWhile((node, index) => index == 0 || node.PreviousNode == gone[index - 1]).Last(), pieces);
                gone.ForEach(Delete);
            }
            else if (pieces.Count > 0)
            {
                Insert(Before(paragraph, old, first, isAfter: start > 0), pieces);
            }
        }
    }

    /// <summary>
    /// War der ganze Absatz fett, etwa in der Kopfzeile einer Tabelle, dann wird es auch der neue Text, wenn er gar keine
    /// Auszeichnung hat.
    /// </summary>
    public void TakeLook(XElement paragraph, XElement next)
    {
        var (old, now) = (Read(paragraph, isNew: false), Read(next, isNew: true));
        static List<string> Looks(ParagraphText text) =>
            [.. text.Units.Where(unit => unit.IsChar && !string.IsNullOrWhiteSpace(unit.Text)).Select(unit => unit.Look.Split(' ')[0]).Distinct()];

        if (Looks(old) is not [{ Length: > 0 } look] || Looks(now) is not [""])
        {
            return;
        }

        foreach (var run in now.Units.Where(unit => unit.IsChar).Select(unit => unit.Run!).Distinct())
        {
            foreach (var sign in look)
            {
                MarkdownRenderer.RunProperty(run, new XElement(W + (sign == 's' ? "strike" : sign.ToString())));
            }
        }
    }

    /// <summary>Setzt in neuem Text die festen Stücke ein, die er aus dem alten übernimmt.</summary>
    public void Restore(XElement next)
    {
        foreach (var unit in Read(next, isNew: true).Units.Where(IsMark).Reverse())
        {
            var copies = Copies(unit);
            if (copies.Exists(node => node.Name == W + "tbl"))
            {
                throw new DocumentException("replace_blocks: a nested table can only stay in its cell. Keep the columns and merged cells of the outer table as read_docx shows them, or use change_tables.");
            }

            Runs.Isolate(_parts, unit.Node, unit.Offset, unit.Offset + 1).ReplaceWith(copies);
        }
    }

    /// <summary>Ob ein Zeichen des neuen Textes für ein festes Stück des alten steht.</summary>
    private static bool IsMark(ParagraphText.Unit unit) => unit.IsFixed && unit.Node.Name == W + "t";

    private List<XElement> Copies(ParagraphText.Unit mark) =>
        [.. keepsakes[mark.Node.Value[mark.Offset] - ParagraphText.FirstMark].Nodes.SelectMany(node => editor.Copy(node))];

    // Neuer Text

    /// <summary>Baut die neuen Textabschnitte. Schriftart, Größe und Farbe übernehmen sie von den Wörtern an dieser Stelle.</summary>
    private List<(XElement Node, string Link)> Pieces(IReadOnlyList<ParagraphText.Unit> units, Func<string, XElement?> model)
    {
        var pieces = new List<(XElement Node, string Link)>();
        XElement? open = null;
        XElement? source = null;
        foreach (var unit in units)
        {
            var link = unit.Look[(unit.Look.IndexOf(' ', StringComparison.Ordinal) + 1)..];
            if (IsMark(unit))
            {
                pieces.AddRange(Copies(unit).Select(node => (node, "")));
                (open, source) = (null, null);
                continue;
            }

            if (open is null || unit.Run != source)
            {
                source = unit.Run;
                open = Dressed(source!, model(link), link.Length > 0);
                pieces.Add((open, link));
            }

            if (unit.IsChar)
            {
                var last = open.Elements(W + "t").LastOrDefault();
                foreach (var node in WordEditor.TextElements(unit.Text))
                {
                    if (node.Name == W + "t" && last is not null && last == open.LastNode)
                    {
                        last.Value += node.Value;
                    }
                    else
                    {
                        open.Add(node);
                    }
                }
            }
            else
            {
                if (unit.Node.Name.LocalName is "footnoteReference" or "endnoteReference")
                {
                    // Die Nummer einer neuen Fußnote hat Schriftart und Größe des Textes, aber nicht die Farbe des Wortes davor.
                    open.Element(W + "rPr")?.Elements().Where(node => node.Name.LocalName is not ("rStyle" or "rFonts" or "sz" or "szCs" or "lang" or "vertAlign")).Remove();
                }

                open.Add(new XElement(unit.Node));
            }
        }

        return pieces;
    }

    /// <summary>Ein leerer Abschnitt mit der Schrift des Vorbilds und den Auszeichnungen des neuen Textes.</summary>
    private static XElement Dressed(XElement source, XElement? model, bool isLink)
    {
        var run = new XElement(W + "r", model?.Element(W + "rPr"));
        var properties = run.Element(W + "rPr");
        properties?.Elements().Where(node => node.Name.LocalName is "b" or "bCs" or "i" or "iCs" or "strike" or "dstrike" or "rPrChange" or "ins" or "del" or "moveFrom" or "moveTo").Remove();
        var modelIsLink = model?.Parent?.Name == W + "hyperlink";
        foreach (var property in source.Element(W + "rPr")?.Elements() ?? [])
        {
            if (!(isLink && modelIsLink) || property.Name.LocalName is "b" or "i" or "strike")
            {
                properties?.Elements(property.Name).Remove();
                MarkdownRenderer.RunProperty(run, new XElement(property));
            }
        }

        if (properties is { HasElements: false })
        {
            properties.Remove();
        }

        return run;
    }

    /// <summary>Der Textabschnitt, dessen Schrift zu neuem Text an dieser Stelle passt.</summary>
    private static XElement? Model(ParagraphText old, int first, int last, string link)
    {
        var order = Enumerable.Range(first, last - first).Concat(Enumerable.Range(0, first).Reverse()).Concat(Enumerable.Range(last, old.Units.Count - last));
        var runs = order.Where(index => old.Units[index].IsChar && old.Units[index].Run is not null)
            .Select(index => (Run: old.Units[index].Run!, IsSame: old.Units[index].Look.EndsWith(" " + link, StringComparison.Ordinal)));
        XElement? other = null;
        foreach (var (run, isSame) in runs)
        {
            if (isSame)
            {
                return run;
            }

            other ??= link.Length > 0 ? run : null;
        }

        return other;
    }

    /// <summary>In einem leeren Absatz gibt die Absatzmarke die Schrift vor.</summary>
    private static XElement EndOf(XElement paragraph) => new(W + "r", paragraph.Element(W + "pPr")?.Element(W + "rPr"));

    /// <summary>Löst die Zeichen und festen Stücke heraus, ohne ihre Nachbarn zu verändern.</summary>
    private List<XElement> Isolate(List<ParagraphText.Unit> units)
    {
        var nodes = new List<XElement>();
        for (var index = 0; index < units.Count; index++)
        {
            var unit = units[index];
            if (unit.Node.Parent!.Name != W + "r")
            {
                nodes.AddRange(unit.Nodes);
            }
            else if (unit.Node.Name == W + "t")
            {
                var end = units.FindLastIndex(other => other.Node == unit.Node);
                nodes.Add(Runs.Isolate(_parts, unit.Node, unit.Offset, units[end].Offset + 1));
                index = end;
            }
            else
            {
                nodes.Add(Runs.Isolate(_parts, unit.Node));
            }
        }

        return nodes;
    }

    /// <summary>
    /// Das Element, hinter dem reiner Zusatz steht. Er setzt das Wort davor fort. In einem leeren Absatz steht er hinter
    /// allen Anfängen von Textmarken und Kommentaren.
    /// </summary>
    private XElement? Before(XElement paragraph, ParagraphText old, int place, bool isAfter)
    {
        if (isAfter)
        {
            var unit = old.Units[place - 1];
            if (unit.Node.Parent!.Name != W + "r")
            {
                return unit.Nodes[^1];
            }

            var run = unit.Node.Parent;
            var isLast = !unit.Node.ElementsAfterSelf().Any() && (unit.Node.Name != W + "t" || unit.Offset + 1 == unit.Node.Value.Length);
            return isLast ? run
                : unit.Node.Name == W + "t" && unit.Offset + 1 < unit.Node.Value.Length ? Runs.CutBefore(_parts, unit.Node, unit.Offset + 1).ElementsBeforeSelf().Last()
                : Runs.Isolate(_parts, unit.Node);
        }

        if (old.Tokens.Count > 0)
        {
            var next = old.Units[place];
            var node = next.Node.Parent!.Name != W + "r" ? next.Node
                : next.Node.Name == W + "t" ? Runs.CutBefore(_parts, next.Node, next.Offset) : Runs.Isolate(_parts, next.Node);
            // Ein Platzhalter vor dem ersten Wort. Er verschwindet, sobald der neue Text steht.
            var empty = new XElement(W + "proofErr");
            node.AddBeforeSelf(empty);
            return empty;
        }

        return paragraph.Elements().LastOrDefault(node => node.Name.LocalName.EndsWith("Start", StringComparison.Ordinal)) ?? paragraph.Element(W + "pPr") ?? Front(paragraph);

        static XElement Front(XElement paragraph)
        {
            var empty = new XElement(W + "proofErr");
            paragraph.AddFirst(empty);
            return empty;
        }
    }

    private void Insert(XElement? place, List<(XElement Node, string Link)> pieces)
    {
        var last = place!;
        var together = new List<XElement>();
        foreach (var (node, link) in pieces)
        {
            last.AddAfterSelf(node);
            if (node.Name == W + "hyperlink")
            {
                Finish();
                LiftOut(node);
                editor.Revisions?.MarkInserted([.. node.Elements(W + "r")]);
                last = node;
                continue;
            }
            // Neuer Text neben einem Link gehört nur dazu, wenn er dasselbe Ziel hat.
            while (node.Ancestors().TakeWhile(outer => outer.Name != W + "p").FirstOrDefault(outer => outer.Name == W + "hyperlink") is { } outer && Target(outer) != link)
            {
                Runs.Lift(_parts, node);
            }

            var isInside = node.Ancestors().TakeWhile(outer => outer.Name != W + "p").Any(outer => outer.Name == W + "hyperlink");
            if (link.Length > 0 && !isInside)
            {
                Finish();
                var outer = Link(link);
                node.AddBeforeSelf(outer);
                node.Remove();
                outer.Add(node);
                LiftOut(outer);
                editor.Revisions?.MarkInserted([node]);
                last = outer;
                continue;
            }

            if (together.Count > 0 && together[^1].Parent != node.Parent)
            {
                Finish();
            }

            together.Add(node);
            last = node;
        }

        Finish();
        if (place!.Name == W + "proofErr" && !place.HasAttributes)
        {
            place.Remove();
        }

        void Finish()
        {
            if (together.Count > 0 && editor.Revisions is { } revisions)
            {
                last = revisions.MarkInserted(together);
            }

            together = [];
        }

        // Ein Link darf weder in einem Link noch in einer Überarbeitung stehen.
        void LiftOut(XElement link)
        {
            while (link.Parent!.Name.LocalName is "hyperlink" or "ins" or "moveTo")
            {
                Runs.Lift(_parts, link);
            }
        }
    }

    private string Target(XElement hyperlink) =>
        _parts.Package.Relation(_part, hyperlink.Get(Ns.R + "id"))?.Target ?? $"#{hyperlink.Get(W + "anchor")}";

    private XElement Link(string target) =>
        target.StartsWith('#')
            ? new XElement(W + "hyperlink", new XAttribute(W + "anchor", target[1..]))
            : new XElement(W + "hyperlink", new XAttribute(Ns.R + "id", _parts.Package.RelateExternal(_part, "hyperlink", target)));

    private void Delete(XElement node)
    {
        if (editor.Revisions is { } revisions)
        {
            (node.Name == W + "fldSimple" ? Runs.Expand(node) : node.Name == W + "r" || node.Name.Namespace != W ? [node] : node.Descendants(W + "r").Where(run => !run.Ancestors(W + "r").Any()).ToList()).ForEach(revisions.DeleteInline);
            return;
        }

        var outer = node.Parent!;
        node.Remove();
        while (!outer.HasElements && outer.Name != W + "p" && outer.Name != W + "sdtContent")
        {
            var empty = outer;
            outer = outer.Parent!;
            empty.Remove();
        }
    }
}

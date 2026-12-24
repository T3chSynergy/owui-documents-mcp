using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Markiert Änderungen als Überarbeitung, die man in Word einzeln annehmen oder ablehnen kann. Wer alle ablehnt, hat
/// wieder das alte Dokument.
/// </summary>
internal sealed class Revisions(WordParts parts, string author)
{
    private static readonly XNamespace W = Ns.W;

    private readonly string _date = Now();

    /// <summary>Eigene Einfügungen. Was darin wieder wegfällt, braucht keine Markierung.</summary>
    private readonly HashSet<XElement> _own = [];

    /// <summary>Absätze, deren Absatzmarke hier als gelöscht markiert ist.</summary>
    private readonly HashSet<XElement> _ends = [];

    /// <summary>Word schreibt hier die Ortszeit, trotz des Z am Ende.</summary>
    public static string Now() => DateTime.Now.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

    /// <summary>Ob in diesem Dokument jede Änderung markiert werden soll.</summary>
    public static bool AreSwitchedOn(WordParts parts)
    {
        var settings = parts.Part("settings");
        var protection = settings?.Element(W + "documentProtection");
        return (settings?.Element(W + "trackRevisions") is { } node && node.Flag(W + "val", fallback: true))
            || (protection?.Get(W + "edit") == "trackedChanges" && protection.Flag(W + "enforcement"));
    }

    private XElement Mark(string name, params object?[] content) =>
        new(W + name, new XAttribute(W + "id", parts.NextMarkId()), new XAttribute(W + "author", author), new XAttribute(W + "date", _date), content);

    // Neue Absätze und Tabellen

    /// <summary>Markiert neue Absätze und Tabellen.</summary>
    /// <param name="added">Die neuen Elemente in der Reihenfolge des Textes.</param>
    /// <param name="before">Der Absatz davor, falls der Text ihn fortsetzt (siehe unten).</param>
    public void MarkAsNew(IReadOnlyList<XElement> added, XElement? before)
    {
        foreach (var row in added.SelectMany(node => Own(node, "tr")))
        {
            MarkRow(row, "ins");
        }

        if (before is not null && Vanishes(before) && added is [{ } first, ..] && first.Name == W + "p" && added[^1].Name == W + "p")
        {
            Succeed(before, added);
            return;
        }

        // Am Ende des Dokuments oder Abschnitts ist es wie beim Tippen: Neu ist die Absatzmarke davor, die letzte ist
        // die alte. Sonst bliebe beim Ablehnen ein leerer Absatz stehen, oder der Abschnittswechsel ginge verloren.
        var last = added.LastOrDefault();
        var continues = before?.Name == W + "p" && last?.Name == W + "p" && CanContinue(before, last) && MarkEnd(before);
        if (continues)
        {
            KeepOldLayout(last!, before!);
        }

        MarkContent(added, continues ? last : null);
    }

    /// <summary>
    /// Neuer Text am Ende des Dokuments folgt auf einen gelöschten Absatz. Beide teilen sich dessen Absatzmarke, denn die
    /// letzte lässt sich nicht löschen und bliebe sonst als leerer Absatz stehen.
    /// </summary>
    /// <summary>
    /// Kommt eine Tabelle ans Ende des Dokuments, folgt auf sie ein neuer letzter Absatz. Beim Ablehnen verschmilzt der alte
    /// letzte Absatz mit ihm, also gilt dessen Absatzmarke als neu.
    /// </summary>
    public void TakeOver(XElement end, IReadOnlyList<XElement> blocks)
    {
        var before = blocks.Reverse().SkipWhile(IsNew).FirstOrDefault();
        if (before?.Name != W + "p" || before == blocks[^1])
        {
            return;
        }

        if (Vanishes(before))
        {
            // Er ist gelöscht, also kann er selbst der letzte Absatz bleiben, nur ohne Text.
            before.Remove();
            end.ReplaceWith(before);
            KeepEnd(before);
        }
        else if (CanContinue(before, end) && MarkEnd(before))
        {
            KeepOldLayout(end, before);
        }
    }

    private bool IsNew(XElement block) =>
        block.Name == W + "tbl" ? block.Elements(W + "tr").Any() && block.Elements(W + "tr").All(row => IsMarked(row, "ins"))
            : block.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "ins")?.Get(W + "author") == author;

    private void Succeed(XElement before, IReadOnlyList<XElement> added)
    {
        MarkContent(added, added[^1]);
        KeepOldLayout(added[^1], before);
        var old = before.Elements().Where(node => node.Name != W + "pPr").ToList();
        old.ForEach(node => node.Remove());
        if (added[0].Element(W + "pPr") is { } properties)
        {
            properties.AddAfterSelf(old);
        }
        else
        {
            added[0].AddFirst(old);
        }

        _ends.Remove(before);
        before.Remove();
    }

    private void MarkContent(IReadOnlyList<XElement> added, XElement? open)
    {
        foreach (var paragraph in added.SelectMany(node => Own(node, "p")).ToList())
        {
            if (paragraph != open)
            {
                MarkEnd(paragraph);
            }

            foreach (var node in Inline(paragraph))
            {
                if (node.Parent!.Name == W + "ins")
                {
                    continue; // Schon zusammen mit dem Abschnitt davor markiert.
                }

                MarkInserted([.. node.ElementsAfterSelf().TakeWhile(IsMarkable).Prepend(node)]);
            }
        }

        foreach (var control in added.SelectMany(node => Own(node, "sdt")).ToList())
        {
            MarkControl(control, "Ins");
        }
    }

    /// <summary>Elemente mit diesem Namen, aber nicht die in Textfeldern. Die gehören zu einer Form und gelten mit ihr als neu oder gelöscht.</summary>
    private static IEnumerable<XElement> Own(XElement node, string name) =>
        node.DescendantsAndSelf(W + name).Where(found => found == node || !found.Ancestors().TakeWhile(outer => outer != node).Any(outer => outer.Name == W + "r"));

    private static bool IsMarkable(XElement node) => node.Name == W + "r" || node.Name == Ns.M + "oMath" || node.Name == Ns.M + "oMathPara";

    /// <summary>Was in einem Absatz als neu oder gelöscht gelten kann: Textabschnitte und Formeln.</summary>
    private static List<XElement> Inline(XElement paragraph)
    {
        // Ein einfaches Feld lässt sich nicht markieren, ein ausgeschriebenes schon.
        while (paragraph.Descendants(W + "fldSimple").LastOrDefault(field => !IsInside(field, paragraph, "r", "del", "moveFrom")) is { } field)
        {
            Runs.Expand(field);
        }

        return [.. paragraph.Descendants().Where(IsMarkable).Where(node => !IsInside(node, paragraph, "r", "del", "moveFrom", "oMath", "oMathPara"))];
    }

    private static bool IsInside(XElement node, XElement end, params string[] names) =>
        node.Ancestors().TakeWhile(outer => outer != end).Any(outer => names.Contains(outer.Name.LocalName));

    /// <summary>Markiert nebeneinander stehende neue Textabschnitte. Ergebnis ist das Element, auf das weiterer Text folgen kann.</summary>
    public XElement MarkInserted(IReadOnlyList<XElement> nodes)
    {
        var mark = Mark("ins");
        nodes[0].AddBeforeSelf(mark);
        foreach (var node in nodes)
        {
            node.Remove();
            mark.Add(node);
        }

        Settle(mark);
        return mark.Parent is null ? nodes[^1] : mark;
    }

    private void MarkRow(XElement row, string name)
    {
        var properties = row.Element(W + "trPr");
        if (properties is null)
        {
            properties = new XElement(W + "trPr");
            if (row.Element(W + "tblPrEx") is { } exceptions)
            {
                exceptions.AddAfterSelf(properties);
            }
            else
            {
                row.AddFirst(properties);
            }
        }

        if (properties.Element(W + name) is null)
        {
            properties.Place(Mark(name), ["ins", "del", "trPrChange"]);
        }
    }

    /// <summary>
    /// Markiert Anfang und Ende eines Steuerelements, denn es umgibt den Text nur. Ohne das bliebe es beim Annehmen oder
    /// Ablehnen leer zurück.
    /// </summary>
    private void MarkControl(XElement control, string kind)
    {
        if (control.Element(W + "sdtContent") is not { } content)
        {
            return;
        }

        XElement Start() => new(Mark($"customXml{kind}RangeStart"));
        static XElement End(XElement start, string kind) => new(W + $"customXml{kind}RangeEnd", start.Attribute(W + "id"));

        var (first, second) = (Start(), Start());
        control.AddBeforeSelf(first);
        content.AddFirst(End(first, kind));
        content.Add(second);
        control.AddAfterSelf(End(second, kind));
    }

    // Gelöschte Absätze und Tabellen

    /// <summary>Markiert einen Absatz oder eine Tabelle als gelöscht.</summary>
    public void DeleteBlock(XElement block)
    {
        foreach (var row in Own(block, "tr"))
        {
            DeleteRow(row);
        }

        foreach (var paragraph in Own(block, "p").ToList())
        {
            DeleteContent(paragraph);
            DeleteEnd(paragraph);
        }

        foreach (var control in Own(block, "sdt").ToList())
        {
            MarkControl(control, "Del");
        }
    }

    public void DeleteRow(XElement row) => MarkRow(row, "del");

    public void DeleteControl(XElement control) => MarkControl(control, "Del");

    /// <summary>Markiert den ganzen Text eines Absatzes als gelöscht. Der Absatz selbst bleibt.</summary>
    public void DeleteContent(XElement paragraph) => Inline(paragraph).ForEach(DeleteInline);

    public void DeleteEnd(XElement paragraph)
    {
        if (paragraph.Element(W + "pPr") is not { } properties)
        {
            paragraph.AddFirst(properties = new XElement(W + "pPr"));
        }

        var mark = properties.Ensure(W + "rPr", WordEditor.ParagraphOrder);
        if (mark.Element(W + "del") is not null)
        {
            return;
        }

        var deleted = Mark("del");
        _ends.Add(paragraph);
        if (mark.Element(W + "ins") is { } inserted)
        {
            inserted.AddAfterSelf(deleted);
        }
        else
        {
            mark.AddFirst(deleted);
        }
    }

    /// <summary>Ob dieser Absatz nach dem Annehmen der eigenen Änderungen verschwindet.</summary>
    public bool Vanishes(XElement paragraph) => _ends.Contains(paragraph);

    /// <summary>Lässt einen gelöschten Absatz als leeren stehen, wo Word einen braucht.</summary>
    public void KeepEnd(XElement paragraph)
    {
        if (_ends.Remove(paragraph) && paragraph.Element(W + "pPr") is { } properties && properties.Element(W + "rPr") is { } mark)
        {
            mark.Element(W + "del")?.Remove();
            if (!mark.HasElements)
            {
                mark.Remove();
            }

            if (!properties.HasElements)
            {
                properties.Remove();
            }
        }
    }

    /// <summary>Ob diese Zeile gelöscht oder neu ist.</summary>
    public static bool IsMarked(XElement row, string name) => row.Element(W + "trPr")?.Element(W + name) is not null;

    // Geändertes Format

    /// <summary>Merkt sich das bisherige Format eines Absatzes, Textabschnitts oder einer Tabelle, bevor es sich ändert.</summary>
    public void KeepFormat(XElement properties)
    {
        var name = properties.Name.LocalName + "Change";
        var isNew = properties.Parent is { } run && run.Name == W + "r" && run.Parent is { } outer && _own.Contains(outer);
        if (isNew || properties.Element(W + name) is not null)
        {
            return;
        }

        var old = properties.Elements().Where(node => node.Name.LocalName is not ("ins" or "del" or "moveFrom" or "moveTo")
            && (properties.Name != W + "pPr" || node.Name.LocalName is not ("rPr" or "sectPr")));
        properties.Add(Mark(name, new XElement(properties.Name, old)));
    }

    /// <summary>
    /// Ein Abschnittswechsel hängt an der alten Absatzmarke und darf nicht als neu gelten. Hat eine andere Person das Format
    /// des Absatzes geändert, soll auch diese Markierung bleiben, außer der Abschnittswechsel ist mitgewandert.
    /// </summary>
    private static bool CanContinue(XElement before, XElement last)
    {
        var properties = before.Element(W + "pPr");
        return properties?.Element(W + "sectPr") is null
            && (properties?.Element(W + "pPrChange") is null || last.Element(W + "pPr")?.Element(W + "sectPr") is not null);
    }

    /// <summary>Markiert die Absatzmarke als neu. Nicht möglich, wenn schon eine andere Änderung an ihr hängt.</summary>
    private bool MarkEnd(XElement paragraph)
    {
        if (paragraph.Element(W + "pPr")?.Element(W + "rPr") is { } mark && (mark.Element(W + "ins") ?? mark.Element(W + "del")) is not null)
        {
            return false;
        }

        if (paragraph.Element(W + "pPr") is not { } properties)
        {
            paragraph.AddFirst(properties = new XElement(W + "pPr"));
        }

        properties.Ensure(W + "rPr", WordEditor.ParagraphOrder).AddFirst(Mark("ins"));
        return true;
    }

    /// <summary>Merkt sich an der alten Absatzmarke, wie der Absatz vorher aussah.</summary>
    private void KeepOldLayout(XElement paragraph, XElement before)
    {
        static List<XElement> Layout(XElement? properties) =>
            [.. properties?.Elements().Where(node => node.Name.LocalName is not ("rPr" or "sectPr" or "pPrChange")) ?? []];

        var (old, now) = (Layout(before.Element(W + "pPr")), Layout(paragraph.Element(W + "pPr")));
        if (!old.SequenceEqual(now, XNode.EqualityComparer))
        {
            MarkdownRenderer.Property(paragraph, Mark("pPrChange", new XElement(W + "pPr", old)));
        }

        var font = before.Element(W + "pPr")?.Element(W + "rPr")?.Elements().Where(node => node.Name.LocalName is not ("ins" or "del" or "rPrChange")).ToList() ?? [];
        if (font.Count > 0)
        {
            MarkdownRenderer.Property(paragraph, new XElement(W + "rPr", font));
        }
    }

    // Geänderter Text

    /// <summary>
    /// Ersetzt Textstellen, die über mehrere Textknoten verteilt sein können. Der alte Text bleibt als gelöscht stehen.
    /// </summary>
    public void Replace(IReadOnlyList<XElement> nodes, IEnumerable<(int Start, int End, string Text)> spans)
    {
        var text = nodes.TextOf();
        var changes = spans.SelectMany(span => TextChanges.Between(text[span.Start..span.End], span.Text)
            .Select(change => (change.Start + span.Start, change.End + span.Start, change.Text, IsFirst: change.Start == 0)));
        // Von hinten nach vorn, damit die Positionen der früheren Stellen gültig bleiben.
        foreach (var (start, end, added, isFirst) in changes.OrderByDescending(change => change.Item1).ToList())
        {
            Change(nodes, start, end, added, isFirst);
        }
    }

    private void Change(IReadOnlyList<XElement> nodes, int start, int end, string text, bool isFirst)
    {
        var pieces = new List<(XElement Node, int Start, int End)>();
        var position = 0;
        foreach (var node in nodes)
        {
            var (left, right) = (Math.Max(start - position, 0), Math.Min(end - position, node.Value.Length));
            // Reine Einfügungen setzen das Wort davor fort, am Anfang der Stelle das Wort danach.
            var isPlace = start == end && node.Value.Length > 0
                && (isFirst ? start >= position && start < position + node.Value.Length : start > position && start <= position + node.Value.Length);
            if (left < right || isPlace)
            {
                pieces.Add((node, left, Math.Max(left, right)));
            }

            position += node.Value.Length;
        }

        if (pieces.Count == 0)
        {
            return;
        }

        var added = text.Length == 0 ? null : new XElement(W + "r", pieces[0].Node.Parent!.Element(W + "rPr"), WordEditor.TextElements(Xml.Clean(text)));
        added?.Element(W + "rPr")?.Elements(W + "rPrChange").Remove();
        var insertion = added is null ? null : Mark("ins", added);
        if (start == end)
        {
            var (node, at, _) = pieces[0];
            if (at == node.Value.Length && !node.ElementsAfterSelf().Any())
            {
                node.Parent!.AddAfterSelf(insertion);
            }
            else
            {
                Runs.CutBefore(parts, node, at).AddBeforeSelf(insertion);
            }
        }
        else
        {
            var runs = pieces.Select(piece => Runs.Isolate(parts, piece.Node, piece.Start, piece.End)).ToList();
            // Der neue Text folgt auf das erste gelöschte Stück, wie in Word.
            var first = runs.TakeWhile((run, index) => index == 0 || run.PreviousNode == runs[index - 1]).Last();
            first.AddAfterSelf(insertion);
            runs.ForEach(DeleteInline);
        }

        if (insertion is not null)
        {
            Settle(insertion);
        }
    }

    /// <summary>Markiert einen Textabschnitt oder eine Formel als gelöscht.</summary>
    public void DeleteInline(XElement run)
    {
        if (run.Parent is { } own && _own.Contains(own))
        {
            run.Remove();
            if (!own.HasElements)
            {
                own.Remove();
            }

            return;
        }

        foreach (var node in run.Elements().Where(node => run.Name == W + "r" && (node.Name == W + "t" || node.Name == W + "instrText")))
        {
            node.Name = W + (node.Name == W + "t" ? "delText" : "delInstrText");
        }

        var mark = (run.PreviousNode as XElement) is { } previous && previous.Name == W + "del" && _own.Contains(previous) ? previous : null;
        if (mark is null)
        {
            mark = Mark("del");
            _own.Add(mark);
            run.AddBeforeSelf(mark);
        }

        run.Remove();
        mark.Add(run);
    }

    /// <summary>
    /// Der neue Text darf nicht in der Einfügung einer anderen Person stecken, sonst gälte er als deren Text. Ihre
    /// Klammer wird dafür geteilt.
    /// </summary>
    private void Settle(XElement insertion)
    {
        var outer = insertion.Parent!;
        if (_own.Contains(outer))
        {
            insertion.ReplaceWith(insertion.Elements());
            return;
        }

        _own.Add(insertion);
        if (outer.Name != W + "ins" && outer.Name != W + "moveTo")
        {
            return;
        }

        Runs.Lift(parts, insertion);
    }
}

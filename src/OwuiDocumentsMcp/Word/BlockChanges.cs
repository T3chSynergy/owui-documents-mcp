using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Word;

/// <summary>Löscht, verschiebt und ersetzt ganze Absätze und Tabellen.</summary>
internal sealed class BlockChanges(WordEditor editor)
{
    private static readonly XNamespace W = Ns.W;

    private readonly WordParts _parts = editor.Parts;
    private readonly Dictionary<XElement, string> _claimed = [];
    private readonly List<XElement> _deleted = [];
    private readonly List<(List<XElement> Blocks, WordEditor.Arrival Target)> _moved = [];
    private readonly List<(string Place, int Number, List<XElement> Blocks, string Markdown)> _replaced = [];
    private readonly List<(string Place, TableChangeInput Change, XElement Table)> _tables = [];

    /// <summary>Was wegfällt oder neu geschrieben wird. Andere Änderungen daran wären vergeblich.</summary>
    public IEnumerable<XElement> Doomed => _deleted.Concat(_replaced.SelectMany(entry => entry.Blocks));

    public bool IsDeleted(XElement block) => _deleted.Contains(block);

    public bool IsReplaced(XElement block) => _replaced.Exists(entry => entry.Blocks.Contains(block));

    public bool IsMoved(XElement block) => _moved.Exists(entry => entry.Blocks.Contains(block));

    /// <summary>Das neue Element zu einem Block, den ein anderer ersetzt hat.</summary>
    public Dictionary<XElement, XElement> Successors { get; } = [];

    // Vormerken

    public void PlanDeletion(string blocks)
    {
        const string place = "delete_blocks";
        var numbers = Selection.Parse(blocks, editor.Blocks.Count, place, "blocks");
        KeepFieldsWhole(numbers, place);
        _deleted.AddRange(Claim(WithGaps(numbers), place));
    }

    /// <summary>Merkt eine Verschiebung vor. Das Ergebnis ist die Stelle, die der Text bekommt.</summary>
    public WordEditor.Arrival PlanMove(string blocks, int afterBlock, string place)
    {
        var numbers = Selection.Parse(blocks, editor.Blocks.Count, place, "blocks");
        KeepFieldsWhole(numbers, place);
        if (numbers.Contains(afterBlock) && numbers.Contains(afterBlock + 1))
        {
            throw new DocumentException($"{place}: after_block {afterBlock} is inside the moved blocks {blocks}. Give a block outside.");
        }

        if (numbers[^1] - numbers[0] == numbers.Count - 1 && numbers.SequenceEqual(numbers.Order()) && (afterBlock == numbers[^1] || afterBlock == numbers[0] - 1))
        {
            throw new DocumentException($"{place}: blocks {blocks} already follow block {numbers[0] - 1}. Leave this move out, or give another after_block.");
        }

        var target = new WordEditor.Arrival(afterBlock);
        var found = Claim(numbers, place);
        // Die Leerzeile, die sonst doppelt zurückbliebe, fällt weg.
        _deleted.AddRange(Claim([.. WithGaps(numbers).Except(numbers)], place));
        _moved.Add((found, target));
        return target;
    }

    public void PlanReplacement(string blocks, string markdown, string place)
    {
        var numbers = Selection.Parse(blocks, editor.Blocks.Count, place, "blocks");
        if (numbers.Count != numbers[^1] - numbers[0] + 1 || !numbers.SequenceEqual(numbers.Order()))
        {
            throw new DocumentException($"{place}.blocks must be one block or one range such as '7-9'. Use one entry per place.");
        }

        if (string.IsNullOrWhiteSpace(markdown))
        {
            throw new DocumentException($"{place}.content must not be empty. Use delete_blocks to remove blocks.");
        }

        KeepFieldsWhole(numbers, place);
        editor.RememberLook(numbers[0]);
        _replaced.Add((place, numbers[0], Claim(numbers, place), markdown));
    }

    public void PlanTable(TableChangeInput change, string place)
    {
        if (change.Block < 1 || change.Block > editor.Blocks.Count)
        {
            throw new DocumentException($"{place}.block must be between 1 and {editor.Blocks.Count}, as shown by read_docx.");
        }

        if (!editor.Blocks[change.Block - 1].IsTable)
        {
            var tables = editor.Blocks.Where(block => block.IsTable).Select(block => block.Number).ToList();
            throw new DocumentException($"{place}: block {change.Block} is not a table. " + (tables.Count == 0 ? "The document has none." : $"Tables are block {string.Join(", ", tables.Take(50))}."));
        }

        _tables.Add((place, change, editor.Blocks[change.Block - 1].Node));
    }

    private List<XElement> Claim(List<int> numbers, string place)
    {
        var nodes = numbers.ConvertAll(number => editor.Blocks[number - 1].Node);
        foreach (var (number, node) in numbers.Zip(nodes))
        {
            if (!_claimed.TryAdd(node, place))
            {
                throw new DocumentException($"Block {number} is in {_claimed[node]} and in {place}. Each block can be deleted, moved or replaced only once.");
            }
        }

        return nodes;
    }

    /// <summary>Nimmt zu einem gelöschten Block die Leerzeile dahinter mit, wenn davor auch eine steht.</summary>
    private List<int> WithGaps(List<int> numbers)
    {
        var all = numbers.ToHashSet();
        foreach (var number in numbers)
        {
            var before = number;
            while (all.Contains(before))
            {
                before--;
            }

            if (before >= 1 && number < editor.Blocks.Count && !all.Contains(number + 1)
                && IsEmpty(editor.Blocks[before - 1].Node) && IsEmpty(editor.Blocks[number].Node) && !_claimed.ContainsKey(editor.Blocks[number].Node))
            {
                all.Add(number + 1);
            }
        }

        return [.. all.Order()];
    }

    private static bool IsEmpty(XElement block) =>
        block.Name == W + "p" && block.Element(W + "pPr")?.Element(W + "sectPr") is null && block.Element(W + "pPr")?.Element(W + "pageBreakBefore") is null
        && block.Elements().Where(node => node.Name != W + "pPr").SelectMany(node => node.DescendantsAndSelf())
            .All(node => node.Name.LocalName is "r" or "proofErr" or "lastRenderedPageBreak" || node.Ancestors(W + "rPr").Any() || node.Name == W + "rPr");

    /// <summary>Ein Inhaltsverzeichnis ist ein Feld über viele Absätze. Ohne seinen Anfang oder sein Ende wäre die Datei beschädigt.</summary>
    private void KeepFieldsWhole(List<int> numbers, string place)
    {
        var wanted = numbers.ToHashSet();
        foreach (var (first, last, result) in _spans ??= Spans())
        {
            if ((wanted.Contains(last) || wanted.Any(number => number >= first && number <= result)) && !(wanted.Contains(first) && wanted.Contains(last)))
            {
                throw new DocumentException($"{place}: blocks {first}-{last} belong together, for example as a table of contents. Take all of them or none.");
            }
        }
    }

    private List<(int First, int Last, int Result)>? _spans;

    /// <summary>Felder, die in einem anderen Block enden, als sie beginnen, und der Block, in dem ihr Ergebnis anfängt.</summary>
    private List<(int First, int Last, int Result)> Spans()
    {
        var spans = new List<(int First, int Last, int Result)>();
        var open = new Stack<(int First, int Result)>();
        foreach (var (block, mark) in editor.Blocks.SelectMany(block => block.Node.Descendants(W + "fldChar").Select(mark => (block, mark))))
        {
            switch (mark.Get(W + "fldCharType"))
            {
                case "begin":
                    open.Push((block.Number, 0));
                    break;
                case "separate" when open.TryPop(out var field):
                    open.Push((field.First, block.Number));
                    break;
                case "end" when open.TryPop(out var field) && field.First != block.Number:
                    spans.Add((field.First, block.Number, field.Result > 0 ? field.Result : block.Number));
                    break;
            }
        }

        return spans;
    }

    // Ausführen

    public void Apply()
    {
        foreach (var block in _claimed.Where(entry => entry.Key.Parent is null))
        {
            var number = editor.Blocks.First(other => other.Node == block.Key).Number;
            throw new DocumentException($"{block.Value}: block {number} is already replaced by the values.");
        }

        foreach (var (place, change, table) in _tables)
        {
            if (IsDeleted(table) || IsReplaced(table))
            {
                throw new DocumentException($"{place}: block {change.Block} is also in {_claimed[table]}. Use only one of them.");
            }

            new TableChanges(editor).Change(table, change, place);
        }

        foreach (var (place, number, blocks, markdown) in _replaced)
        {
            // Stehen die Blöcke nebeneinander, lässt sich danach sagen, ob sich überhaupt etwas geändert hat.
            var (parent, before, after) = (blocks[0].Parent!, blocks[0].PreviousNode, blocks[^1].NextNode);
            var isRun = blocks.TrueForAll(block => block.Parent == parent) && blocks.Zip(blocks.Skip(1)).All(pair => pair.First.NextNode == pair.Second);
            string Text() => string.Concat((before is null ? parent.Nodes() : before.NodesAfterSelf()).TakeWhile(node => node != after).Select(node => node.ToString(SaveOptions.DisableFormatting)));
            var old = isRun ? Text() : null;
            var isRevised = blocks.Exists(ChangeReview.IsIn);
            if (!Exchange(blocks, markdown, number) && old is not null && old == Text())
            {
                editor.Warnings.Add($"{place}: the content says the same as the block does now, so nothing was changed."
                    + (isRevised ? " To accept or reject its tracked changes, use accept_changes or reject_changes." : ""));
            }
        }

        foreach (var (blocks, target) in _moved)
        {
            if (editor.Revisions is null)
            {
                editor.Removal.Take(blocks);
                target.Moved.AddRange(blocks);
                continue;
            }

            foreach (var block in blocks)
            {
                var copy = editor.Copy(block);
                target.Moved.AddRange(copy);
                if (copy.Count > 0)
                {
                    Successors[block] = copy[0];
                }
            }

            var comments = blocks.Descendants(W + "commentReference").Select(node => node.Get(W + "id")).ToList();
            if (comments.Count > 0)
            {
                editor.Warnings.Add($"Comment {string.Join(", ", comments)} stays at the old place of the moved text and disappears when the user accepts the change. track_changes=false moves comments along.");
            }

            editor.Removal.Delete(blocks);
        }

        if (_deleted.Count > 0)
        {
            editor.Removal.Delete(_deleted);
        }
    }

    // Austauschen

    /// <summary>
    /// Bringt Blöcke auf eine neue Fassung. Absätze und Tabellen, die einander entsprechen, behalten Format, Kommentare und
    /// unveränderte Wörter. Der Rest kommt neu hinzu oder fällt weg.
    /// </summary>
    /// <returns>Ob sich der Text einer Fuß- oder Endnote geändert hat. Das sieht man den Blöcken nicht an.</returns>
    private bool Exchange(List<XElement> old, string markdown, int number)
    {
        editor.Removal.Remember(old);
        var known = new ReadBack(_parts, old);
        var rewriter = new ParagraphRewriter(editor, known.Keepsakes);
        var tables = new TableChanges(editor);
        var text = known.Prepare(markdown, number);
        known.WarnAboutLosses(editor, $"Block {number}");
        // Zuerst die Noten: Wandert ihr Verweis an eine andere Stelle, nimmt er den neuen Text mit.
        var hasNewNotes = false;
        foreach (var (mark, note) in known.Notes)
        {
            hasNewNotes |= editor.Notes.Change(mark, note, $"Block {number}, [^{mark}]");
        }

        var anchor = new XElement(W + "p");
        old[0].AddBeforeSelf(anchor);
        var now = editor.Render(anchor, text, number, old);
        anchor.Remove();
        if (now.Count == 0)
        {
            throw new DocumentException($"replace_blocks: the content for block {number} contains no text.");
        }

        if (now.Count > 1 && now[1].Name == W + "tbl" && now[0].Name == W + "p" && !now[0].Descendants(W + "r").Any())
        {
            // Ebenso der Absatz, der sie vom Text davor trennt.
            now[0].Remove();
            now.RemoveAt(0);
        }

        if (now.Count > 1 && now[^2].Name == W + "tbl" && (old[^1].Name == W + "tbl" || old[^1].ElementsAfterSelf().FirstOrDefault()?.Name == W + "p"))
        {
            // Der Absatz, der eine neue Tabelle vom folgenden Text trennt, ist hier schon da oder war nie nötig.
            now[^1].Remove();
            now.RemoveAt(now.Count - 1);
        }

        var pairs = Align(old, now, tables, rewriter);
        var fresh = new List<XElement>();
        // Neues ohne Gegenstück steht vor dem nächsten Block, der bleibt, sonst hinter dem letzten.
        XElement? next = null;
        foreach (var node in now.AsEnumerable().Reverse())
        {
            if (pairs.TryGetValue(node, out var partner))
            {
                next = partner;
                continue;
            }

            node.Remove();
            if (next is null)
            {
                old[^1].AddAfterSelf(node);
            }
            else
            {
                next.AddBeforeSelf(node);
            }

            next = node;
            fresh.Insert(0, node);
        }

        fresh.SelectMany(node => node.DescendantsAndSelf(W + "p")).ToList().ForEach(rewriter.Restore);
        if (old.Exists(TableChanges.HasMergedCells))
        {
            fresh.Where(node => node.Name == W + "tbl").ToList().ForEach(TableChanges.Merge);
        }

        foreach (var (node, partner) in pairs)
        {
            if (partner.Name == W + "tbl")
            {
                tables.Rewrite(partner, node, rewriter);
            }
            else
            {
                Relayout(partner, node, (old.Count == 1 && now.Count == 1) || Alignment.Likeness(rewriter.Words(partner, isNew: false), rewriter.Words(node, isNew: true)) > 0.3);
                rewriter.Rewrite(partner, node);
            }

            node.Remove();
        }

        editor.Revisions?.MarkAsNew(fresh, null);
        var gone = old.Except(pairs.Values).ToList();
        foreach (var node in gone)
        {
            var successor = now[Math.Min(old.IndexOf(node), now.Count - 1)];
            Successors[node] = pairs.GetValueOrDefault(successor) ?? successor;
        }

        if (gone.Exists(node => node.Name == W + "tbl") && fresh.Exists(node => node.Name == W + "tbl"))
        {
            editor.Warnings.Add($"Block {number}: the table was built anew, because its columns or merged cells changed. Borders, colors and widths of the old table are lost. To keep them, use change_tables instead.");
        }

        if (gone.Count > 0)
        {
            editor.Removal.Delete(gone);
        }

        return hasNewNotes;
    }

    /// <summary>
    /// Der alte Absatz behält sein Format, wenn der neue dieselbe Aufgabe hat. Er behält es auch, wenn der neue nur sein
    /// Wortlaut ohne eigene Auszeichnung ist, denn read_docx zeigt Listenpunkte ohne Strich.
    /// </summary>
    private void Relayout(XElement paragraph, XElement next, bool isSame)
    {
        var styles = _parts.Styles;
        var isPlain = (_parts.ListOf(next) is not { } list || list == _parts.ListOf(new XElement(W + "p"))) && styles.HeadingLevel(next) is null && Special(next) is null;
        var isTitle = styles.HeadingLevel(next) == 1 && Special(paragraph) == "title";
        if ((isSame && (isPlain || isTitle)) || (editor.IsAlike(paragraph, next) && (isPlain || Special(next) == Special(paragraph))))
        {
            MarkdownRenderer.DropOwnChoices(next);
            return;
        }

        if (paragraph.Element(W + "pPr") is not { } properties)
        {
            paragraph.AddFirst(properties = new XElement(W + "pPr"));
        }

        editor.Revisions?.KeepFormat(properties);
        properties.Elements().Where(node => node.Name.LocalName is not ("rPr" or "sectPr" or "framePr" or "pPrChange")).Remove();
        foreach (var property in next.Element(W + "pPr")?.Elements().Where(node => node.Name.LocalName is not ("rPr" or "sectPr" or "pPrChange")).ToList() ?? [])
        {
            properties.Place(new XElement(property), WordEditor.ParagraphOrder);
        }
    }

    /// <summary>Eine besondere Formatvorlage wie Titel, Zitat oder Beschriftung.</summary>
    private string? Special(XElement paragraph) =>
        _parts.Styles.Chain(_parts.Styles.OfParagraph(paragraph)).Select(style => style.Name.ToLowerInvariant())
            .FirstOrDefault(name => name is "title" or "subtitle" or "caption" or "quote" or "intense quote" or "code" or "html preformatted");

    /// <summary>Ordnet neuen Blöcken die alten zu, die ihnen am ähnlichsten sind.</summary>
    private Dictionary<XElement, XElement> Align(List<XElement> old, List<XElement> now, TableChanges tables, ParagraphRewriter rewriter)
    {
        var (oldWords, newWords) = (old.ConvertAll(node => rewriter.Words(node, isNew: false)), now.ConvertAll(node => rewriter.Words(node, isNew: true)));
        // Absätze, in denen ein Feld beginnt oder endet, das über mehrere reicht, fallen nur im Ganzen weg.
        var isPart = old.ConvertAll(node => node.Descendants(W + "fldChar").Sum(mark => mark.Get(W + "fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 }) != 0);
        // Der letzte Absatz eines Abschnitts oder des Dokuments lässt sich nicht löschen, also nimmt er den letzten neuen auf.
        var isAtEnd = old[^1].Name == W + "p" && now[^1].Name == W + "p" && !isPart[^1]
            && (old[^1].Element(W + "pPr")?.Element(W + "sectPr") is not null || editor.IsLast(old[^1]));
        var (oldCount, newCount) = isAtEnd ? (old.Count - 1, now.Count - 1) : (old.Count, now.Count);
        var pairs = Alignment.Find(oldCount, newCount, Score);
        if (isAtEnd)
        {
            pairs.Add((old.Count - 1, now.Count - 1));
        }

        return pairs.ToDictionary(pair => now[pair.New], pair => old[pair.Old]);

        double Score(int i, int j)
        {
            var (one, other) = (old[i], now[j]);
            if (one.Name != other.Name || isPart[i] || (one.Name == W + "tbl" && !tables.CanRewrite(one, other, rewriter)))
            {
                return -1;
            }

            var alike = Alignment.Likeness(oldWords[i], newWords[j]);
            return alike > 0.3 ? alike : one.Name == W + "tbl" || editor.IsAlike(one, other) || (old.Count == 1 && now.Count == 1) ? alike + 0.01 : -1;
        }
    }
}

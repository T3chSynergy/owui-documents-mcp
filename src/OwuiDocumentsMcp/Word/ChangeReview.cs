using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Nimmt Überarbeitungen an oder lehnt sie ab, die schon im Dokument stehen, so wie Word es auf der Registerkarte
/// „Überprüfen“ tut. Vorgemerkt wird, solange die Nummern der Blöcke gelten. Ausgeführt wird nach allen anderen Änderungen:
/// Diese finden das Dokument so vor, wie das Modell es gelesen hat, und was der Aufruf selbst neu markiert, bleibt markiert.
/// </summary>
internal sealed class ChangeReview(WordEditor editor)
{
    private static readonly XNamespace W = Ns.W;

    private static readonly HashSet<string> Names =
    [
        "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblGridChange", "trPrChange", "tcPrChange",
        "tblPrExChange", "numberingChange", "cellIns", "cellDel", "cellMerge", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
        "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
        "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
    ];

    private readonly List<XElement> _touched = [];

    /// <summary>Überarbeitungen, über die dieser Aufruf nicht entscheidet.</summary>
    private readonly List<XElement> _open = [];

    /// <summary>Je Teil außerhalb des Textkörpers die Beziehungen von Bildern und Links, die mit ihrem Text verschwanden.</summary>
    private readonly Dictionary<string, HashSet<string>> _links = [];
    private int _accepted;
    private int _rejected;
    private int _left;
    private bool _isPlanned;
    private (string Accepted, string Rejected) _places = ("", "");

    private enum Kind
    {
        /// <summary>Eingefügter, gelöschter oder verschobener Text.</summary>
        Text,

        /// <summary>Eine eingefügte oder gelöschte Absatzmarke: Zwei Absätze wurden getrennt oder verbunden.</summary>
        ParagraphMark,
        Row,

        /// <summary>Eine einzelne Zelle, wie sie beim Einfügen oder Löschen einer Spalte markiert wird.</summary>
        Cell,

        /// <summary>Ein Vermerk ohne eigenen Inhalt, etwa zu einer Nummerierung.</summary>
        Note,

        /// <summary>Geändertes Format. Der alte Stand steht im Element.</summary>
        Format,

        /// <summary>Anfang oder Ende einer Verschiebung.</summary>
        MoveRange,

        /// <summary>Ein Inhaltssteuerelement, das selbst eingefügt oder gelöscht wurde. Markiert sind sein Anfang und sein Ende.</summary>
        Control,

        /// <summary>Verbundene Tabellenzellen und Formeln. Das kann nur Word.</summary>
        Other,
    }

    /// <summary>Die Entscheidung über eine Überarbeitung. Sie hängt am Element und übersteht so Umbauten am Dokument.</summary>
    private sealed record Verdict(bool IsAccepted);

    /// <summary>Ob Text aus dem Dokument verschwand. Dann können Kommentare, Fußnoten und Bilder verwaist sein.</summary>
    public bool HasRemovedText { get; private set; }

    /// <summary>Ob sich am Dokument etwas geändert hat.</summary>
    public bool HasResolved => _accepted + _rejected > 0;

    /// <summary>Ob in diesem Block eine Überarbeitung steht.</summary>
    public static bool IsIn(XElement block) => block.DescendantsAndSelf().Any(IsRevision);

    private static bool IsRevision(XElement node) => node.Name.Namespace == W && Names.Contains(node.Name.LocalName);

    private static bool IsInsertion(XElement node) =>
        node.Name.LocalName is "ins" or "moveTo" or "cellIns" || node.Name.LocalName.StartsWith("customXmlIns", StringComparison.Ordinal)
        || node.Name.LocalName.StartsWith("customXmlMoveTo", StringComparison.Ordinal);

    /// <summary>Ob der Inhalt nach der Entscheidung im Dokument steht.</summary>
    private static bool Stays(XElement node, Verdict verdict) => IsInsertion(node) == verdict.IsAccepted;

    private static Kind KindOf(XElement node) => node.Name.LocalName switch
    {
        "ins" or "del" or "moveFrom" or "moveTo" => node.Parent?.Name.LocalName switch
        {
            "rPr" => node.Parent.Parent?.Name == W + "pPr" && node.Parent.Parent.Parent?.Name == W + "p" ? Kind.ParagraphMark : Kind.Note,
            "trPr" => Kind.Row,
            "numPr" => Kind.Note,
            "ctrlPr" => Kind.Other,
            _ => Kind.Text,
        },
        "numberingChange" => Kind.Note,
        "cellIns" or "cellDel" => node.Parent?.Parent?.Name == W + "tc" ? Kind.Cell : Kind.Other,
        "moveFromRangeStart" or "moveFromRangeEnd" or "moveToRangeStart" or "moveToRangeEnd" => Kind.MoveRange,
        var name when name.StartsWith("customXml", StringComparison.Ordinal) => Kind.Control,
        var name when name.EndsWith("Change", StringComparison.Ordinal) => Kind.Format,
        _ => Kind.Other,
    };

    /// <summary>Textkörper, Kopf- und Fußzeilen, Fuß- und Endnoten.</summary>
    private IEnumerable<(string Part, XElement Root)> Places() => editor.Parts.TextRoots().Concat(
        new[] { "footnotes", "endnotes" }.SelectMany(kind => editor.Parts.Package.Related(editor.Parts.Main, kind).Take(1)).Select(part => (part, editor.Parts.Package.Tree(part))));

    private List<XElement> Roots() => [.. Places().Select(place => place.Root)];

    private List<XElement> Pending() => [.. Roots().SelectMany(root => root.Descendants()).Where(node => node.Annotation<Verdict>() is not null)];

    // Vormerken

    /// <param name="accept">"all" oder Blöcke wie "4,7-9".</param>
    /// <param name="reject">Ebenso. Blöcke gehen vor "all".</param>
    public void Plan(string? accept, string? reject)
    {
        var (accepted, rejected) = (Scope(accept, "accept_changes"), Scope(reject, "reject_changes"));
        if (accepted is null && rejected is null)
        {
            return;
        }

        if (accepted is { Count: 0 } && rejected is { Count: 0 })
        {
            throw new DocumentException("accept_changes and reject_changes cannot both be 'all'. Name the blocks for one of them.");
        }

        if (accepted?.Intersect(rejected ?? []).ToList() is { Count: > 0 } both)
        {
            throw new DocumentException($"Block {Selection.Show(both)} is in accept_changes and in reject_changes. A block can only be in one of them.");
        }

        _isPlanned = true;
        static string Place(List<int>? own, List<int>? other) => own is { Count: > 0 } ? $"block {Selection.Show(own)}" : other is { Count: > 0 } ? "all other blocks" : "the whole document";
        _places = (Place(accepted, rejected), Place(rejected, accepted));
        var changed = editor.Blocks.Where(block => IsIn(block.Node) || NotesOf(block.Node).Any(IsRevision)).Select(block => block.Number).ToList();
        foreach (var (numbers, isAccepted, place) in new[] { (accepted, true, "accept_changes"), (rejected, false, "reject_changes") })
        {
            if (numbers is not { Count: > 0 })
            {
                continue;
            }

            if (!numbers.Intersect(changed).Any())
            {
                throw new DocumentException($"{place}: block {Selection.Show(numbers)} has no tracked changes. "
                    + (changed.Count > 0 ? $"Tracked changes are in {Blocks(changed)}." : "The document has none in its text."));
            }

            foreach (var block in numbers.Select(number => editor.Blocks[number - 1].Node))
            {
                // Eine Einfügung kann auch mehrere Blöcke umschließen. Fuß- und Endnoten gehören zu dem Block, der auf sie verweist.
                Decide(block.DescendantsAndSelf().Concat(block.Ancestors()).Concat(NotesOf(block)), isAccepted);
            }
        }

        // "all" gilt für alles, was die andere Angabe nicht nennt.
        if (accepted is { Count: 0 } || rejected is { Count: 0 })
        {
            Decide(Roots().SelectMany(root => root.Descendants()), accepted is { Count: 0 });
        }

        KeepMovesWhole();
        _open.AddRange(Roots().SelectMany(root => root.Descendants()).Where(node => IsRevision(node) && node.Annotation<Verdict>() is null));
    }

    /// <summary>Der Inhalt der Fuß- und Endnoten, auf die ein Block verweist.</summary>
    private IEnumerable<XElement> NotesOf(XElement block) => new[] { "footnote", "endnote" }.SelectMany(kind =>
        block.Descendants(W + $"{kind}Reference").Select(reference => reference.Get(W + "id")).ToList() is { Count: > 0 } ids
            ? editor.Parts.Part($"{kind}s")?.Elements(W + kind).Where(note => ids.Contains(note.Get(W + "id"))).SelectMany(note => note.Descendants()) ?? []
            : []);

    /// <summary>Die genannten Blöcke. Eine leere Liste steht für alle, null für keine Angabe.</summary>
    private List<int>? Scope(string? wanted, string place) => (wanted ?? "").Trim().Trim('[', ']', '"', '\'').ToLowerInvariant() switch
    {
        "" or "false" or "none" => null,
        "all" or "true" or "*" => [],
        _ => Selection.Parse(wanted!, editor.Blocks.Count, place, "blocks") is { Count: > 0 } numbers ? numbers : null,
    };

    private static void Decide(IEnumerable<XElement> nodes, bool isAccepted)
    {
        foreach (var node in nodes.Where(node => IsRevision(node) && node.Annotation<Verdict>() is null).ToList())
        {
            node.AddAnnotation(new Verdict(isAccepted));
        }
    }

    /// <summary>
    /// Eine Verschiebung steht an zwei Stellen: am alten Ort und am neuen. Word versteht sie nur als Ganzes. Wer eine Hälfte
    /// annimmt oder ablehnt, entscheidet deshalb über beide.
    /// </summary>
    private void KeepMovesWhole()
    {
        foreach (var root in Roots())
        {
            var open = new List<(bool IsFrom, string Id, string Name)>();
            var moves = new Dictionary<string, List<XElement>>();
            foreach (var node in root.Descendants().Where(node => node.Name.Namespace == W))
            {
                var isFrom = node.Name.LocalName.StartsWith("moveFrom", StringComparison.Ordinal);
                string? name = null;
                switch (node.Name.LocalName)
                {
                    case "moveFromRangeStart" or "moveToRangeStart":
                        name = node.Get(W + "name") ?? "";
                        open.Add((isFrom, node.Get(W + "id") ?? "", name));
                        break;
                    case "moveFromRangeEnd" or "moveToRangeEnd":
                        var start = open.FindLastIndex(range => range.IsFrom == isFrom && range.Id == node.Get(W + "id"));
                        if (start >= 0)
                        {
                            name = open[start].Name;
                            open.RemoveAt(start);
                        }

                        break;
                    case "moveFrom" or "moveTo":
                        name = open.FindLast(range => range.IsFrom == isFrom) is { Name: { } current } ? current : null;
                        break;
                }

                if (name is not null)
                {
                    (moves.TryGetValue(name, out var parts) ? parts : moves[name] = []).Add(node);
                }
            }

            foreach (var parts in moves.Values)
            {
                if (parts.Select(node => node.Annotation<Verdict>()).FirstOrDefault(verdict => verdict is not null) is { } verdict)
                {
                    Decide(parts, verdict.IsAccepted);
                }
            }
        }
    }

    // Ausführen

    public void Apply()
    {
        if (!_isPlanned)
        {
            return;
        }

        // Zuerst alles, was mit seinem Inhalt verschwindet. Was darin steht, erledigt sich damit.
        var gone = new HashSet<XElement>();
        var emptied = new List<XElement>();
        foreach (var node in Pending())
        {
            var verdict = node.Annotation<Verdict>()!;
            var kind = KindOf(node);
            if (kind is not (Kind.Text or Kind.Row or Kind.Cell) || Stays(node, verdict) || node.Ancestors().Any(gone.Contains))
            {
                continue;
            }

            // Die Markierung einer Zeile oder Zelle steht in deren Eigenschaften.
            var content = kind == Kind.Text ? node : node.Parent!.Parent!;
            emptied.AddRange(content.Ancestors().Where(outer => outer.Name == W + "tr" || outer.Name == W + "tbl").Take(kind == Kind.Text ? 0 : 2));
            Drop(content);
            gone.Add(content);
            Count(verdict);
        }

        // Eine Zeile ohne Zellen und eine Tabelle ohne Zeilen gibt es nicht. Innere zuerst.
        foreach (var shell in emptied.Distinct().OrderByDescending(shell => shell.Ancestors().Count()))
        {
            if (shell.Parent is not null && !shell.Ancestors().Any(gone.Contains) && !shell.Descendants(W + (shell.Name == W + "tr" ? "tc" : "tr")).Any())
            {
                Drop(shell);
                gone.Add(shell);
            }
        }

        foreach (var node in Pending())
        {
            Settle(node, node.Annotation<Verdict>()!);
        }

        // Von hinten nach vorn, damit Text über mehrere wegfallende Absatzmarken hinweg in der richtigen Reihenfolge ankommt.
        foreach (var mark in Pending().Where(node => KindOf(node) == Kind.ParagraphMark).Reverse())
        {
            var verdict = mark.Annotation<Verdict>()!;
            var (stays, paragraph) = (Stays(mark, verdict), mark.Parent!.Parent!.Parent!);
            Take(mark);
            Count(verdict);
            if (!stays)
            {
                Join(paragraph);
            }
        }

        // Kennungen von Beziehungen gelten je Teil. Was im Textkörper frei wird, räumt Removal auf.
        var dropped = 0;
        foreach (var (part, ids) in _links)
        {
            var used = editor.Parts.Package.Tree(part).DescendantsAndSelf().Attributes().Select(attribute => attribute.Value).ToHashSet();
            foreach (var id in ids.Where(id => !used.Contains(id)))
            {
                editor.Parts.Package.DropRelation(part, id);
                dropped++;
            }
        }

        if (dropped > 0)
        {
            editor.Parts.Package.RemoveUnused();
        }

        // Leere Eigenschaften einer Tabellenzeile lässt das Format nicht zu. Die übrigen wären nur Ballast.
        foreach (var properties in _touched.Where(node => node.Parent is not null && !node.HasElements && !node.HasAttributes && node.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)).ToList())
        {
            var outer = properties.Parent!;
            properties.Remove();
            if (outer.Name == W + "pPr" && !outer.HasElements && !outer.HasAttributes)
            {
                outer.Remove();
            }
        }
    }

    /// <summary>Sagt dem Modell, was geschehen ist und was noch offen ist.</summary>
    public void Report(List<string> notes, List<string> warnings)
    {
        if (!_isPlanned)
        {
            return;
        }

        // Zahlen stünden hier nur scheinbar genau: Eine Verschiebung besteht aus vier Markierungen, ein neuer Absatz aus zweien.
        var done = new[] { (Count: _accepted, Verb: "accepted", Scope: _places.Accepted), (Count: _rejected, Verb: "rejected", Scope: _places.Rejected) }
            .Where(part => part.Count > 0).Select(part => $"{part.Verb} in {part.Scope}").ToList();
        // Was der Aufruf selbst neu markiert hat, zählt hier nicht. Davon berichtet ein eigener Hinweis.
        var roots = Roots();
        var open = _open.Where(node => node.Ancestors().Any(roots.Contains)).ToList();
        if (done.Count > 0)
        {
            notes.Add($"Tracked changes were {string.Join(" and ", done)}. {Remaining(open)}");
        }
        else if (open.Count == 0 && _left == 0)
        {
            notes.Add("accept_changes and reject_changes changed nothing, because the document has no tracked changes.");
        }

        if (_left > 0)
        {
            warnings.Add($"{_left} tracked changes to merged table cells or formulas are still open. Only Word can accept or reject these. Tell the user.");
        }
    }

    /// <summary>
    /// Was offen bleibt, mit den Blocknummern der neuen Datei: Ein weiterer Aufruf baut auf ihr auf, und dort zählen die
    /// Blöcke anders, sobald ein Absatz weggefallen ist. "Offen" steht ausdrücklich da, weil ein Modell eine nicht
    /// angenommene Überarbeitung sonst für abgelehnt hält.
    /// </summary>
    private string Remaining(List<XElement> open)
    {
        if (open.Count == 0)
        {
            return _left > 0 ? "Others are still open, see the warnings." : "None remain in the document.";
        }

        var numbers = editor.Parts.Blocks().ToDictionary(block => block.Node, block => block.Number);
        var (places, loose) = (new SortedSet<int>(), new HashSet<XElement>());
        foreach (var node in open)
        {
            // Eine Markierung steht in einem Block oder umschließt mehrere. Anfang und Ende einer Verschiebung stehen oft
            // zwischen den Blöcken. Sie zählen nicht eigens: Wer einen Block der Verschiebung nennt, entscheidet auch über sie.
            var blocks = node.AncestorsAndSelf().Where(numbers.ContainsKey).Take(1).Concat(node.Descendants().Where(numbers.ContainsKey)).ToList();
            blocks.ForEach(block => places.Add(numbers[block]));
            if (blocks.Count == 0 && KindOf(node) != Kind.MoveRange)
            {
                loose.Add(node);
            }
        }

        // Eine Fuß- oder Endnote gehört zu dem Block, der auf sie verweist. Was dann noch übrig ist, steht außerhalb der
        // Blöcke, etwa in Kopf- und Fußzeilen oder in der Seiteneinrichtung.
        var noted = new HashSet<XElement>();
        foreach (var (block, number) in loose.Count > 0 ? numbers : [])
        {
            var own = NotesOf(block).Where(loose.Contains).ToList();
            if (own.Count > 0)
            {
                places.Add(number);
                noted.UnionWith(own);
            }
        }

        const string Outside = "places outside the blocks such as headers and footers, which only 'all' reaches.";
        if (places.Count == 0)
        {
            return loose.Count > 0 ? $"Still open, neither accepted nor rejected: {Outside}" : Remaining([]);
        }

        // Derselbe Block kann jetzt die Nummer tragen, die der Aufruf gerade für einen anderen genannt hat.
        var before = editor.Blocks.ToDictionary(block => block.Node, block => block.Number);
        var isShifted = numbers.Any(block => places.Contains(block.Value) && before.TryGetValue(block.Key, out var old) && old != block.Value);
        return $"Still open, neither accepted nor rejected: {Blocks(places, " of the new file")}."
            + (isShifted ? " Block numbers have shifted: these are the new ones." : "")
            + (loose.Count > noted.Count ? $" Also open: {Outside}" : "");
    }

    /// <summary>Blöcke, die eine Meldung aufzählt, z. B. "block 2-5, 8". Von sehr vielen nur der Anfang.</summary>
    private static string Blocks(IEnumerable<int> numbers, string where = "")
    {
        var (text, rest) = Selection.Start(numbers);
        return $"block {text}{where}{(rest > 0 ? $" and {rest} more blocks after these" : "")}";
    }

    private void Count(Verdict verdict)
    {
        if (verdict.IsAccepted)
        {
            _accepted++;
        }
        else
        {
            _rejected++;
        }
    }

    /// <summary>Löst eine Überarbeitung auf, deren Inhalt im Dokument bleibt.</summary>
    private void Settle(XElement node, Verdict verdict)
    {
        switch (KindOf(node))
        {
            case Kind.Text:
                if (!IsInsertion(node))
                {
                    Revive(node);
                }

                var content = node.Nodes().ToList();
                content.ForEach(inner => inner.Remove());
                node.ReplaceWith(content);
                break;
            case Kind.Row or Kind.Cell:
                Take(node);
                break;
            case Kind.Note:
                // Eine abgelehnte neue Nummerierung fällt ganz weg.
                Take(!verdict.IsAccepted && node.Name == W + "ins" && node.Parent?.Name == W + "numPr" ? node.Parent : node);
                break;
            case Kind.Format:
                if (verdict.IsAccepted)
                {
                    Take(node);
                }
                else
                {
                    Restore(node);
                }

                break;
            case Kind.MoveRange:
                node.Remove();
                return;
            case Kind.Control:
                if (node.Parent is null)
                {
                    return; // Mit dem zugehörigen Anfang schon erledigt.
                }

                var name = node.Name.LocalName;
                var end = name.EndsWith("RangeStart", StringComparison.Ordinal)
                    ? node.Ancestors().Last().Descendants(W + (name[..^5] + "End")).FirstOrDefault(other => other.Get(W + "id") == node.Get(W + "id"))
                    : null;
                var (control, isOpening) = ControlOf(node, end);
                if (control is not null && !Stays(node, verdict))
                {
                    var kept = Inside(control).Nodes().Where(part => part is not XElement { Name.LocalName: "customXmlPr" }).ToList();
                    kept.ForEach(part => part.Remove());
                    control.ReplaceWith(kept);
                }

                node.Remove();
                end?.Remove();
                if (!isOpening)
                {
                    return; // Die Markierung am Ende des Steuerelements sagt dasselbe noch einmal.
                }

                break;
            case Kind.Other:
                node.RemoveAnnotations<Verdict>();
                _left++;
                return;
            default:
                return; // Absatzmarken kommen zum Schluss an die Reihe.
        }

        Count(verdict);
    }

    /// <summary>
    /// Das Steuerelement zu einer Markierung. Word markiert seinen Anfang von vor dem Element bis zum Beginn des Inhalts und
    /// sein Ende vom Schluss des Inhalts bis hinter das Element.
    /// </summary>
    private static (XElement? Control, bool IsOpening) ControlOf(XElement start, XElement? end)
    {
        static bool IsControl(XElement? node) => node is not null && (node.Name == W + "sdt" || node.Name == W + "customXml");
        if (end is null)
        {
            return (null, false);
        }

        if (start.ElementsAfterSelf().FirstOrDefault() is { } next && IsControl(next) && end.Parent == Inside(next))
        {
            return (next, true);
        }

        var outer = start.Parent is { } inner && inner.Name == W + "sdtContent" ? inner.Parent : start.Parent;
        return IsControl(outer) && start.Parent == Inside(outer!) && end.ElementsBeforeSelf().LastOrDefault() == outer ? (outer, false) : (null, false);
    }

    /// <summary>Wo der Inhalt eines Steuerelements steht. Ältere Dokumente kennen auch Elemente, die ihn direkt enthalten.</summary>
    private static XElement Inside(XElement control) => control.Element(W + "sdtContent") ?? control;

    private void Take(XElement node)
    {
        if (node.Parent is { } parent)
        {
            _touched.Add(parent);
            node.Remove();
        }
    }

    /// <summary>Gelöschter Text, der bleibt, ist wieder gewöhnlicher Text.</summary>
    private static void Revive(XElement deletion)
    {
        foreach (var text in deletion.Descendants().Where(node => node.Name == W + "delText" || node.Name == W + "delInstrText").ToList())
        {
            // Was darin ein weiteres Mal gelöscht wurde, bleibt gelöscht, bis auch darüber entschieden ist.
            if (text.Ancestors().TakeWhile(outer => outer != deletion).All(outer => outer.Name != W + "del"))
            {
                text.Name = W + (text.Name.LocalName == "delText" ? "t" : "instrText");
            }
        }
    }

    /// <summary>Setzt ein Format auf den Stand vor der Änderung zurück.</summary>
    private static void Restore(XElement change)
    {
        var current = change.Parent!;
        // Was der alte Stand nicht kennen kann: Markierungen der Absatzmarke oder Zeile, die Seiteneinrichtung, Kopf- und Fußzeilen.
        var kept = current.Elements().Where(node => node != change && (current.Name.LocalName, node.Name.LocalName) is
            ("rPr", "ins" or "del" or "moveFrom" or "moveTo") or ("pPr", "rPr" or "sectPr") or ("sectPr", "headerReference" or "footerReference") or ("trPr", "ins" or "del")).ToList();
        var old = change.Elements().FirstOrDefault()?.Elements().ToList() ?? [];
        kept.ForEach(node => node.Remove());
        old.ForEach(node => node.Remove());
        current.RemoveNodes();
        var isKeptFirst = current.Name.LocalName is "rPr" or "sectPr";
        current.Add(isKeptFirst ? kept : old, isKeptFirst ? old : kept);
    }

    /// <summary>Nimmt Text, eine Tabellenzeile oder eine leere Tabelle aus dem Dokument.</summary>
    private void Drop(XElement node)
    {
        // Ein Kommentar, der schon vor dem Text beginnt, behält seinen Verweis.
        foreach (var reference in node.Descendants(W + "commentReference").ToList())
        {
            var id = reference.Get(W + "id");
            if (reference.Parent is { } run && run.Name == W + "r" && run != node && node.Ancestors().Last().Descendants(W + "commentRangeStart")
                .Any(start => start.Get(W + "id") == id && !start.Ancestors().Contains(node)))
            {
                run.Remove();
                node.AddBeforeSelf(run);
            }
        }

        // Anfang oder Ende einer Textmarke oder eines Kommentars, dessen Gegenstück außerhalb steht, bleibt im Dokument.
        var marks = node.Descendants().Where(inner => inner.Name.Namespace == W
            && inner.Name.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd").ToList();
        foreach (var half in marks.GroupBy(mark => (Kind: mark.Name.LocalName[..4], Id: mark.Get(W + "id"))).Where(pair => pair.Count() == 1).Select(pair => pair.Single()))
        {
            half.Remove();
            node.AddBeforeSelf(half);
        }

        if (node.Ancestors().Contains(editor.Parts.Body))
        {
            editor.Removal.Remember([node]);
        }
        else if (Places().FirstOrDefault(place => node.Ancestors().Contains(place.Root)) is { Part: { } part })
        {
            var ids = node.DescendantsAndSelf().Attributes().Where(attribute => attribute.Name.Namespace == Ns.R || attribute.Name.LocalName == "relid").Select(attribute => attribute.Value);
            (_links.TryGetValue(part, out var known) ? known : _links[part] = []).UnionWith(ids);
        }

        node.Remove();
        HasRemovedText = true;
    }

    /// <summary>Ohne ihre Absatzmarke gehört der Text zum folgenden Absatz und übernimmt dessen Format, wie in Word.</summary>
    private void Join(XElement paragraph)
    {
        static bool IsBlock(XElement node) => node.Name.Namespace == W && node.Name.LocalName is "p" or "tbl" or "sdt" or "customXml";
        var properties = paragraph.Element(W + "pPr");
        if (properties?.Element(W + "sectPr") is not null)
        {
            return; // Der Absatz trägt eine Seiteneinrichtung und bleibt deshalb stehen.
        }

        var content = paragraph.Elements().Where(node => node != properties).ToList();
        var (previous, next) = (paragraph.ElementsBeforeSelf().LastOrDefault(IsBlock), paragraph.ElementsAfterSelf().FirstOrDefault(IsBlock));
        if (next?.Name == W + "p")
        {
            content.ForEach(node => node.Remove());
            if (next.Element(W + "pPr") is { } other)
            {
                other.AddAfterSelf(content);
            }
            else
            {
                next.AddFirst(content);
            }

            paragraph.Remove();
            return;
        }

        // Vor einer Tabelle und am Ende gibt es keinen Absatz zum Verbinden. Ein leerer Absatz fällt trotzdem weg, denn vor der
        // Überarbeitung gab es ihn nicht. Nur als letzter Absatz hinter einer Tabelle oder als einziger bleibt er: Eine
        // Tabellenzelle braucht einen Absatz am Ende.
        var hasText = content.Exists(node => node.DescendantsAndSelf().Any(inner => inner.Name == W + "r" || inner.Name.Namespace == Ns.M));
        if (!hasText && (next is not null || (previous is not null && previous.Name != W + "tbl")))
        {
            Drop(paragraph);
        }
    }
}

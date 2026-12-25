using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Nimmt Absätze und Tabellen aus dem Dokument, ohne den Rest zu beschädigen: Seiteneinrichtung, Textmarken und Kommentare,
/// die über den Block hinausreichen, bleiben erhalten.
/// </summary>
internal sealed partial class Removal(WordParts parts, Func<Revisions?> revisions, List<string> warnings)
{
    private static readonly XNamespace W = Ns.W;
    private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";

    private readonly HashSet<string> _comments = [];
    private readonly HashSet<string> _bookmarks = [];
    private readonly HashSet<string> _relations = [];
    private readonly HashSet<(string Kind, string Id)> _notes = [];

    /// <summary>Entfernt Blöcke oder markiert sie als gelöscht.</summary>
    public void Delete(IReadOnlyList<XElement> blocks)
    {
        Remember(blocks);
        var ends = KeepSections(blocks);
        if (revisions() is not { } tracked)
        {
            Detach(blocks);
            return;
        }

        foreach (var block in blocks)
        {
            tracked.DeleteBlock(block);
            if (block.Element(W + "pPr")?.Element(W + "sectPr") is not null && !ends.Contains(block))
            {
                tracked.KeepEnd(block);
            }
        }

        var gone = blocks.ToHashSet();
        foreach (var control in Controls(blocks).Where(control => control.Element(W + "sdtContent")!.Descendants().Where(IsBlock).All(node => IsWithin(node, gone))).ToList())
        {
            tracked.DeleteControl(control);
        }
    }

    /// <summary>Nimmt Blöcke heraus, um sie an anderer Stelle einzusetzen.</summary>
    public void Take(IReadOnlyList<XElement> blocks)
    {
        KeepSections(blocks);
        Detach(blocks);
    }

    private static bool IsBlock(XElement node) => node.Name == W + "p" || node.Name == W + "tbl";

    private static bool IsWithin(XElement node, HashSet<XElement> blocks) => node.AncestorsAndSelf().Any(blocks.Contains);

    private IEnumerable<XElement> Controls(IReadOnlyList<XElement> blocks) =>
        blocks.SelectMany(block => block.Ancestors(W + "sdt")).Distinct().Where(control => control.Element(W + "sdtContent") is not null);

    // Abschnitte

    /// <summary>
    /// Der letzte Absatz eines Abschnitts trägt dessen Seiteneinrichtung. Bleibt vom Abschnitt etwas übrig, zieht sie auf
    /// den Absatz davor um. Verschwindet er ganz, entfällt auch der Abschnittswechsel.
    /// </summary>
    /// <returns>Die Absätze, mit denen ihr ganzer Abschnitt wegfällt.</returns>
    private HashSet<XElement> KeepSections(IReadOnlyList<XElement> blocks)
    {
        var ends = new HashSet<XElement>();
        var gone = blocks.ToHashSet();
        var all = parts.Blocks().Select(block => block.Node).ToList();
        var hasRest = false;
        XElement? last = null;
        foreach (var node in all)
        {
            var section = node.Element(W + "pPr")?.Element(W + "sectPr");
            if (!gone.Contains(node))
            {
                hasRest = true;
            }
            else if (section is not null)
            {
                if (!hasRest)
                {
                    Inherit(section, Following(node));
                    ends.Add(node);
                    if (revisions() is null)
                    {
                        section.Remove();
                    }
                }
                else if (revisions() is null && last?.Name == W + "p" && last.Parent == node.Parent)
                {
                    section.Remove();
                    MarkdownRenderer.Property(last, section);
                }
            }

            if (section is not null)
            {
                hasRest = false;
            }

            last = gone.Contains(node) ? last : node;
        }

        // Am Ende des Dokuments bliebe sonst eine leere Seite zurück.
        if (!hasRest && last?.Element(W + "pPr")?.Element(W + "sectPr") is { } before && revisions() is null && parts.Body.Elements(W + "sectPr").LastOrDefault() is { } final)
        {
            before.Remove();
            final.ReplaceWith(before);
        }

        return ends;
    }

    private XElement? Following(XElement node)
    {
        var top = node.AncestorsAndSelf().First(outer => outer.Parent == parts.Body);
        return top.ElementsAfterSelf().SelectMany(next => next.DescendantsAndSelf(W + "sectPr")).FirstOrDefault(section => section.Parent!.Name != W + "sectPrChange");
    }

    /// <summary>Kopf- und Fußzeilen, die der nächste Abschnitt von diesem übernimmt, gehören jetzt ihm selbst.</summary>
    private static void Inherit(XElement section, XElement? next)
    {
        foreach (var reference in section.Elements().Where(node => node.Name == W + "headerReference" || node.Name == W + "footerReference").Reverse())
        {
            if (next is not null && !next.Elements(reference.Name).Any(node => node.Get(W + "type") == reference.Get(W + "type")))
            {
                next.AddFirst(new XElement(reference));
            }
        }
    }

    // Herausnehmen

    private void Detach(IReadOnlyList<XElement> blocks)
    {
        Rescue(blocks);
        var controls = Controls(blocks).ToList();
        foreach (var block in blocks)
        {
            // Dieser Absatz trägt noch eine Seiteneinrichtung, für die es davor keinen Platz gab.
            if (block.Element(W + "pPr")?.Element(W + "sectPr") is { } section)
            {
                section.Remove();
                block.AddBeforeSelf(new XElement(W + "p", new XElement(W + "pPr", section)));
            }

            block.Remove();
        }

        // Innere zuerst, denn ein leeres Steuerelement kann in einem anderen stehen.
        foreach (var control in controls.OrderByDescending(control => control.Ancestors().Count()))
        {
            var content = control.Element(W + "sdtContent")!;
            if (!content.Descendants().Any(IsBlock))
            {
                control.ReplaceWith(content.Elements());
            }
        }
    }

    /// <summary>Anfang oder Ende einer Textmarke oder eines Kommentars, dessen Gegenstück außerhalb steht, bleibt im Dokument.</summary>
    private void Rescue(IReadOnlyList<XElement> blocks)
    {
        static (string Kind, bool IsStart)? Side(XElement node) =>
            node.Name.Namespace != W || node.Get(W + "id") is null ? null
            : node.Name.LocalName.EndsWith("Start", StringComparison.Ordinal) ? (node.Name.LocalName[..^5] + node.Get(W + "id"), true)
            : node.Name.LocalName.EndsWith("End", StringComparison.Ordinal) ? (node.Name.LocalName[..^3] + node.Get(W + "id"), false)
            : null;

        var gone = blocks.ToHashSet();
        foreach (var reference in blocks.SelectMany(block => block.Descendants(W + "commentReference")).ToList())
        {
            // Der Verweis auf einen Kommentar kann hinter dem Absatz stehen, den er meint.
            var end = parts.Body.Descendants(W + "commentRangeEnd").FirstOrDefault(node => node.Get(W + "id") == reference.Get(W + "id"));
            if (end is not null && !IsWithin(end, gone) && end.Parent!.Name == W + "p" && reference.Parent is { } run)
            {
                run.Remove();
                end.AddAfterSelf(run);
            }
        }

        var marks = blocks.SelectMany(block => block.Descendants().Select(node => (Block: block, Node: node, Side: Side(node)))).Where(entry => entry.Side is not null).ToList();
        foreach (var pair in marks.GroupBy(entry => entry.Side!.Value.Kind).Where(group => group.Count() == 1).ToList())
        {
            var (block, node, side) = pair.Single();
            if (side!.Value.IsStart)
            {
                node.Remove();
                block.AddAfterSelf(node);
                continue;
            }

            var before = block.ElementsBeforeSelf().SelectMany(other => other.DescendantsAndSelf(W + "p")).LastOrDefault(other => !IsWithin(other, gone) && !other.Ancestors(W + "r").Any());
            var id = node.Get(W + "id");
            var reference = node.Name == W + "commentRangeEnd"
                ? block.Descendants(W + "commentReference").FirstOrDefault(other => other.Get(W + "id") == id)?.Parent : null;
            node.Remove();
            if (reference is not null && before is not null)
            {
                reference.Remove();
                before.Add(node, reference);
            }
            else
            {
                block.AddBeforeSelf(node);
            }
        }
    }

    // Aufräumen

    /// <summary>Merkt sich, was in diesen Elementen auf andere Teile der Datei verweist.</summary>
    public void Remember(IEnumerable<XElement> nodes)
    {
        foreach (var node in nodes.SelectMany(node => node.DescendantsAndSelf()))
        {
            if (node.Name == W + "commentReference")
            {
                _comments.Add(node.Get(W + "id") ?? "");
            }
            else if (node.Name == W + "footnoteReference" || node.Name == W + "endnoteReference")
            {
                _notes.Add((node.Name.LocalName[..^9], node.Get(W + "id") ?? ""));
            }
            else if (node.Name == W + "bookmarkStart" && node.Get(W + "name") is { } name)
            {
                _bookmarks.Add(name);
            }

            _relations.UnionWith(node.Attributes().Where(attribute => attribute.Name.Namespace == Ns.R || attribute.Name.LocalName == "relid").Select(attribute => attribute.Value));
        }
    }

    /// <summary>Entfernt Kommentare, Fußnoten und Bilder, auf die nach allen Änderungen nichts mehr verweist.</summary>
    /// <param name="isTextGone">Ob Text auch dann verschwand, wenn Änderungen markiert werden, etwa durch eine angenommene Löschung.</param>
    public void CleanUp(bool isTextGone = false)
    {
        WarnAboutReferences();
        if (revisions() is not null && !isTextGone)
        {
            return; // Als gelöscht markierter Text steht noch im Dokument.
        }

        CleanComments();
        foreach (var (kind, id) in _notes)
        {
            if (!parts.Body.Descendants(W + $"{kind}Reference").Any(node => node.Get(W + "id") == id)
                && parts.Part(kind + "s")?.Elements(W + kind).FirstOrDefault(node => node.Get(W + "id") == id) is { } note)
            {
                note.Remove();
            }
        }

        var used = parts.Package.Tree(parts.Main).DescendantsAndSelf().Attributes().Select(attribute => attribute.Value).ToHashSet();
        var unused = _relations.Where(id => !used.Contains(id)).ToList();
        unused.ForEach(id => parts.Package.DropRelation(parts.Main, id));
        if (unused.Count > 0)
        {
            parts.Package.RemoveUnused();
        }
    }

    private void CleanComments()
    {
        var lost = _comments.Where(id => !parts.Body.Descendants(W + "commentReference").Any(node => node.Get(W + "id") == id)).ToHashSet();
        var nodes = parts.Part("comments")?.Elements(W + "comment").Where(node => lost.Contains(node.Get(W + "id") ?? "")).ToList() ?? [];
        if (nodes.Count == 0)
        {
            return;
        }

        parts.Body.Descendants().Where(node => (node.Name == W + "commentRangeStart" || node.Name == W + "commentRangeEnd") && lost.Contains(node.Get(W + "id") ?? "")).ToList().ForEach(node => node.Remove());
        warnings.Add($"Comments on deleted text are gone too: {string.Join("; ", nodes.Take(10).Select(node => $"{node.Get(W + "id")} by {node.Get(W + "author")}"))}.");
        var threads = nodes.Descendants(W + "p").Select(paragraph => paragraph.Get(W14 + "paraId")).OfType<string>().ToHashSet();
        nodes.ForEach(node => node.Remove());
        // Word verteilt die Angaben zu einem Kommentar auf bis zu drei weitere Teile.
        var numbers = new HashSet<string>();
        foreach (var kind in new[] { "commentsExtended", "commentsIds", "commentsExtensible" })
        {
            foreach (var entry in parts.Part(kind)?.Elements().ToList() ?? [])
            {
                if (entry.Attributes().Any(attribute => (attribute.Name.LocalName == "paraId" && threads.Contains(attribute.Value))
                    || (kind == "commentsExtensible" && attribute.Name.LocalName == "durableId" && numbers.Contains(attribute.Value))))
                {
                    numbers.UnionWith(entry.Attributes().Where(attribute => attribute.Name.LocalName == "durableId").Select(attribute => attribute.Value));
                    entry.Remove();
                }
            }
        }
    }

    /// <summary>Ein Querverweis auf gelöschten Text zeigt in Word eine Fehlermeldung. Das Modell kann ihn noch umformulieren.</summary>
    private void WarnAboutReferences()
    {
        if (_bookmarks.Count == 0)
        {
            return;
        }

        bool IsGone(XElement node) => node.Ancestors(W + "del").Any();
        var kept = parts.Body.Descendants(W + "bookmarkStart").Where(mark => revisions() is not { } tracked
            || !mark.Ancestors(W + "p").Any(paragraph => tracked.Vanishes(paragraph))).Select(mark => mark.Get(W + "name")).ToHashSet();
        var places = new SortedSet<int>();
        var entries = Entries();
        foreach (var block in parts.Blocks())
        {
            var fields = block.Node.Descendants(W + "instrText").Where(node => !IsGone(node) && !entries.Contains(node)).Select(node => node.Value)
                .Concat(block.Node.Descendants(W + "fldSimple").Select(node => node.Get(W + "instr") ?? ""));
            var names = fields.Select(text => Reference().Match(text)).Where(match => match.Success).Select(match => match.Groups[1].Value);
            if (names.Any(name => !kept.Contains(name) && _bookmarks.Contains(name)))
            {
                places.Add(block.Number);
            }
        }

        if (places.Count > 0)
        {
            warnings.Add($"Cross-references in block {string.Join(", ", places.Select(place => place.ToString(CultureInfo.InvariantCulture)))} of the new file point to deleted text. Word shows an error there once fields are updated. Reword them.");
        }
    }

    /// <summary>Felder in einem Verzeichnis. Word schreibt sie neu, sobald es das Verzeichnis aktualisiert.</summary>
    private HashSet<XElement> Entries()
    {
        var found = new HashSet<XElement>();
        var open = new Stack<bool>(); // Ob das Feld ein Verzeichnis ist oder in einem liegt.
        foreach (var node in parts.Body.Descendants())
        {
            if (node.Name == W + "fldChar" && node.Get(W + "fldCharType") is { } kind and not "separate")
            {
                if (kind == "begin")
                {
                    open.Push(open.TryPeek(out var isInside) && isInside);
                }
                else
                {
                    open.TryPop(out _);
                }
            }
            else if (node.Name == W + "instrText" && open.TryPeek(out var isEntry))
            {
                if (isEntry)
                {
                    found.Add(node);
                }
                else if (node.Value.TrimStart().StartsWith("TOC", StringComparison.OrdinalIgnoreCase))
                {
                    open.Pop();
                    open.Push(true);
                }
            }
        }

        return found;
    }

    [GeneratedRegex(@"^\s*(?:REF|PAGEREF|NOTEREF)\s+""?([^\s""\\]+)", RegexOptions.IgnoreCase)]
    private static partial Regex Reference();
}

using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Ein vorhandener Kommentar. Block ist die Nummer, unter der das Modell die Stelle kennt.</summary>
internal sealed record WordComment(string Id, string Author, string Date, string Text, string? ReplyTo, bool IsResolved, int? Block);

/// <summary>
/// Ein neuer Kommentar: zu einem Block, zu einem Wortlaut (darin oder im ganzen Text) oder als Antwort auf einen anderen.
/// </summary>
internal sealed record NewComment(int? Block, string? Quote, string Text, int? ReplyTo);

/// <summary>Liest Kommentare und bringt neue an.</summary>
internal sealed partial class Comments(WordParts parts, string author)
{
    private const string Main = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
    private const string Extended = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";
    private const string ExtendedRelation = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";

    private static readonly XNamespace W = Ns.W;
    private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    private readonly List<(NewComment Comment, XElement? Block, string Place)> _open = [];

    // Lesen

    public static List<WordComment> Read(WordParts parts, IReadOnlyList<WordBlock> blocks)
    {
        var nodes = All(parts);
        if (nodes.Count == 0)
        {
            return [];
        }

        var places = Places(blocks);
        var threads = parts.Part("commentsExtended")?.Elements(W15 + "commentEx").Where(node => node.Get(W15 + "paraId") is not null)
            .GroupBy(node => node.Get(W15 + "paraId")!).ToDictionary(group => group.Key, group => group.First()) ?? [];
        var ids = nodes.Where(node => ParagraphId(node) is not null).GroupBy(node => ParagraphId(node)!)
            .ToDictionary(group => group.Key, group => group.First().Get(W + "id") ?? "");
        return
        [
            .. nodes.Select(node =>
            {
                var id = node.Get(W + "id") ?? "";
                var thread = ParagraphId(node) is { } key ? threads.GetValueOrDefault(key) : null;
                var parent = thread?.Get(W15 + "paraIdParent");
                // "Erledigt" steht am ersten Kommentar und gilt für alle Antworten.
                var first = parent is null ? thread : threads.GetValueOrDefault(parent);
                return new WordComment(
                    id,
                    node.Get(W + "author") ?? "",
                    (node.Get(W + "date") ?? "").Split('T')[0],
                    string.Join(' ', node.Descendants(W + "p").Select(WordParts.PlainText).Where(text => text.Length > 0)),
                    parent is null ? null : ids.GetValueOrDefault(parent),
                    first?.Flag(W15 + "done") == true,
                    places.TryGetValue(id, out var block) ? block : null);
            }),
        ];
    }

    private static List<XElement> All(WordParts parts) => [.. parts.Part("comments")?.Elements(W + "comment") ?? []];

    /// <summary>Über diese Kennung hängen Antworten und "erledigt" an einem Kommentar.</summary>
    private static string? ParagraphId(XElement comment) => comment.Elements(W + "p").LastOrDefault()?.Get(W14 + "paraId");

    private static Dictionary<string, int> Places(IReadOnlyList<WordBlock> blocks)
    {
        var (starts, references) = (new Dictionary<string, int>(), new Dictionary<string, int>());
        foreach (var block in blocks)
        {
            // Der Anfang kann auch zwischen zwei Absätzen stehen und gilt dann für den folgenden.
            var outside = block.Node.ElementsBeforeSelf().Reverse().TakeWhile(node => node.Name != W + "p" && node.Name != W + "tbl" && node.Name != W + "sdt");
            foreach (var node in block.Node.Descendants().Concat(outside.Where(node => node.Name == W + "commentRangeStart")))
            {
                if (node.Name == W + "commentRangeStart" || node.Name == W + "commentReference")
                {
                    (node.Name == W + "commentRangeStart" ? starts : references).TryAdd(node.Get(W + "id") ?? "", block.Number);
                }
            }
        }

        foreach (var (id, number) in references)
        {
            starts.TryAdd(id, number);
        }

        return starts;
    }

    // Anbringen

    /// <summary>
    /// Merkt neue Kommentare vor. Das geschieht vor allen Änderungen, weil die Nummern der Blöcke für das Dokument gelten,
    /// wie das Modell es gelesen hat.
    /// </summary>
    public void Plan(IEnumerable<NewComment> comments, IReadOnlyList<WordBlock> blocks)
    {
        foreach (var (index, comment) in comments.Index())
        {
            var place = $"comments[{index}]";
            if (string.IsNullOrWhiteSpace(comment.Text))
            {
                throw new DocumentException($"{place}.text must not be empty.");
            }

            if (comment.ReplyTo is null && comment.Block is null && string.IsNullOrWhiteSpace(comment.Quote))
            {
                throw new DocumentException($"{place} needs a place: `block`, `quote` or both, or `reply_to` to answer a comment.");
            }

            if (comment.ReplyTo is null && comment.Block is { } number && (number < 1 || number > blocks.Count))
            {
                throw new DocumentException($"{place}.block must be between 1 and {blocks.Count}, as shown by read_docx.");
            }

            _open.Add((comment, comment.ReplyTo is null && comment.Block is { } known ? blocks[known - 1].Node : null, place));
        }
    }

    /// <summary>
    /// Bringt an, was schon eine Stelle hat. Der Wortlaut kann der alte sein oder erst durch die Änderungen entstehen,
    /// deshalb läuft das vor und nach ihnen. Beim letzten Mal ist eine fehlende Stelle ein Fehler.
    /// </summary>
    /// <param name="isLast">Ob dies der letzte Versuch ist.</param>
    /// <param name="changes">Blöcke, die wegfallen oder neu geschrieben werden.</param>
    /// <param name="isTracked">Ob alter Text als gelöscht markiert stehen bleibt.</param>
    public void Attach(bool isLast, BlockChanges changes, bool isTracked)
    {
        var gone = isLast || isTracked ? [] : changes.Doomed.ToHashSet();
        foreach (var entry in _open.ToList())
        {
            var (comment, block, place) = entry;
            if (comment.ReplyTo is { } id)
            {
                Reply(id, comment.Text, place);
                _open.Remove(entry);
                continue;
            }

            if (block is not null && !isTracked && changes.IsDeleted(block))
            {
                throw new DocumentException($"{place}: this block is deleted in the same call. Comment on a block next to it, or use track_changes=true, which keeps the deleted text visible.");
            }

            if (block is not null && !isLast && (isTracked ? changes.IsMoved(block) || (changes.IsReplaced(block) && string.IsNullOrWhiteSpace(comment.Quote)) : changes.IsReplaced(block)))
            {
                continue; // Der Kommentar gilt dem neuen Text.
            }

            block = block is null ? null : changes.Successors.GetValueOrDefault(block) ?? block;
            if (block is not null && block.Parent is null)
            {
                throw new DocumentException($"{place}: this block is replaced by the values. Use only `quote` with words of the new text.");
            }

            if (string.IsNullOrWhiteSpace(comment.Quote))
            {
                var paragraphs = Paragraphs(block!);
                Enclose(paragraphs[0], paragraphs[^1], Create(comment.Text));
                _open.Remove(entry);
                continue;
            }

            var found = (block is null ? parts.Blocks().Select(other => other.Node).Where(node => !gone.Contains(node)) : [block]).SelectMany(Paragraphs)
                .Select(paragraph => (Paragraph: paragraph, Match: Search(paragraph, comment.Quote).FirstOrDefault())).Where(hit => hit.Match is not null).ToList();
            if (found.Count == 1 || (found.Count > 1 && block is not null))
            {
                Enclose(found[0].Paragraph, found[0].Match!, Create(comment.Text));
                _open.Remove(entry);
            }
            else if (isLast)
            {
                throw new DocumentException(found.Count > 1
                    ? $"{place}.quote occurs in {found.Count} paragraphs. Add `block`, or quote more words."
                    : $"{place}.quote was not found{(block is null ? "" : " in this block")}. Quote words from one paragraph exactly as in the document, without formatting marks.");
            }
        }
    }

    private static List<XElement> Paragraphs(XElement block) =>
        [.. block.DescendantsAndSelf(W + "p").Where(paragraph => paragraph == block || !paragraph.Ancestors().TakeWhile(node => node != block).Any(node => node.Name == W + "txbxContent"))];

    /// <summary>
    /// Sucht den Wortlaut. Das Modell kennt den Text mit Markierungen wie **fett** und sieht geschützte Leerzeichen,
    /// Tabulatoren und Umbrüche nicht als solche.
    /// </summary>
    public static IReadOnlyList<Match> Search(XElement paragraph, string quote)
    {
        var text = WordParts.OwnTextNodes(paragraph).TextOf();
        var exact = Pattern(quote).Matches(text);
        return exact.Count > 0 ? exact : Pattern(Emphasis().Replace(quote, "")).Matches(text);
    }

    private static Regex Pattern(string quote)
    {
        var words = quote.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        // Ein leeres Muster träfe überall.
        return new Regex(words.Length == 0 ? "(?!)" : string.Join(@"\s*", words.Select(Regex.Escape)), RegexOptions.CultureInvariant);
    }

    [GeneratedRegex(@"\*+|~~")]
    private static partial Regex Emphasis();

    /// <summary>Kommentiert ganze Absätze oder eine ganze Tabelle.</summary>
    private void Enclose(XElement first, XElement last, string id)
    {
        if (first.Element(W + "pPr") is { } properties)
        {
            properties.AddAfterSelf(Start(id));
        }
        else
        {
            first.AddFirst(Start(id));
        }

        last.Add(End(id), Reference(id));
    }

    /// <summary>Kommentiert einen Wortlaut.</summary>
    private void Enclose(XElement paragraph, Match match, string id)
    {
        var runs = Pieces(paragraph, match).Select(piece => Runs.Isolate(parts, piece.Node, piece.Start, piece.End)).ToList();
        runs[0].AddBeforeSelf(Start(id));
        runs[^1].AddAfterSelf(End(id), Reference(id));
    }

    /// <summary>Die Textknoten, über die sich eine Fundstelle erstreckt.</summary>
    public static List<(XElement Node, int Start, int End)> Pieces(XElement paragraph, Match match)
    {
        var position = 0;
        var pieces = new List<(XElement Node, int Start, int End)>();
        foreach (var node in WordParts.OwnTextNodes(paragraph))
        {
            var (start, end) = (Math.Max(match.Index - position, 0), Math.Min(match.Index + match.Length - position, node.Value.Length));
            position += node.Value.Length;
            if (start < end)
            {
                pieces.Add((node, start, end));
            }
        }

        return pieces;
    }

    private static XElement Start(string id) => new(W + "commentRangeStart", new XAttribute(W + "id", id));

    private static XElement End(string id) => new(W + "commentRangeEnd", new XAttribute(W + "id", id));

    private XElement Reference(string id) => new(
        W + "r",
        parts.Styles.ByName(StyleKind.Character, "annotation reference") is { } style
            ? new XElement(W + "rPr", new XElement(W + "rStyle", new XAttribute(W + "val", style.Id)))
            : null,
        new XElement(W + "commentReference", new XAttribute(W + "id", id)));

    private void Reply(int replyTo, string text, string place)
    {
        var comments = All(parts);
        var known = replyTo.ToString(CultureInfo.InvariantCulture);
        var parent = comments.Find(node => node.Get(W + "id") == known)
            ?? throw new DocumentException(comments.Count == 0
                ? $"{place}.reply_to: the document has no comments."
                : $"{place}.reply_to: there is no comment {known}. Known are {string.Join(", ", comments.Take(50).Select(node => node.Get(W + "id")))}.");

        var marks = Marks(parent);
        if (marks.Count == 0)
        {
            throw new DocumentException($"{place}.reply_to: comment {known} belongs to no text of the document any more. Add a new comment with `block` or `quote`.");
        }

        // Antworten hängen in Word immer am ersten Kommentar, auch die Antwort auf eine Antwort.
        var threads = Threads();
        var thread = Entry(threads, parent);
        if (thread.Get(W15 + "paraIdParent") is { } first && comments.Find(node => ParagraphId(node) == first) is { } root)
        {
            thread = Entry(threads, root);
        }

        var id = Create(text);
        var reply = Entry(threads, All(parts).Last());
        reply.Set(W15 + "paraIdParent", thread.Get(W15 + "paraId"));

        // Die Antwort umfasst dieselbe Stelle.
        var hasRange = marks.Exists(node => node.Name == W + "commentRangeEnd");
        foreach (var node in marks)
        {
            if (node.Name == W + "commentRangeStart")
            {
                node.AddAfterSelf(Start(id));
            }
            else if (node.Name == W + "commentReference")
            {
                node.Parent!.AddAfterSelf(hasRange ? End(id) : null, Reference(id));
            }
        }
    }

    /// <summary>Anfang, Ende und Verweis eines Kommentars im Text.</summary>
    private List<XElement> Marks(XElement comment) =>
    [
        .. parts.Body.Descendants().Where(node => node.Name == W + "commentRangeStart" || node.Name == W + "commentRangeEnd" || node.Name == W + "commentReference")
            .Where(node => node.Get(W + "id") == comment.Get(W + "id")),
    ];

    /// <summary>Legt den Kommentar an. Die Stelle im Text verweist mit der Nummer auf ihn.</summary>
    private string Create(string text)
    {
        if (parts.Part("comments") is not { } root)
        {
            root = new XElement(W + "comments", new XAttribute(XNamespace.Xmlns + "w", W));
            var name = FreeName("comments");
            parts.Package.Add(name, root, Main);
            parts.Package.Relate(parts.Main, "comments", name);
        }

        var id = (root.Elements(W + "comment").Select(node => node.Int(W + "id")).Append(-1).Max() + 1).ToString(CultureInfo.InvariantCulture);
        var style = parts.Styles.ByName(StyleKind.Paragraph, "annotation text");
        root.Add(new XElement(
            W + "comment",
            new XAttribute(W + "id", id),
            new XAttribute(W + "author", author),
            new XAttribute(W + "date", Revisions.Now()),
            new XAttribute(W + "initials", string.Concat(author.Split([' ', '-'], StringSplitOptions.RemoveEmptyEntries).Take(3).Select(word => char.ToUpperInvariant(word[0])))),
            Xml.Clean(text).Trim().Split('\n').Select(line => new XElement(
                W + "p",
                style is null ? null : new XElement(W + "pPr", new XElement(W + "pStyle", new XAttribute(W + "val", style.Id))),
                new XElement(W + "r", WordEditor.TextElements(line))))));
        return id;
    }

    private string FreeName(string name) =>
        parts.Package.Contains($"word/{name}.xml") ? parts.Package.FreeName($"word/{name}{{0}}.xml") : $"word/{name}.xml";

    /// <summary>Der Teil, in dem Word Antworten und "erledigt" ablegt.</summary>
    private XElement Threads()
    {
        if (parts.Part("commentsExtended") is { } known)
        {
            return known;
        }

        var root = new XElement(W15 + "commentsEx", new XAttribute(XNamespace.Xmlns + "w15", W15));
        Ignore(root, "w15", W15);
        var name = FreeName("commentsExtended");
        parts.Package.Add(name, root, Extended);
        parts.Package.RelateAs(parts.Main, ExtendedRelation, name);
        return root;
    }

    private XElement Entry(XElement threads, XElement comment)
    {
        var last = comment.Elements(W + "p").LastOrDefault();
        if (last is null)
        {
            comment.Add(last = new XElement(W + "p"));
        }

        if (last.Get(W14 + "paraId") is not { } id)
        {
            var root = parts.Part("comments")!;
            Ignore(root, "w14", W14);
            var used = root.Descendants(W + "p").Concat(parts.Body.Descendants(W + "p")).Select(node => node.Get(W14 + "paraId")).ToHashSet();
            var number = 0x10000001;
            while (used.Contains(number.ToString("X8", CultureInfo.InvariantCulture)))
            {
                number++;
            }

            id = number.ToString("X8", CultureInfo.InvariantCulture);
            last.Set(W14 + "paraId", id);
        }

        if (threads.Elements(W15 + "commentEx").FirstOrDefault(node => node.Get(W15 + "paraId") == id) is { } entry)
        {
            return entry;
        }

        entry = new XElement(W15 + "commentEx", new XAttribute(W15 + "paraId", id), new XAttribute(W15 + "done", 0));
        threads.Add(entry);
        return entry;
    }

    /// <summary>Ältere Programme sollen über diesen Namensraum hinwegsehen.</summary>
    private static void Ignore(XElement root, string prefix, XNamespace space)
    {
        root.Declare("mc", Ns.Mc);
        root.Declare(prefix, space);
        var known = root.Get(Ns.Mc + "Ignorable") ?? "";
        if (root.GetPrefixOfNamespace(space) is { } used && !known.Split(' ').Contains(used))
        {
            root.Set(Ns.Mc + "Ignorable", $"{known} {used}".Trim());
        }
    }
}

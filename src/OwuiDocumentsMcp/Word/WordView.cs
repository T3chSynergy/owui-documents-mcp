using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Zeigt einem Sprachmodell ein Word-Dokument: nummerierte Blöcke mit Formatvorlagen und alles, was reiner Text verbirgt.
/// </summary>
internal sealed class WordView
{
    private const double EmuPerCm = 360_000;
    private const double TwipsPerCm = 567;

    private static readonly XNamespace W = Ns.W;

    private readonly OfficeFile _file;
    private readonly WordParts _parts;
    private readonly List<WordBlock> _blocks;
    private readonly List<WordComment> _comments;

    public WordView(OfficeFile file)
    {
        _file = file;
        _parts = new WordParts(file.Package);
        _blocks = _parts.Blocks();
        _comments = Comments.Read(_parts, _blocks);
    }

    public string Overview()
    {
        var styles = _parts.Styles;
        var lines = new List<string>
        {
            $"Word document {_file.Name}: {_blocks.Count} blocks, of which {_blocks.Count(block => block.IsTable)} tables",
        };
        if (_file.HasMacros)
        {
            lines.Add("Contains VBA macros (not shown, and not carried over into new files).");
        }

        AddProperties(lines);
        var (tokens, controls) = _parts.Fillable();
        if (tokens.Count > 0)
        {
            lines.Add($"Template placeholders: {string.Join(", ", tokens.Select(token => $"{{{{{token}}}}}"))}");
        }

        if (controls.Count > 0)
        {
            lines.Add($"Content controls (fill them through `values`): {string.Join(", ", controls)}");
        }

        var filled = _blocks.Where(block => !block.IsTable && !string.IsNullOrWhiteSpace(WordParts.PlainText(block.Node))).ToList();
        var outline = filled.Select(block => (block, Level: styles.HeadingLevel(block.Node))).Where(entry => entry.Level is not null)
            .Select(entry => $"  {new string(' ', 2 * (entry.Level!.Value - 1))}[{entry.block.Number}] {WordParts.PlainText(entry.block.Node).Trim()}").ToList();
        if (outline.Count > 0)
        {
            lines.Add("Outline ([block number] heading):");
            lines.AddRange(outline.Take(150));
            if (outline.Count > 150)
            {
                lines.Add($"  and {outline.Count - 150} more headings");
            }
        }

        var used = filled.GroupBy(block => StyleName(block.Node)).OrderByDescending(group => group.Count()).ToList();
        if (used.Count > 0)
        {
            lines.Add($"Paragraph styles in use: {string.Join(", ", used.Select(group => $"{group.Key} ({group.Count()})"))}");
        }

        var own = styles.All.Where(style => style.Kind != StyleKind.Other && style.IsCustom && !style.IsHidden
                && used.All(group => group.Key != style.Name) && !(style.Kind == StyleKind.Character && style.IsLinked))
            .Select(style => $"{style.Name} ({style.Kind.ToString().ToLowerInvariant()})").ToList();
        if (own.Count > 0)
        {
            lines.Add($"Further own styles: {string.Join(", ", own.Take(60))}");
        }

        AddSections(lines);
        AddNotes(lines);
        return string.Join('\n', lines);
    }

    private void AddProperties(List<string> lines)
    {
        var package = _file.Package;
        if (package.Relations("").FirstOrDefault(r => r.Kind == "core-properties" && package.Contains(r.Target)) is not { } relation)
        {
            return;
        }

        var root = package.Tree(relation.Target);
        var known = new[] { ("title", "title"), ("author", "creator"), ("subject", "subject") }
            .Select(entry => (Name: entry.Item1, Value: root.Element(Ns.Dc + entry.Item2)?.Value)).Where(entry => !string.IsNullOrEmpty(entry.Value)).ToList();
        if (known.Count > 0)
        {
            lines.Add($"Properties: {string.Join(", ", known.Select(entry => $"{entry.Name} '{entry.Value}'"))}");
        }
    }

    private void AddSections(List<string> lines)
    {
        static string Cm(XElement? node, string name) => (node.Int(W + name) / TwipsPerCm).ToString("0.0", CultureInfo.InvariantCulture);

        var sections = _parts.Body.Descendants(W + "sectPr").Where(node => node.Parent?.Name != W + "sectPrChange").ToList();
        for (var index = 0; index < sections.Count; index++)
        {
            var (size, margins) = (sections[index].Element(W + "pgSz"), sections[index].Element(W + "pgMar"));
            lines.Add($"Page {index + 1}: {Cm(size, "w")} × {Cm(size, "h")} cm, margins top/right/bottom/left "
                + $"{Cm(margins, "top")} / {Cm(margins, "right")} / {Cm(margins, "bottom")} / {Cm(margins, "left")} cm");
        }

        for (var index = 0; index < sections.Count; index++)
        {
            foreach (var reference in sections[index].Elements().Where(node => node.Name == W + "headerReference" || node.Name == W + "footerReference"))
            {
                if (_file.Package.Relation(_parts.Main, reference.Get(Ns.R + "id")) is not { } relation || !_file.Package.Contains(relation.Target))
                {
                    continue;
                }

                var name = reference.Get(W + "type") switch { "first" => "first page ", "even" => "even page ", _ => "" }
                    + (reference.Name.LocalName == "headerReference" ? "header" : "footer");
                var texts = _file.Package.Tree(relation.Target).Descendants(W + "p").Select(p => Text(p, relation.Target)).Where(text => !string.IsNullOrWhiteSpace(text));
                if (string.Join(" / ", texts) is { Length: > 0 } text)
                {
                    lines.Add($"{(sections.Count > 1 ? $"Section {index + 1} " : "")}{name}: {text}");
                }
            }
        }
    }

    private void AddNotes(List<string> lines)
    {
        static string Joined(XElement node) =>
            string.Join(' ', node.Descendants(W + "p").Select(paragraph => WordParts.PlainText(paragraph).Trim()).Where(text => text.Length > 0));

        if (_comments.Count > 0)
        {
            lines.Add("Comments:");
            lines.AddRange(_comments.Select(comment => $"  {Describe(comment, withBlock: true)}"));
        }

        var changes = _parts.Body.Descendants().Where(node => (node.Name == W + "ins" || node.Name == W + "del")
            && node.Parent!.Name != W + "rPr" && node.Parent.Name != W + "trPr").ToList();
        if (changes.Count > 0)
        {
            var inserted = changes.Count(node => node.Name == W + "ins");
            var authors = changes.Select(node => node.Get(W + "author")).Where(name => !string.IsNullOrEmpty(name)).Distinct().ToList();
            lines.Add($"Tracked changes{(authors.Count > 0 ? " by " + string.Join(", ", authors) : "")}: "
                + $"{inserted} insertions [+…+], {changes.Count - inserted} deletions [-…-]");
        }

        if (Revisions.AreSwitchedOn(_parts))
        {
            lines.Add("Track Changes is switched on, so new changes should be tracked too.");
        }

        // Die Noten stehen da in der Reihenfolge des Textes und mit der Nummer, die Word ihnen gibt.
        foreach (var (title, kind) in new[] { ("Footnotes", "footnote"), ("Endnotes", "endnote") })
        {
            var notes = _parts.NoteMarks.Entries.Where(entry => entry.Kind == kind).Select(entry => (entry.Mark, Found: Notes.Find(_parts, entry.Mark)))
                .Where(entry => entry.Found is not null).Select(entry => $"  [^{entry.Mark}] {Joined(entry.Found!.Value.Note)}").ToList();
            if (notes.Count > 0)
            {
                lines.Add($"{title}:");
                lines.AddRange(notes);
            }
        }

        if (_parts.NoteMarks.Hidden > 0)
        {
            lines.Add($"Notes in deleted text [-…-]: {_parts.NoteMarks.Hidden}. They have no mark here. Word counts them until the deletion is accepted, "
                + "so the numbers the user sees can be higher than the marks.");
        }

        if (NoteNumbering() is { } numbering)
        {
            lines.Add(numbering);
        }
    }

    /// <summary>
    /// Sagt, wo Word andere Nummern zeigt als die Zeichen, die von 1 an durch den ganzen Text zählen: Word kann auf jeder
    /// Seite oder in jedem Abschnitt neu beginnen, bei einer anderen Zahl anfangen oder Buchstaben zeigen. Endnoten zeigt
    /// es ohne andere Angabe als i, ii, iii. Nennt die Person eine Note bei ihrer Nummer, muss das Modell das wissen.
    /// </summary>
    private string? NoteNumbering()
    {
        var settings = _parts.Part("settings");
        var sections = _parts.Body.Descendants(W + "sectPr").ToList();
        var kinds = new List<string>();
        foreach (var (kind, usual) in new[] { ("footnote", "decimal"), ("endnote", "lowerRoman") })
        {
            if (!_parts.NoteMarks.Entries.Exists(entry => entry.Kind == kind))
            {
                continue;
            }

            // Was ein Abschnitt nicht selbst festlegt, gilt für das ganze Dokument.
            var whole = settings?.Element(W + $"{kind}Pr");
            var places = sections.Select(section => section.Element(W + $"{kind}Pr")).DefaultIfEmpty().ToList();
            List<string> Values(string name, string fallback) =>
                [.. places.Select(place => place?.Element(W + name)?.Get(W + "val") ?? whole?.Element(W + name)?.Get(W + "val") ?? fallback).Distinct()];

            var odd = new List<string>();
            if (Values("numFmt", usual).Where(format => format != "decimal").ToList() is { Count: > 0 } formats)
            {
                odd.Add($"are shown as {string.Join(" or ", formats.Select(Shown))}");
            }

            if (Values("numStart", "1").Where(start => start != "1").ToList() is { Count: > 0 } starts)
            {
                odd.Add($"start at {string.Join(" or ", starts)}");
            }

            if (Values("numRestart", "continuous").Where(restart => restart != "continuous").ToList() is { Count: > 0 } restarts)
            {
                odd.Add($"restart {string.Join(" or ", restarts.Select(restart => restart == "eachPage" ? "on each page" : "in each section"))}");
            }

            if (odd.Count > 0)
            {
                kinds.Add($"{kind}s {string.Join(", ", odd)}");
            }
        }

        return kinds.Count == 0 ? null
            : $"Word shows other numbers than the marks, which count from 1 through the whole text: {string.Join("; ", kinds)}. "
                + "Keep this in mind when the user names a note by its number, and go by the place in the text if in doubt.";
    }

    private static string Shown(string format) => format switch
    {
        "lowerRoman" => "i, ii, iii",
        "upperRoman" => "I, II, III",
        "lowerLetter" => "a, b, c",
        "upperLetter" => "A, B, C",
        "chicago" => "*, †, ‡",
        _ => $"'{format}'",
    };

    private static string Describe(WordComment comment, bool withBlock) =>
        $"{comment.Id} by {comment.Author}{(comment.Date.Length > 0 ? $", {comment.Date}" : "")}"
        + $"{(withBlock && comment.Block is { } block ? $", on block {block}" : "")}{(comment.ReplyTo is { } first ? $", answers {first}" : "")}"
        + $"{(comment.IsResolved ? ", resolved" : "")}: {comment.Text}";

    public string Read(int start, int? count, int limit)
    {
        if (_blocks.Count == 0)
        {
            return "The document has no content.";
        }

        if (start < 1 || start > _blocks.Count)
        {
            throw new DocumentException($"start_block must be between 1 and {_blocks.Count}.");
        }

        var end = count is > 0 ? (int)Math.Min(_blocks.Count, start + (long)count.Value - 1) : _blocks.Count;
        var lines = new List<string> { $"Blocks {start} to {end} of {_blocks.Count}. Format: [number] (style) text" };
        var size = 0;
        string? control = null;
        var comments = _comments.ToLookup(comment => comment.Block);
        foreach (var block in _blocks.Skip(start - 1).Take(end - start + 1))
        {
            string text;
            if (block.IsTable)
            {
                var (head, rows) = new TableReader(_parts).Read(block.Node);
                text = $"[{block.Number}] ({head})\n{string.Join('\n', rows)}";
            }
            else
            {
                var content = Text(block.Node, _parts.Main);
                if (string.IsNullOrWhiteSpace(content))
                {
                    continue;
                }

                var level = _parts.Styles.HeadingLevel(block.Node);
                text = $"[{block.Number}] ({StyleName(block.Node)}{ListInfo(block.Node)}) {(level is { } depth ? new string('#', depth) + " " : "")}{content}";
            }

            // Der Text der Fuß- und Endnoten steht unter dem Block, in der Schreibweise, in der das Modell auch neue anlegt.
            var notes = Notes.Of(_parts, block.Node).Select(note => $"    [^{note.Mark}]: {note.Text}");
            text = string.Join('\n', [text, .. notes, .. Data(block.Node), .. comments[block.Number].Select(comment => $"    ⟦comment {Describe(comment, withBlock: false)}⟧")]);
            if (block.Control is not null && block.Control != control)
            {
                text = $"(content control {block.Control})\n{text}";
            }

            control = block.Control;
            if (lines.Count > 1 && size + text.Length > limit)
            {
                lines.Add($"[Stopped because of the length. Continue with start_block={block.Number}]");
                break;
            }

            lines.Add(text.Length > limit ? text[..limit] + "\n[This block is longer than the output limit and was cut.]" : text);
            size += text.Length;
        }

        return string.Join('\n', lines);
    }

    /// <summary>
    /// Die Daten der Diagramme und die Felder der SmartArt-Grafiken eines Blocks. Sie stehen nicht im Text, deshalb folgen
    /// sie auf eigenen Zeilen.
    /// </summary>
    private IEnumerable<string> Data(XElement block) =>
        WordParts.Charts(_file.Package, _parts.Main, block).Select(part => $"    ⟦data of the {string.Join("\n    ", ChartReader.Describe(_file.Package.Tree(part)))}⟧")
            .Concat(SmartArt.All(_file.Package, _parts.Main, block).Select(art => art.Describe()).Where(boxes => boxes.Count > 0)
                .Select(boxes => $"    ⟦boxes of the SmartArt:\n    {string.Join("\n    ", boxes)}⟧"));

    private string StyleName(XElement paragraph) => _parts.Styles.OfParagraph(paragraph)?.Name ?? "Normal";

    private string ListInfo(XElement paragraph) =>
        _parts.ListOf(paragraph) is var (isOrdered, level) ? $", {(isOrdered ? "numbered" : "bullet")} level {level + 1}" : "";

    private string Text(XElement paragraph, string part) => new ParagraphReader(_file.Package, part, _parts.NoteMarks).Read(paragraph);
}

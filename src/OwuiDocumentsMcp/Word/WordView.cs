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
    private readonly XElement? _numbering;
    private readonly List<WordBlock> _blocks;
    private readonly List<WordComment> _comments;

    public WordView(OfficeFile file)
    {
        _file = file;
        _parts = new WordParts(file.Package);
        _numbering = _parts.Part("numbering");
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
            string.Join(' ', node.Descendants(W + "p").Select(WordParts.PlainText).Where(text => text.Length > 0));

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

        foreach (var (title, kind, mark) in new[] { ("Footnotes", "footnotes", ""), ("Endnotes", "endnotes", "e") })
        {
            var notes = _parts.Part(kind)?.Elements()
                .Where(node => node.Get(W + "type") is not ("separator" or "continuationSeparator" or "continuationNotice"))
                .Select(node => $"  [^{mark}{node.Get(W + "id")}] {Joined(node)}").ToList() ?? [];
            if (notes.Count > 0)
            {
                lines.Add($"{title}:");
                lines.AddRange(notes);
            }
        }
    }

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
                var (head, rows) = Table(block.Node);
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

            text = string.Join('\n', [text, .. comments[block.Number].Select(comment => $"    ⟦comment {Describe(comment, withBlock: false)}⟧")]);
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

    private string StyleName(XElement paragraph) => _parts.Styles.OfParagraph(paragraph)?.Name ?? "Normal";

    private string ListInfo(XElement paragraph)
    {
        var properties = _parts.Styles.Chain(_parts.Styles.OfParagraph(paragraph)).Select(style => style.Node).Prepend(paragraph)
            .Select(node => node.Element(W + "pPr")?.Element(W + "numPr")).FirstOrDefault(node => node is not null);
        if (properties?.Element(W + "numId")?.Get(W + "val") is not { } number || number == "0")
        {
            return "";
        }

        var level = properties.Element(W + "ilvl").Int(W + "val");
        var list = _numbering?.Elements(W + "num").FirstOrDefault(node => node.Get(W + "numId") == number)?.Element(W + "abstractNumId")?.Get(W + "val");
        var format = _numbering?.Elements(W + "abstractNum").FirstOrDefault(node => node.Get(W + "abstractNumId") == list)
            ?.Elements(W + "lvl").FirstOrDefault(node => node.Int(W + "ilvl") == level)?.Element(W + "numFmt")?.Get(W + "val");
        return $", {(format == "bullet" ? "bullet" : "numbered")} level {level + 1}";
    }

    private (string Head, List<string> Rows) Table(XElement table)
    {
        var rows = new List<string>();
        var width = 0;
        foreach (var row in Unwrapped(table, "tr"))
        {
            var cells = new List<string>();
            foreach (var cell in Unwrapped(row, "tc"))
            {
                var properties = cell.Element(W + "tcPr");
                var isCovered = properties?.Element(W + "vMerge") is { } merge && merge.Get(W + "val") != "restart";
                cells.Add(isCovered ? "^" : CellText(cell).Replace("\n", "<br>", StringComparison.Ordinal).Replace("|", "\\|", StringComparison.Ordinal));
                cells.AddRange(Enumerable.Repeat("<", Math.Clamp(properties?.Element(W + "gridSpan").Int(W + "val", 1) ?? 1, 1, 64) - 1));
            }

            width = Math.Max(width, cells.Count);
            rows.Add($"| {string.Join(" | ", cells)} |");
        }

        var style = _parts.Styles.ById(table.Element(W + "tblPr")?.Element(W + "tblStyle")?.Get(W + "val"));
        return ($"table with {rows.Count} rows and {width} columns{(style is null ? "" : $", style \"{style.Name}\"")}", rows);
    }

    /// <summary>Zeilen oder Zellen, auch wenn sie in Steuerelementen oder Änderungen stecken.</summary>
    private static IEnumerable<XElement> Unwrapped(XElement parent, string name)
    {
        foreach (var child in parent.Elements())
        {
            if (child.Name == W + name)
            {
                yield return child;
            }
            else if (child.Name == W + "sdt" || child.Name == W + "sdtContent" || child.Name == W + "customXml" || child.Name == W + "ins")
            {
                foreach (var inner in Unwrapped(child, name))
                {
                    yield return inner;
                }
            }
        }
    }

    private string CellText(XElement cell)
    {
        var parts = new List<string>();
        foreach (var child in cell.Elements())
        {
            if (child.Name == W + "p")
            {
                parts.Add(Text(child, _parts.Main));
            }
            else if (child.Name == W + "tbl")
            {
                parts.Add($"(nested table: {string.Join(" ; ", Table(child).Rows)})");
            }
            else if (child.Name == W + "sdt")
            {
                parts.AddRange(child.Descendants(W + "p").Select(paragraph => Text(paragraph, _parts.Main)));
            }
        }

        return string.Join("<br>", parts.Where(part => part.Length > 0));
    }

    private string Text(XElement paragraph, string part) => new ParagraphReader(_file.Package, part).Read(paragraph);

    /// <summary>Text eines Absatzes, in dem Formate, Links, Felder, Notizen, Bilder und Änderungen markiert sind.</summary>
    private sealed class ParagraphReader(Package package, string part)
    {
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
            // Felder, die erst in einem späteren Absatz enden, etwa ein Inhaltsverzeichnis.
            foreach (var field in _fields.Reverse())
            {
                _out.Append(field.Result.Length > 0 ? field.Result : $"{{{field.Instruction.ToString().Trim()}}}");
            }

            // Benachbarte Abschnitte mit demselben Format lesen sich als einer.
            return _out.ToString().Replace("****", "", StringComparison.Ordinal);
        }

        private void Emit(string text)
        {
            var target = _fields.TryPeek(out var field) ? field.HasResult ? field.Result : field.Instruction : _out;
            target.Append(text);
        }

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
                        if (child.Elements().Any(node => node.Name == W + "ins" || node.Name == W + "del"))
                        {
                            Emit("[");
                            Walk(child);
                            Emit($"]({target})");
                        }
                        else
                        {
                            Emit($"[{WordParts.PlainText(child)}]({target})");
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

        private void Run(XElement run)
        {
            var text = new StringBuilder();
            foreach (var child in run.Elements())
            {
                switch (child.Name.LocalName)
                {
                    case "t":
                        text.Append(child.Value);
                        break;
                    case "tab":
                        text.Append('\t');
                        break;
                    case "br":
                        text.Append(child.Get(W + "type") == "page" ? "[page break]" : "\n");
                        break;
                    case "cr":
                        text.Append('\n');
                        break;
                    case "noBreakHyphen":
                        text.Append('-');
                        break;
                    case "fldChar":
                        Emit(Marked(text.ToString(), run));
                        text.Clear();
                        FieldPart(child.Get(W + "fldCharType"));
                        break;
                    case "instrText":
                        Emit(child.Value);
                        break;
                    case "footnoteReference":
                        text.Append(CultureInfo.InvariantCulture, $"[^{child.Get(W + "id")}]");
                        break;
                    case "endnoteReference":
                        text.Append(CultureInfo.InvariantCulture, $"[^e{child.Get(W + "id")}]");
                        break;
                    case "ruby":
                        text.Append(CultureInfo.InvariantCulture, $"{RubyText(child, "rubyBase")}({RubyText(child, "rt")})");
                        break;
                    case "drawing" or "pict" or "object":
                        text.Append(Drawing(child));
                        break;
                    case "AlternateContent" when child.Element(Ns.Mc + "Choice") is { } choice:
                        text.Append(Drawing(choice));
                        break;
                }
            }

            Emit(Marked(text.ToString(), run));
        }

        /// <summary>Grundtext oder Lautschrift eines asiatischen Zeichens.</summary>
        private static string RubyText(XElement ruby, string name) =>
            ruby.Elements(W + name).Descendants(W + "t").TextOf();

        private void FieldPart(string? kind)
        {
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

        private static string Marked(string text, XElement run)
        {
            if (string.IsNullOrWhiteSpace(text) || run.Element(W + "rPr") is not { } properties)
            {
                return text;
            }

            bool Has(string name) => properties.Element(W + name) is { } node && node.Get(W + "val") is not ("0" or "false" or "none" or "off");

            var core = text.Trim();
            var start = text.IndexOf(core, StringComparison.Ordinal);
            var marked = Has("strike") ? $"~~{core}~~" : core;
            marked = Has("i") ? $"*{marked}*" : marked;
            marked = Has("b") ? $"**{marked}**" : marked;
            return text[..start] + marked + text[(start + core.Length)..];
        }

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
            var name = properties?.Get("descr") is { Length: > 0 } description ? description : properties?.Get("name") ?? "";
            var size = node.Descendants(Ns.Wp + "extent").FirstOrDefault() is { } extent
                ? string.Create(CultureInfo.InvariantCulture, $", {extent.Long("cx") / EmuPerCm:0.0} × {extent.Long("cy") / EmuPerCm:0.0} cm")
                : "";
            var isChart = node.Descendants(Ns.A + "graphicData").Any(data => data.Get("uri")?.Contains("drawingml/2006/chart", StringComparison.Ordinal) == true);
            return $"[{(isChart ? "chart" : "image")}: {name}{size}{images}]";
        }
    }
}

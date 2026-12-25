using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Markdig.Extensions.Tables;
using Markdig.Extensions.TaskLists;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Setzt Markdown in Word-Absätze und -Tabellen um und fügt sie vor einem Ankerelement ein.</summary>
/// <param name="editor">Das Dokument.</param>
/// <param name="part">Teil des Pakets, in dem der Anker steht.</param>
/// <param name="anchor">Vor diesem Element entsteht der Text.</param>
/// <param name="baseStyle">Formatvorlage für gewöhnliche Absätze.</param>
/// <param name="layout">Zusätzliche Eigenschaften gewöhnlicher Absätze, z. B. Blocksatz.</param>
internal sealed partial class MarkdownRenderer(
    WordEditor editor, string part, XElement anchor, WordStyle? baseStyle, IReadOnlyList<XElement>? layout = null)
{
    private static readonly XNamespace W = Ns.W;

    /// <summary>Reihenfolge der Kinder von w:rPr laut Schema.</summary>
    public static readonly string[] RunOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
        "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
        "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
    ];

    /// <summary>Ab diesem Zeichen steht im Text eines für jeden Verweis auf eine neue Fußnote, bis \uE7FF.</summary>
    private const char FirstNote = '\uE400';
    private const int MaxNotes = 1024;

    private readonly List<(int Level, string Text)> _headings = [];
    private readonly Stack<(bool IsOrdered, int Number)> _lists = new();
    private readonly Dictionary<string, string> _noteTexts = [];
    private readonly List<NewNote> _notes = [];
    private string _source = "";
    private int _shift;
    private bool _isFreshItem;
    private int _quotes;

    /// <summary>Zeichenformat eines Textabschnitts.</summary>
    private readonly record struct Look(bool Bold = false, bool Italic = false, bool Strike = false, string? Link = null, string? Own = null);

    /// <summary>Merkmal an fetter oder kursiver Schrift, die nicht im Markdown steht, sondern eine fehlende Formatvorlage ersetzt.</summary>
    private sealed class OwnChoice;

    /// <summary>Ein Verweis im Text auf eine Fußnote, die mit ihm entsteht.</summary>
    private sealed class NewNote(string mark)
    {
        public string Mark => mark;

        public bool IsUsed { get; set; }
    }

    /// <summary>Nimmt Schrift zurück, die nur eine fehlende Formatvorlage ersetzen sollte.</summary>
    public static void DropOwnChoices(XElement block) =>
        block.Descendants().Where(node => node.Annotation<OwnChoice>() is not null).ToList().ForEach(node => node.Remove());

    public void Render(string markdown, bool wholeDocument)
    {
        _source = TakeNotes(Diagram.Unwrap(markdown.ReplaceLineEndings("\n")));
        var document = MarkdownText.Parse(_source);
        var headings = document.Descendants<HeadingBlock>().ToList();
        HeadingBlock? title = null;
        if (wholeDocument && headings.Count > 0)
        {
            // Eine einzelne Überschrift "# …" am Anfang ist der Titel. Danach beginnen die Überschriften bei Ebene 1.
            title = document[0] is HeadingBlock { Level: 1 } first && headings.Count(h => h.Level == 1) == 1 && document.Count > 1 ? first : null;
            _shift = headings.Where(heading => heading != title).Select(heading => heading.Level).DefaultIfEmpty(1).Min() - 1;
        }

        _headings.AddRange(headings.Where(heading => heading != title).Select(heading => (heading.Level - _shift, WithoutNotes(MarkdownText.Plain(heading.Inline)))));
        foreach (var block in document)
        {
            if (block == title)
            {
                Heading(title, editor.ParagraphStyle("title", "Title", "Heading 1"));
            }
            else
            {
                Block(block);
            }
        }

        WarnAboutNotes();
    }

    // Fußnoten

    /// <summary>Ein Text ohne Stelle im Text ergibt keine Fußnote. Das Modell erfährt es, statt dass er stillschweigend fehlt.</summary>
    private void WarnAboutNotes()
    {
        var unused = _noteTexts.Keys.Where(mark => !_notes.Exists(note => note.Mark == mark && note.IsUsed)).ToList();
        if (unused.Count > 0)
        {
            editor.Warnings.Add($"The footnote text for {Marks(unused)} was left out, because the text has no {Marks(unused)} outside of code. Put [^{unused[0]}] behind the word the footnote belongs to.");
        }
    }

    private static string Marks(List<string> marks) => string.Join(", ", marks.Take(10).Select(mark => $"[^{mark}]"));

    /// <summary>
    /// Fußnoten stehen da wie in Markdown: [^1] im Text und eine Zeile "[^1]: Text". Die Zeilen kommen heraus. An der Stelle
    /// jedes Verweises steht danach ein Zeichen, aus dem beim Schreiben die Fußnote wird.
    /// </summary>
    private string TakeNotes(string source, bool isLine = false)
    {
        if (!source.Contains("[^", StringComparison.Ordinal))
        {
            return source;
        }

        var found = new List<(string Mark, string Text)>();
        var rest = Notes.TakeLines(source, _ => true, found, leavesGap: !isLine);
        var isPossible = editor.Notes.CanAdd(part, anchor);
        foreach (var (mark, text) in found.Where(note => note.Text.Length > 0 && isPossible))
        {
            _noteTexts.TryAdd(mark, text);
        }

        var open = Notes.Reference().Matches(rest).Select(match => match.Groups[1].Value).Where(mark => !_noteTexts.ContainsKey(mark) && PlainMark().IsMatch(mark)).Distinct().ToList();
        if (found.Count > 0 && !isPossible)
        {
            editor.Warnings.Add("Footnotes are only possible in the body of the document, not in headers, footers or text boxes. There the text stays as it was written.");
            return source;
        }

        if (open.Count > 0 && isPossible)
        {
            editor.Warnings.Add($"{Marks(open)} stays plain text, because it has no footnote text. A new footnote needs both in the same content: [^{open[0]}] in the text and a line '[^{open[0]}]: text of the footnote'.");
        }

        return Notes.Reference().Replace(rest, match =>
        {
            if (!_noteTexts.ContainsKey(match.Groups[1].Value) || _notes.Count >= MaxNotes)
            {
                return match.Value;
            }

            _notes.Add(new NewNote(match.Groups[1].Value));
            return $"⸢{(char)(FirstNote + _notes.Count - 1)}⸣";
        });
    }

    /// <summary>In Programmcode, Bildbeschreibungen und Schaubildern bleibt ein Verweis, wie er geschrieben wurde.</summary>
    private string Literal(string text) =>
        _notes.Count == 0 ? text : NoteMark().Replace(text, match => $"[^{_notes[match.Groups[1].Value[0] - FirstNote].Mark}]");

    private string WithoutNotes(string text) => _notes.Count == 0 ? text : NoteMark().Replace(text, "");

    [GeneratedRegex("⸢([\uE400-\uE7FF])⸣")]
    private static partial Regex NoteMark();

    /// <summary>Zeichen, wie Modelle sie für Fußnoten wählen. Anderes in "[^…]" ist eher eine Zeichenklasse aus einem regulären Ausdruck.</summary>
    [GeneratedRegex(@"^[\p{L}\p{N}]{1,20}$")]
    private static partial Regex PlainMark();

    /// <summary>Ein einzelner Absatz, in dem nur Auszeichnungen wie **fett** gelten, etwa für eine Tabellenzelle.</summary>
    public XElement Line(string text)
    {
        var paragraph = new XElement(W + "p");
        // Eine Zelle bekommt eine Fußnote wie jeder andere Text: mit der Zeile "[^1]: Text" unter ihrem Text.
        foreach (var (index, line) in LineBreaks().Split(TakeNotes(text.ReplaceLineEndings("\n"), isLine: true)).Index())
        {
            if (index > 0)
            {
                paragraph.Add(new XElement(W + "r", new XElement(W + "br")));
            }

            Inline(paragraph, MarkdownText.ParseLine(line), default);
        }

        WarnAboutNotes();
        return paragraph;
    }

    private void Blocks(ContainerBlock container)
    {
        foreach (var block in container)
        {
            Block(block);
        }
    }

    private void Block(Block block)
    {
        switch (block)
        {
            case HeadingBlock heading:
                var level = Math.Clamp(heading.Level - _shift, 1, 9);
                Heading(heading, editor.ParagraphStyle($"heading{level}", $"Heading {level}"));
                break;
            case ParagraphBlock paragraph:
                Text(paragraph);
                _isFreshItem = false;
                break;
            case ListBlock list:
                var start = int.TryParse(list.OrderedStart, CultureInfo.InvariantCulture, out var number) ? number : 1;
                _lists.Push((list.IsOrdered, editor.NewList(list.IsOrdered, start, Math.Min(_lists.Count, 8))));
                foreach (var item in list.OfType<ListItemBlock>())
                {
                    _isFreshItem = true;
                    Blocks(item);
                }

                _lists.Pop();
                break;
            case QuoteBlock quote:
                _quotes++;
                Blocks(quote);
                _quotes--;
                break;
            case FencedCodeBlock diagram when Diagram.Is(diagram.Info):
                Picture(Paragraph(), Diagram.Draw(Literal(diagram.Lines.ToString()), editor.Language), diagram.Arguments is { Length: > 0 } title ? Literal(title) : "Diagramm");
                break;
            case CodeBlock code:
                Code(Literal(code.Lines.ToString().TrimEnd('\n')));
                break;
            case ThematicBreakBlock:
                Property(Paragraph(), new XElement(W + "pBdr", new XElement(
                    W + "bottom", Attribute("val", "single"), Attribute("sz", 6), Attribute("space", 1), Attribute("color", "A6A6A6"))));
                break;
            case HtmlBlock html:
                Html(Literal(html.Lines.ToString().Trim()));
                break;
            case Table table:
                Table(table);
                break;
            case LinkReferenceDefinitionGroup:
                break;
            case ContainerBlock container:
                Blocks(container);
                break;
        }
    }

    // Absätze

    private static XAttribute Attribute(string name, object value) => new(W + name, value);

    private static XElement Element(string name, object value) => new(W + name, Attribute("val", value));

    private XElement Paragraph(WordStyle? style = null)
    {
        var paragraph = new XElement(W + "p");
        anchor.AddBeforeSelf(paragraph);
        if ((style ?? baseStyle ?? editor.ParagraphStyle("paragraph")) is { IsDefault: false } chosen)
        {
            Property(paragraph, Element("pStyle", chosen.Id));
        }

        return paragraph;
    }

    public static void Property(XElement paragraph, XElement property)
    {
        var properties = paragraph.Element(W + "pPr");
        if (properties is null)
        {
            paragraph.AddFirst(properties = new XElement(W + "pPr"));
        }

        properties.Elements(property.Name).Remove();
        properties.Place(property, WordEditor.ParagraphOrder);
    }

    /// <summary>Abstand nach dem Absatz in Punkt.</summary>
    private static void SpaceAfter(XElement paragraph, int points) => Property(paragraph, new XElement(W + "spacing", Attribute("after", points * 20)));

    /// <summary>Einzug von links in Millimetern.</summary>
    private static void Indent(XElement paragraph, double millimeters) =>
        Property(paragraph, new XElement(W + "ind", Attribute("left", (int)(millimeters * 56.7))));

    private void Heading(HeadingBlock heading, WordStyle? style)
    {
        var paragraph = Paragraph(style);
        if (style is null)
        {
            Property(paragraph, new XElement(W + "keepNext"));
        }

        Inline(paragraph, heading.Inline, new Look(Bold: style is null, Own: "b"));
    }

    private void Text(ParagraphBlock block)
    {
        var raw = _source[block.Span.Start..Math.Min(block.Span.End + 1, _source.Length)];
        if (MarkdownText.IsPageBreak(raw))
        {
            PageBreak();
        }
        else if (MarkdownText.IsTableOfContents(raw))
        {
            TableOfContents();
        }
        else if (_lists.Count > 0)
        {
            ListItem(block);
        }
        else if (_quotes > 0)
        {
            var style = editor.ParagraphStyle("quote", "Quote", "Intense Quote");
            var paragraph = Paragraph(style);
            if (style is null)
            {
                Indent(paragraph, 10);
            }

            Inline(paragraph, block.Inline, new Look(Italic: style is null, Own: "i"));
        }
        else
        {
            var paragraph = Paragraph();
            foreach (var property in layout ?? [])
            {
                Property(paragraph, new XElement(property));
            }

            Inline(paragraph, block.Inline, default);
        }
    }

    private void PageBreak() => Paragraph().Add(new XElement(W + "r", new XElement(W + "br", Attribute("type", "page"))));

    private void ListItem(ParagraphBlock block)
    {
        var (isOrdered, number) = _lists.Peek();
        var depth = Math.Min(_lists.Count - 1, 8);
        var suffix = depth > 0 ? $" {depth + 1}" : "";
        var style = isOrdered
            ? editor.ParagraphStyle("number" + suffix.Trim(), "List Number" + suffix)
            : editor.ParagraphStyle("bullet" + suffix.Trim(), "List Bullet" + suffix);
        var numbersItself = style?.Node.Element(W + "pPr")?.Element(W + "numPr") is not null;
        XElement paragraph;
        if (!_isFreshItem)
        {
            // Weiterer Absatz desselben Listenpunkts: eingerückt, ohne eigenes Zeichen.
            style = editor.ParagraphStyle("list", "List Paragraph", "List Continue");
            paragraph = Paragraph(style);
            Indent(paragraph, 6.35 * (depth + 1));
        }
        else if (numbersItself && !isOrdered)
        {
            paragraph = Paragraph(style);
        }
        else
        {
            style = isOrdered && depth == 0 && numbersItself ? style : editor.ParagraphStyle("list", "List Paragraph");
            paragraph = Paragraph(style);
            Property(paragraph, new XElement(W + "numPr", Element("ilvl", depth), Element("numId", number)));
        }

        if ((style ?? baseStyle)?.Name is null or "Normal" or "List Paragraph")
        {
            SpaceAfter(paragraph, 3);
        }

        Inline(paragraph, block.Inline, default);
    }

    private void Code(string code)
    {
        var style = editor.ParagraphStyle("code", "Code", "HTML Preformatted", "Source Code");
        var paragraph = Paragraph(style);
        var run = new XElement(W + "r");
        if (style is null)
        {
            Property(paragraph, new XElement(W + "shd", Attribute("val", "clear"), Attribute("color", "auto"), Attribute("fill", "F3F4F6")));
            run.Add(new XElement(W + "rPr", MonospaceFont(), Element("sz", 18)));
        }

        run.Add(WordEditor.TextElements(Xml.Clean(code)));
        paragraph.Add(run);
    }

    private static XElement MonospaceFont() =>
        new(W + "rFonts", Attribute("ascii", "Consolas"), Attribute("hAnsi", "Consolas"), Attribute("cs", "Consolas"));

    private void Html(string html)
    {
        if (MarkdownText.IsPageBreak(html))
        {
            PageBreak();
        }
        else if (html.StartsWith("<svg", StringComparison.OrdinalIgnoreCase) && html.EndsWith("</svg>", StringComparison.OrdinalIgnoreCase))
        {
            Picture(Paragraph(), Diagram.Draw(html, editor.Language), "Diagramm");
        }
        else if (LineBreakTag().IsMatch(html))
        {
            Paragraph().Add(new XElement(W + "r", new XElement(W + "br")));
        }
        else if (!html.StartsWith("<!--", StringComparison.Ordinal))
        {
            Paragraph().Add(Run(html, default));
        }
    }

    /// <summary>
    /// Ein echtes Inhaltsverzeichnis. Die Seitenzahlen trägt Word beim Öffnen ein, bis dahin stehen dort die Überschriften.
    /// </summary>
    private void TableOfContents()
    {
        var entries = _headings.Where(entry => entry.Level <= 3).DefaultIfEmpty((Level: 1, Text: "")).ToList();
        for (var index = 0; index < entries.Count; index++)
        {
            var (level, text) = entries[index];
            level = Math.Max(level, 1);
            var style = editor.ParagraphStyle($"toc{level}", $"TOC {level}");
            var paragraph = Paragraph(style);
            if (style is null)
            {
                Indent(paragraph, 6 * (level - 1));
                SpaceAfter(paragraph, 2);
            }

            if (index == 0)
            {
                var instruction = new XElement(W + "instrText", " TOC \\o \"1-3\" \\h \\z \\u ");
                instruction.PreserveSpace();
                paragraph.Add(
                    new XElement(W + "r", new XElement(W + "fldChar", Attribute("fldCharType", "begin"), Attribute("dirty", "true"))),
                    new XElement(W + "r", instruction),
                    new XElement(W + "r", new XElement(W + "fldChar", Attribute("fldCharType", "separate"))));
            }

            paragraph.Add(Run(text, default));
            if (index == entries.Count - 1)
            {
                paragraph.Add(new XElement(W + "r", new XElement(W + "fldChar", Attribute("fldCharType", "end"))));
            }
        }
    }

    // Tabellen

    private void Table(Table table)
    {
        var rows = table.OfType<TableRow>().Select(row => row.OfType<TableCell>().ToList()).Where(row => row.Count > 0).ToList();
        if (rows.Count == 0)
        {
            return;
        }

        var columns = rows.Max(row => row.Count);
        var lengths = Enumerable.Range(0, columns)
            .Select(column => rows.Where(row => column < row.Count).Max(row => Math.Min(CellInline(row[column]).Sum(inline => MarkdownText.Plain(inline).Length), 60)) + 4).ToList();
        var width = editor.TextWidth(anchor) / 635;
        var widths = lengths.Select(length => width * length / lengths.Sum()).ToList();

        var style = editor.Style(StyleKind.Table, "table", TableStyles());
        var cellStyle = editor.ParagraphStyle("tabletext", "Table Text", "Tabellentext");
        var borders = style is not null ? null : new XElement(
            W + "tblBorders",
            new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => new XElement(
                W + side, Attribute("val", "single"), Attribute("sz", 4), Attribute("space", 0), Attribute("color", "A6A6A6"))));
        var node = new XElement(
            W + "tbl",
            new XElement(
                W + "tblPr",
                style is null ? null : Element("tblStyle", style.Id),
                new XElement(W + "tblW", Attribute("w", 5000), Attribute("type", "pct")),
                borders,
                new XElement(
                    W + "tblLook", Attribute("val", "04A0"), Attribute("firstRow", 1), Attribute("lastRow", 0), Attribute("firstColumn", 0),
                    Attribute("lastColumn", 0), Attribute("noHBand", 0), Attribute("noVBand", 1))),
            new XElement(W + "tblGrid", widths.Select(size => new XElement(W + "gridCol", Attribute("w", size)))));
        if (anchor.ElementsBeforeSelf().LastOrDefault()?.Name == W + "tbl")
        {
            // Zwei Tabellen ohne Absatz dazwischen würden in Word zu einer.
            SpaceAfter(Paragraph(), 4);
        }

        anchor.AddBeforeSelf(node);

        for (var index = 0; index < rows.Count; index++)
        {
            var row = new XElement(W + "tr", new XElement(W + "trPr", new XElement(W + "cantSplit"), index == 0 ? new XElement(W + "tblHeader") : null));
            node.Add(row);
            for (var column = 0; column < columns; column++)
            {
                var paragraph = new XElement(W + "p");
                row.Add(new XElement(W + "tc", new XElement(W + "tcPr", new XElement(W + "tcW", Attribute("w", widths[column]), Attribute("type", "dxa"))), paragraph));
                if (cellStyle is not null)
                {
                    Property(paragraph, Element("pStyle", cellStyle.Id));
                }
                else
                {
                    SpaceAfter(paragraph, 0);
                }

                var alignment = column < table.ColumnDefinitions.Count ? table.ColumnDefinitions[column].Alignment : null;
                if (alignment is TableColumnAlign.Right or TableColumnAlign.Center)
                {
                    Property(paragraph, Element("jc", alignment == TableColumnAlign.Right ? "right" : "center"));
                }

                foreach (var inline in column < rows[index].Count ? CellInline(rows[index][column]) : [])
                {
                    Inline(paragraph, inline, new Look(Bold: index == 0 && style is null, Own: "b"));
                }
            }
        }

        SpaceAfter(Paragraph(), 4);
    }

    private static IEnumerable<ContainerInline> CellInline(TableCell cell) => cell.OfType<LeafBlock>().Select(block => block.Inline).OfType<ContainerInline>();

    private IEnumerable<string> TableStyles()
    {
        if (editor.IsBlank)
        {
            yield return "Clean Table";
        }

        // Am besten passt das Aussehen, das die Vorlage für ihre eigenen Tabellen schon verwendet.
        var styles = editor.Parts.Styles;
        foreach (var used in editor.Parts.Body.Descendants(W + "tblStyle").Select(node => styles.ById(node.Get(W + "val"))).OfType<WordStyle>().ToList())
        {
            yield return used.Name;
        }

        foreach (var own in styles.All.Where(style => style.Kind == StyleKind.Table && style.IsCustom))
        {
            yield return own.Name;
        }

        yield return "Table Grid";
    }

    // Text

    private void Inline(XElement paragraph, ContainerInline? container, Look look)
    {
        foreach (var node in container ?? Enumerable.Empty<Inline>())
        {
            switch (node)
            {
                case LiteralInline literal:
                    Write(paragraph, literal.Content.ToString(), look);
                    break;
                case CodeInline code:
                    Write(paragraph, code.Content, look, isCode: true);
                    break;
                case HtmlEntityInline entity:
                    Write(paragraph, entity.Transcoded.ToString(), look);
                    break;
                case TaskList task:
                    Write(paragraph, task.Checked ? "☒" : "☐", look);
                    break;
                case EmphasisInline { DelimiterChar: '~' } strike:
                    Inline(paragraph, strike, look with { Strike = true });
                    break;
                case EmphasisInline emphasis:
                    Inline(paragraph, emphasis, emphasis.DelimiterCount == 2
                        ? look with { Bold = true, Own = look.Own == "b" ? null : look.Own }
                        : look with { Italic = true, Own = look.Own == "i" ? null : look.Own });
                    break;
                case LinkInline { IsImage: true } image:
                    Picture(paragraph, editor.Images[image.Url ?? ""], Literal(MarkdownText.Plain(image)));
                    break;
                case LinkInline link:
                    Inline(paragraph, link, look with { Link = link.Url });
                    break;
                case AutolinkInline link:
                    Write(paragraph, link.Url, look with { Link = link.IsEmail ? "mailto:" + link.Url : link.Url });
                    break;
                case LineBreakInline line when line.IsHard:
                    paragraph.Add(new XElement(W + "r", new XElement(W + "br")));
                    break;
                case LineBreakInline:
                    Write(paragraph, " ", look);
                    break;
                case HtmlInline html when LineBreakTag().IsMatch(html.Tag):
                    paragraph.Add(new XElement(W + "r", new XElement(W + "br")));
                    break;
                case HtmlInline html when !FormattingTag().IsMatch(html.Tag):
                    Write(paragraph, html.Tag, look);
                    break;
                case ContainerInline inner:
                    Inline(paragraph, inner, look);
                    break;
            }
        }
    }

    /// <summary>Schreibt Text. Wo er auf eine neue Fußnote verweist, entsteht sie.</summary>
    private void Write(XElement paragraph, string text, Look look, bool isCode = false)
    {
        if (_notes.Count == 0 || !NoteMark().IsMatch(text))
        {
            WriteText(paragraph, text, look, isCode);
            return;
        }

        if (isCode)
        {
            WriteText(paragraph, Literal(text), look, isCode);
            return;
        }

        // Der Verweis steht hinter einem Link, nicht darin.
        look = look.Link is null ? look : look with { Link = WithoutNotes(look.Link) };
        foreach (var (index, piece) in NoteMark().Split(text).Index())
        {
            if (index % 2 == 0)
            {
                WriteText(paragraph, piece, look, isCode);
                continue;
            }

            var note = _notes[piece[0] - FirstNote];
            note.IsUsed = true;
            paragraph.Add(editor.Notes.Add(_noteTexts[note.Mark]));
        }
    }

    private void WriteText(XElement paragraph, string text, Look look, bool isCode)
    {
        if (text.Length == 0)
        {
            return;
        }

        if (!MarkdownText.IsLinkTarget(look.Link) && !editor.LinkTargets.Contains(look.Link ?? ""))
        {
            paragraph.Add(Run(text, look, isCode));
            return;
        }

        var run = Run(text, look, isCode);
        if (editor.Parts.Styles.ByName(StyleKind.Character, "Hyperlink") is { } style)
        {
            RunProperty(run, Element("rStyle", style.Id));
        }
        else
        {
            RunProperty(run, Element("color", "0563C1"));
            RunProperty(run, Element("u", "single"));
        }

        if (look.Link!.StartsWith('#'))
        {
            paragraph.Add(new XElement(W + "hyperlink", Attribute("anchor", look.Link[1..]), run));
            return;
        }

        Root(paragraph).Declare("r", Ns.R);
        paragraph.Add(new XElement(W + "hyperlink", new XAttribute(Ns.R + "id", editor.Parts.Package.RelateExternal(part, "hyperlink", look.Link)), run));
    }

    private static XElement Root(XElement node) => node.AncestorsAndSelf().Last();

    public static void RunProperty(XElement run, XElement property)
    {
        var properties = run.Element(W + "rPr");
        if (properties is null)
        {
            run.AddFirst(properties = new XElement(W + "rPr"));
        }

        properties.Place(property, RunOrder);
    }

    private static XElement Run(string text, Look look, bool isCode = false)
    {
        var run = new XElement(W + "r", WordEditor.TextElements(Xml.Clean(ParagraphText.Bare(text))));
        if (isCode)
        {
            RunProperty(run, MonospaceFont());
        }

        foreach (var (isOn, name) in new[] { (look.Bold, "b"), (look.Italic, "i"), (look.Strike, "strike") })
        {
            if (isOn)
            {
                var property = new XElement(W + name);
                if (look.Own == name)
                {
                    property.AddAnnotation(new OwnChoice());
                }

                RunProperty(run, property);
            }
        }

        return run;
    }

    private void Picture(XElement paragraph, byte[] data, string description)
    {
        var info = ImageInfo.Read(data);
        // Höchstens so breit wie der Text und 20 cm hoch.
        var scale = Math.Min(1.0, Math.Min((double)editor.TextWidth(anchor) / info.WidthEmu, 7_200_000.0 / info.HeightEmu));
        var (width, height) = ((long)(info.WidthEmu * scale), (long)(info.HeightEmu * scale));
        var package = editor.Parts.Package;
        var name = package.FreeName($"word/media/image{{0}}.{info.Extension}");
        package.Add(name, data, info.MimeType);
        var id = editor.NextDrawingId();

        static XElement A(string name, params object?[] content) => new(Ns.A + name, content);
        static XElement P(string name, params object?[] content) => new(Ns.Pic + name, content);
        static XAttribute At(string name, object value) => new(name, value);

        var picture = P(
            "pic",
            P("nvPicPr", P("cNvPr", At("id", id), At("name", $"Bild {id}"), At("descr", description)), P("cNvPicPr")),
            P("blipFill", A("blip", new XAttribute(Ns.R + "embed", package.Relate(part, "image", name))), A("stretch", A("fillRect"))),
            P(
                "spPr",
                A("xfrm", A("off", At("x", 0), At("y", 0)), A("ext", At("cx", width), At("cy", height))),
                A("prstGeom", At("prst", "rect"), A("avLst"))));
        Root(paragraph).Declare("r", Ns.R);
        paragraph.Add(new XElement(W + "r", new XElement(W + "drawing", new XElement(
            Ns.Wp + "inline",
            new XAttribute(XNamespace.Xmlns + "wp", Ns.Wp),
            new XAttribute(XNamespace.Xmlns + "a", Ns.A),
            new XAttribute(XNamespace.Xmlns + "pic", Ns.Pic),
            At("distT", 0),
            At("distB", 0),
            At("distL", 0),
            At("distR", 0),
            new XElement(Ns.Wp + "extent", At("cx", width), At("cy", height)),
            new XElement(Ns.Wp + "docPr", At("id", id), At("name", $"Bild {id}"), At("descr", description)),
            new XElement(Ns.Wp + "cNvGraphicFramePr", A("graphicFrameLocks", At("noChangeAspect", 1))),
            A("graphic", A("graphicData", At("uri", Ns.Pic.NamespaceName), picture))))));
    }

    [GeneratedRegex(@"^<br\s*/?>$", RegexOptions.IgnoreCase)]
    private static partial Regex LineBreakTag();

    [GeneratedRegex(@"\n|<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex LineBreaks();

    [GeneratedRegex(@"^</?(u|b|i|em|strong|span|sub|sup|p|div)\b[^>]*>$", RegexOptions.IgnoreCase)]
    private static partial Regex FormattingTag();
}

using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Erstellt Word-Dokumente aus Markdown und füllt Word-Vorlagen.</summary>
internal sealed partial class WordEditor
{
    private const int TwipsPerCm = 567;
    private const int EmuPerTwip = 635;

    private static readonly XNamespace W = Ns.W;

    /// <summary>Reihenfolge der Kinder von w:pPr laut Schema.</summary>
    public static readonly string[] ParagraphOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
        "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
        "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
        "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    ];

    private static readonly string[] Bullets = ["•", "–", "▪"];

    private readonly Dictionary<string, string> _roles;
    private readonly string _author;
    private int? _bulletList;
    private int? _numberedList;
    private int _drawings;

    public WordEditor(Package? package, IReadOnlyDictionary<string, byte[]>? images = null, IReadOnlyDictionary<string, string>? roles = null, string language = "de-DE",
        string author = "")
    {
        IsBlank = package is null;
        Parts = new WordParts(package ?? Package.Load(Resource.Read("blank.docx")));
        Images = images ?? new Dictionary<string, byte[]>();
        Comments = new Comments(Parts, author);
        Notes = new Notes(this);
        Language = language;
        _author = author;
        Removal = new Removal(Parts, () => Revisions, Warnings);
        _roles = roles is null ? [] : new Dictionary<string, string>(roles, StringComparer.OrdinalIgnoreCase);
        if (IsBlank)
        {
            Parts.Part("styles")!.Descendants(W + "lang").ToList().ForEach(node => node.Set(W + "val", language));
        }

        _drawings = Parts.TextRoots().Concat(Parts.NoteRoots()).SelectMany(entry => entry.Root.Descendants(Ns.Wp + "docPr")).Select(node => node.Int("id")).Append(0).Max();
    }

    public WordParts Parts { get; }

    public Comments Comments { get; }

    public Notes Notes { get; }

    public Removal Removal { get; }

    /// <summary>Gesetzt, wenn Änderungen als Überarbeitung markiert werden.</summary>
    public Revisions? Revisions { get; private set; }

    /// <summary>Die Blöcke mit den Nummern, die das Modell gelesen hat. Spätere Änderungen verschieben sie nicht.</summary>
    public IReadOnlyList<WordBlock> Blocks => field ??= Parts.Blocks();

    public bool IsBlank { get; }

    public string Language { get; }

    public IReadOnlyDictionary<string, byte[]> Images { get; }

    /// <summary>Linkziele, die im Dokument schon vorkommen: Textmarken als #name, Dateien und relative Adressen.</summary>
    public IReadOnlySet<string> LinkTargets => field ??= Parts.Body.Descendants(W + "bookmarkStart").Select(node => $"#{node.Get(W + "name")}")
        .Concat(Parts.Body.Descendants(W + "hyperlink").Select(node => $"#{node.Get(W + "anchor")}"))
        .Concat(Parts.Package.Relations(Parts.Main).Where(relation => relation is { IsExternal: true, Kind: "hyperlink" }).Select(relation => relation.Target)).ToHashSet();

    public List<string> Warnings { get; } = [];

    public bool HasContent => Parts.Body.Elements().Any(node => node.Name != W + "sectPr" && (node.Value.Trim().Length > 0 || node.Descendants(W + "drawing").Any()));

    public int NextDrawingId() => ++_drawings;

    /// <summary>Ab jetzt sind ersetzter und eingefügter Text als Überarbeitung markiert.</summary>
    public void TrackChanges() => Revisions = new Revisions(Parts, _author);

    // Formatvorlagen

    /// <summary>Die Vorlage für eine Aufgabe: zuerst die Wahl aus der YAML-Datei, dann die üblichen Namen.</summary>
    public WordStyle? Style(StyleKind kind, string role, params IEnumerable<string> names)
    {
        if (_roles.TryGetValue(role, out var chosen))
        {
            if (Parts.Styles.ByName(kind, chosen) is { } style)
            {
                return style;
            }

            Warnings.Add($"The template has no style '{chosen}' for {role}.");
            _roles.Remove(role);
        }

        return names.Select(name => Parts.Styles.ByName(kind, name)).FirstOrDefault(style => style is not null);
    }

    public WordStyle? ParagraphStyle(string role, params IEnumerable<string> names) => Style(StyleKind.Paragraph, role, names);

    // Vorlage füllen

    /// <summary>Entfernt den Text, aber behält Seiteneinrichtung, Kopf- und Fußzeilen und Formatvorlagen.</summary>
    public void Clear() => Parts.Body.Elements().Where(node => node != LastSection).ToList().ForEach(node => node.Remove());

    private XElement? LastSection => Parts.Body.Elements(W + "sectPr").LastOrDefault();

    public bool HasMarker(string name) =>
        Parts.Body.Descendants(W + "p").SelectMany(p => Placeholders.Tokens(WordParts.OwnTextNodes(p).TextOf()))
            .Any(token => token.Equals(name, StringComparison.OrdinalIgnoreCase));

    public void Fill(Values values, string? blockMarker = null)
    {
        foreach (var (part, root) in Parts.TextRoots())
        {
            foreach (var control in root.Descendants(W + "sdt").ToList())
            {
                FillControl(control, values);
            }

            foreach (var row in root.Descendants(W + "tr").ToList())
            {
                RepeatRow(part, row, values);
            }

            foreach (var paragraph in root.Descendants(W + "p").ToList())
            {
                FillParagraph(part, paragraph, values, null, blockMarker);
            }
        }

        // In einer Fuß- oder Endnote steht der Wert immer in ihrer Zeile. Als eigener Block nähme er der Note ihre Nummer.
        foreach (var paragraph in Parts.NoteRoots().SelectMany(entry => entry.Root.Descendants(W + "p")).ToList())
        {
            var nodes = WordParts.OwnTextNodes(paragraph);
            if (Placeholders.Substitute(nodes, values, null))
            {
                nodes.ForEach(SplitLines);
            }
        }
    }

    private void FillControl(XElement control, Values values)
    {
        var (properties, content) = (control.Element(W + "sdtPr"), control.Element(W + "sdtContent"));
        if (WordParts.ControlName(control) is not { } name || content is null
            || !values.TryFind(name, null, out var value) || value is null or List<object?> or Dictionary<string, object?>)
        {
            return;
        }

        var text = Placeholders.AsText(value);
        properties!.Elements(W + "showingPlcHdr").Remove();
        if (properties.Elements().FirstOrDefault(node => node.Name.LocalName == "checkbox") is { } check)
        {
            var isOn = value is true || text.ToLowerInvariant() is "true" or "ja" or "yes" or "x" or "1";
            var state = check.Elements().FirstOrDefault(node => node.Name.LocalName == "checked");
            state?.Set(state.Name.Namespace + "val", isOn ? 1 : 0);
            text = isOn ? "☒" : "☐";
        }

        var nodes = content.Descendants(W + "t").ToList();
        if (nodes.Count > 0)
        {
            nodes[0].Value = text;
            nodes.Skip(1).ToList().ForEach(node => node.Value = "");
            // Die graue Schrift des Hinweises gehört nur zum leeren Feld.
            if (nodes[0].Parent?.Element(W + "rPr")?.Element(W + "rStyle") is { } hint
                && Parts.Styles.ById(hint.Get(W + "val"))?.Name.Equals("placeholder text", StringComparison.OrdinalIgnoreCase) == true)
            {
                hint.Remove();
            }

            SplitLines(nodes[0]);
            return;
        }

        var added = new XElement(W + "t", text);
        var run = new XElement(W + "r", added);
        if (content.Descendants(W + "p").FirstOrDefault() is { } paragraph)
        {
            paragraph.Add(run);
        }
        else
        {
            content.Add(control.Ancestors(W + "p").Any() ? run : new XElement(W + "p", run));
        }

        SplitLines(added);
    }

    private void RepeatRow(string part, XElement row, Values values)
    {
        var tokens = row.Descendants(W + "p").Where(p => p.Ancestors(W + "tr").First() == row)
            .SelectMany(p => Placeholders.Tokens(WordParts.OwnTextNodes(p).TextOf()));
        if (values.ListFor(tokens) is not var (name, entries))
        {
            return;
        }

        for (var index = 0; index < entries.Count; index++)
        {
            var copy = new XElement(row);
            row.AddBeforeSelf(copy);
            foreach (var paragraph in copy.Descendants(W + "p").ToList())
            {
                FillParagraph(part, paragraph, values, new RowItem(name, index, entries[index]), null);
            }
        }

        var table = row.Ancestors(W + "tbl").First();
        row.Remove();
        if (!table.Descendants(W + "tr").Any())
        {
            table.Remove();
        }
    }

    private void FillParagraph(string part, XElement paragraph, Values values, RowItem? item, string? blockMarker)
    {
        var nodes = WordParts.OwnTextNodes(paragraph);
        var text = nodes.TextOf();
        var tokens = Placeholders.Tokens(text);
        if (tokens.Count == 0)
        {
            return;
        }

        if (tokens.Count == 1 && Placeholders.IsAlone(text) && values.TryFind(tokens[0], item, out var value) && value is string markdown
            && (tokens[0].Equals(blockMarker, StringComparison.OrdinalIgnoreCase) || markdown.Trim().Contains('\n', StringComparison.Ordinal)))
        {
            ReplaceWithBlocks(part, paragraph, markdown);
            return;
        }

        if (Placeholders.Substitute(nodes, values, item))
        {
            nodes.ForEach(SplitLines);
        }
    }

    private void ReplaceWithBlocks(string part, XElement paragraph, string markdown)
    {
        var style = Parts.Styles.OfParagraph(paragraph);
        new MarkdownRenderer(this, part, paragraph, style is { IsDefault: false } ? style : null).Render(markdown, wholeDocument: false);
        // Ein Abschnittswechsel steckt in diesem Absatz, oder Word verlangt am Ende der Zelle einen Absatz.
        var isNeeded = paragraph.Element(W + "pPr")?.Element(W + "sectPr") is not null
            || (paragraph.Parent!.Name == W + "tc" && !paragraph.ElementsAfterSelf().Any() && paragraph.ElementsBeforeSelf().LastOrDefault()?.Name != W + "p");
        if (isNeeded)
        {
            WordParts.OwnTextNodes(paragraph).ForEach(node => node.Value = "");
        }
        else
        {
            paragraph.Remove();
        }
    }

    /// <summary>
    /// Ersetzt Wortlaut im ganzen Dokument, auch in Fuß- und Endnoten, außer in Blöcken, die ohnehin wegfallen oder neu
    /// geschrieben werden.
    /// </summary>
    public Dictionary<string, int> Replace(IReadOnlyDictionary<string, string> replacements, IReadOnlySet<XElement> without)
    {
        var counts = replacements.Keys.ToDictionary(key => key, _ => 0);
        var paragraphs = Parts.TextRoots().Concat(Parts.NoteRoots()).SelectMany(entry => entry.Root.Descendants(W + "p"))
            .Where(paragraph => without.Count == 0 || !paragraph.AncestorsAndSelf().Any(without.Contains));
        foreach (var paragraph in paragraphs.ToList())
        {
            if (Revisions is not null)
            {
                // Jede Ersetzung teilt Textabschnitte, deshalb zählt für die nächste der neue Stand.
                foreach (var replacement in replacements)
                {
                    Placeholders.ReplaceLiterals(WordParts.OwnTextNodes(paragraph), [replacement], counts, Revisions.Replace);
                }

                continue;
            }

            var nodes = WordParts.OwnTextNodes(paragraph);
            if (Placeholders.ReplaceLiterals(nodes, replacements, counts))
            {
                nodes.ForEach(SplitLines);
            }
        }

        return counts;
    }

    // Mitten im Dokument einfügen

    /// <summary>Was an einer Stelle erscheint: neuer Text als Markdown oder Blöcke, die dorthin umziehen.</summary>
    public sealed class Arrival(int afterBlock, string markdown = "")
    {
        public int AfterBlock => afterBlock;

        public string Markdown => markdown;

        public List<XElement> Moved { get; } = [];
    }

    /// <summary>Eine Stelle, an der Text entsteht.</summary>
    private sealed record Place(XElement Anchor, int AfterBlock, List<Arrival> Arrivals);

    private readonly List<Place> _places = [];

    /// <summary>
    /// Merkt sich die Stellen für neuen Text. Das geschieht vor allen anderen Änderungen, weil die Nummern der Blöcke
    /// für das Dokument gelten, wie das Modell es gelesen hat.
    /// </summary>
    public void Reserve(IEnumerable<Arrival> arrivals)
    {
        // Von hinten nach vorn, damit mehrere Texte an derselben Stelle in der Reihenfolge ihrer Nummern stehen.
        foreach (var group in arrivals.GroupBy(arrival => arrival.AfterBlock).OrderByDescending(group => group.Key))
        {
            if (group.Key < 0 || group.Key > Blocks.Count)
            {
                throw new DocumentException($"after_block must be between 0 and {Blocks.Count}, as shown by read_docx.");
            }

            var anchor = new XElement(W + "p");
            var before = group.Key == 0 ? null : EndOf(group.Key);
            if (before is null)
            {
                Parts.Body.AddFirst(anchor);
            }
            else
            {
                before.AddAfterSelf(anchor);
                // Der Abschnittswechsel bleibt hinter dem neuen Text, sonst stünde dieser schon auf der nächsten Seite.
                if (before.Element(W + "pPr")?.Element(W + "sectPr") is { } section && WordParts.PlainText(before).Trim().Length > 0)
                {
                    section.Remove();
                    anchor.Add(new XElement(W + "pPr", section));
                }
            }

            RememberLook(group.Key);
            _places.Add(new Place(anchor, group.Key, [.. group]));
        }
    }

    /// <summary>Schreibt das Vorgemerkte an seine Stellen.</summary>
    public void Insert()
    {
        foreach (var (anchor, number, arrivals) in _places)
        {
            var before = anchor.ElementsBeforeSelf().LastOrDefault();
            var near = new[] { number, number + 1 }.Where(other => other >= 1 && other <= Blocks.Count).Select(other => Blocks[other - 1].Node).ToList();
            var added = new List<XElement>();
            foreach (var arrival in arrivals)
            {
                anchor.AddBeforeSelf(arrival.Moved);
                added.AddRange(arrival.Moved);
                if (arrival.Markdown.Length > 0)
                {
                    added.AddRange(Render(anchor, arrival.Markdown, number, near.Where(node => Parts.ListOf(node) is not null)));
                }
            }

            var isEnd = anchor.ElementsAfterSelf().All(node => node.Name == W + "sectPr");
            if (anchor.Element(W + "pPr")?.Element(W + "sectPr") is { } section && (added.LastOrDefault() ?? before) is { } last)
            {
                section.Remove();
                if (last.Name == W + "p")
                {
                    isEnd = true;
                    MarkdownRenderer.Property(last, section);
                }
                else
                {
                    last.AddAfterSelf(new XElement(W + "p", new XElement(W + "pPr", section)));
                }
            }

            anchor.Remove();
            Revisions?.MarkAsNew(added, isEnd ? before : null);
        }

        _places.Clear();
    }

    /// <summary>Setzt Markdown vor den Anker. Es sieht aus wie der Text an dieser Stelle.</summary>
    /// <param name="anchor">Vor diesem Element entsteht der Text.</param>
    /// <param name="markdown">Der neue Text.</param>
    /// <param name="number">Nummer des Blocks, in dessen Nähe er steht.</param>
    /// <param name="models">Vorhandene Absätze. Neue derselben Art, etwa Punkte derselben Liste, übernehmen ihr Format.</param>
    public List<XElement> Render(XElement anchor, string markdown, int number, IEnumerable<XElement> models)
    {
        var (style, layout, font, tableFont) = _surroundings.GetValueOrDefault(number) ?? Surroundings(number);
        var before = anchor.ElementsBeforeSelf().LastOrDefault();
        new MarkdownRenderer(this, Parts.Main, anchor, style is { IsDefault: false } ? style : null, layout).Render(markdown, wholeDocument: false);
        var added = Added(anchor, before);
        var known = models.Where(node => node.Name == W + "p").ToList();
        foreach (var paragraph in added.SelectMany(node => node.DescendantsAndSelf(W + "p")).ToList())
        {
            var isInTable = paragraph.Parent!.Name == W + "tc";
            if (!isInTable && known.Count > 0 && Adopt(paragraph, known) is { } model)
            {
                MarkdownRenderer.DropOwnChoices(paragraph);
                Dress(paragraph, Font(model));
            }
            else if (Parts.Styles.HeadingLevel(paragraph) is null)
            {
                Dress(paragraph, isInTable ? tableFont : font);
            }
        }

        return added;
    }

    /// <summary>Text mit Auszeichnungen für eine Tabellenzelle oder eine Fußnote.</summary>
    /// <param name="text">Der Text in einer Zeile.</param>
    /// <param name="part">Teil des Pakets, in den er kommt. Dort entstehen die Beziehungen für Links und Bilder.</param>
    public XElement Line(string text, string? part = null) => new MarkdownRenderer(this, part ?? Parts.Main, Parts.Body, null).Line(text);

    /// <summary>Übernimmt das Format eines vorhandenen Absatzes derselben Art: Text, Überschrift oder Listenpunkt derselben Ebene.</summary>
    private XElement? Adopt(XElement paragraph, List<XElement> models)
    {
        var (list, level) = (Parts.ListOf(paragraph), Parts.Styles.HeadingLevel(paragraph));
        var model = models.Find(node => IsAlike(node, paragraph));
        var isDeeper = false;
        if (model is null && list is { } wanted)
        {
            // Ein Unterpunkt einer vorhandenen Liste. Deren Einzug je Ebene steht in der Listendefinition.
            model = models.Find(node => Parts.ListOf(node) is { } other && other.IsOrdered == wanted.IsOrdered && node.Element(W + "pPr")?.Element(W + "numPr") is not null);
            isDeeper = model is not null;
        }

        if (model is null || (list is null && level is null && !(IsPlain(model) && IsPlain(paragraph) && paragraph.Element(W + "pPr")?.Element(W + "shd") is null)))
        {
            return null;
        }

        var properties = new XElement(model.Element(W + "pPr") ?? new XElement(W + "pPr"));
        properties.Elements().Where(node => node.Name.LocalName is "rPr" or "sectPr" or "framePr" or "pPrChange" || (isDeeper && node.Name.LocalName == "ind")).Remove();
        if (isDeeper)
        {
            properties.Element(W + "numPr")!.Ensure(W + "ilvl", ["ilvl", "numId"]).Set(W + "val", list!.Value.Level);
        }

        paragraph.Element(W + "pPr")?.Remove();
        if (properties.HasElements)
        {
            paragraph.AddFirst(properties);
        }

        return model;
    }

    /// <summary>Ob zwei Absätze dieselbe Aufgabe haben: Überschrift oder Listenpunkt derselben Ebene, oder beide keines von beiden.</summary>
    public bool IsAlike(XElement one, XElement other) =>
        Parts.Styles.HeadingLevel(one) is { } level ? level == Parts.Styles.HeadingLevel(other) : Parts.Styles.HeadingLevel(other) is null && Parts.ListOf(one) == Parts.ListOf(other);

    /// <summary>Was vor dem Anker neu entstanden ist.</summary>
    private static List<XElement> Added(XElement anchor, XElement? before) =>
        [.. anchor.ElementsBeforeSelf().Reverse().TakeWhile(node => node != before).Reverse()];

    /// <summary>Ob danach im Dokument nur noch die Seiteneinrichtung kommt.</summary>
    public bool IsLast(XElement block) => block.ElementsAfterSelf().All(node => node.Name == W + "sectPr" || IsPlace(node));

    private bool IsPlace(XElement node) => _places.Exists(place => place.Anchor == node);

    /// <summary>Eine Kopie für eine zweite Stelle: mit eigenen Nummern, ohne Textmarken, Kommentare und Markierungen.</summary>
    public List<XElement> Copy(XElement node)
    {
        var holder = new XElement(W + "p", new XElement(node));
        Neutralize(holder);
        foreach (var drawing in holder.Descendants(Ns.Wp + "docPr"))
        {
            drawing.Set("id", NextDrawingId());
        }

        // Ältere Zeichnungen haben Namen statt Nummern. Eingebettete Objekte verweisen darauf.
        foreach (var shape in holder.Descendants().Where(shape => shape.Name.Namespace == Ns.V && shape.Name.LocalName != "shapetype" && shape.Get("id") is not null).ToList())
        {
            var (id, copy) = (shape.Get("id"), $"{shape.Get("id")}_{Parts.NextMarkId()}");
            holder.Descendants().Attributes().Where(attribute => attribute.Value == id && attribute.Name.LocalName.ToLowerInvariant() is ("id" or "shapeid")).ToList().ForEach(attribute => attribute.Value = copy);
        }

        holder.Descendants(W + "r").Where(run => run.Elements().All(child => child.Name == W + "rPr")).ToList().ForEach(run => run.Remove());
        var copies = holder.Elements().ToList();
        copies.ForEach(copy => copy.Remove());
        return copies;
    }

    /// <summary>Entfernt, was es nur einmal geben darf oder was zu den Überarbeitungen des Originals gehört.</summary>
    private void Neutralize(XElement holder)
    {
        foreach (var part in holder.Descendants().ToList())
        {
            var name = part.Name.LocalName;
            if (part.Parent is null || part.Name.Namespace != W)
            {
                continue;
            }

            if (name is "del" or "moveFrom" or "cellIns" or "cellDel" or "cellMerge" or "commentReference" or "sectPr" or "proofErr" || name.EndsWith("Change", StringComparison.Ordinal)
                || name.EndsWith("RangeStart", StringComparison.Ordinal) || name.EndsWith("RangeEnd", StringComparison.Ordinal)
                || name is "bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd"
                || (name == "tr" && Revisions.IsMarked(part, "del")))
            {
                part.Remove();
            }
            else if (name is "ins" or "moveTo")
            {
                part.ReplaceWith(part.Elements());
            }
            else if (name == "fldSimple")
            {
                Runs.Expand(part);
            }
            else if (name is "footnoteReference" or "endnoteReference")
            {
                CopyNote(part, name[..^9]);
            }
        }

        holder.Descendants().Attributes().Where(attribute => attribute.Name.LocalName is "paraId" or "textId").Remove();
    }

    /// <summary>Jede Fußnote gehört zu genau einem Verweis. Eine zweite Stelle braucht deshalb eine eigene.</summary>
    private void CopyNote(XElement reference, string kind)
    {
        var notes = Parts.Part(kind + "s");
        if (notes?.Elements(W + kind).FirstOrDefault(node => node.Get(W + "id") == reference.Get(W + "id")) is { } note)
        {
            var copy = new XElement(note);
            Neutralize(copy);
            var id = notes.Elements(W + kind).Max(node => node.Int(W + "id")) + 1;
            copy.Set(W + "id", id);
            notes.Add(copy);
            reference.Set(W + "id", id);
            Notes.Created(kind, id);
        }
    }

    /// <summary>Hält Tabellen getrennt, zwischen denen Text weggefallen ist. Ohne Absatz dazwischen würden sie in Word zu einer.</summary>
    public void KeepTablesApart()
    {
        XElement? table = null;
        XElement? gap = null;
        if (Parts.Body.Elements().All(node => node.Name == W + "sectPr"))
        {
            Parts.Body.AddFirst(new XElement(W + "p"));
            return;
        }

        foreach (var block in Parts.Blocks().Select(block => block.Node))
        {
            if (block.Name == W + "p" && Revisions?.Vanishes(block) == true)
            {
                gap = block;
                continue;
            }

            if (block.Name == W + "tbl" && block.Elements(W + "tr").Any() && block.Elements(W + "tr").All(row => Revisions.IsMarked(row, "del")))
            {
                continue;
            }

            if (block.Name == W + "tbl" && table is not null && table.Parent == block.Parent && !_adjacent.Contains(block))
            {
                if (gap is null)
                {
                    var space = new XElement(W + "p");
                    block.AddBeforeSelf(space);
                    Revisions?.MarkAsNew([space], null);
                }
                else
                {
                    Revisions!.KeepEnd(gap);
                }
            }

            (table, gap) = (block.Name == W + "tbl" ? block : null, null);
        }

        // Word braucht am Ende des Dokuments einen Absatz.
        if (gap is not null)
        {
            Revisions!.KeepEnd(gap);
        }
        else if (table is not null && !_adjacent.Contains(Parts.Body))
        {
            var end = new XElement(W + "p");
            table.AncestorsAndSelf().First(node => node.Parent == Parts.Body).AddAfterSelf(end);
            Revisions?.TakeOver(end, [.. Parts.Blocks().Select(block => block.Node).TakeWhile(node => node != end)]);
        }
    }

    /// <summary>Tabellen, die schon vorher ohne Absatz auf eine andere folgten. Der Textkörper steht für das Ende des Dokuments.</summary>
    private readonly HashSet<XElement> _adjacent = [];

    /// <summary>Merkt sich vor allen Änderungen, welche Tabellen schon aneinander stoßen.</summary>
    public void RememberTables()
    {
        XElement? before = null;
        foreach (var block in Blocks)
        {
            if (block.IsTable && before?.Name == W + "tbl")
            {
                _adjacent.Add(block.Node);
            }

            before = block.Node;
        }

        if (before?.Name == W + "tbl")
        {
            _adjacent.Add(Parts.Body);
        }
    }

    private static readonly string[] SampleLayout = ["bidi", "spacing", "ind", "jc"];

    private static readonly string[] SampleFont = ["rFonts", "color", "sz", "szCs", "lang"];

    /// <summary>Die Schrift des längsten Textabschnitts.</summary>
    private static List<XElement> Font(XElement? sample) =>
        Copied(sample?.Descendants(W + "r").Where(run => run.Elements(W + "t").Any()).MaxBy(run => run.Elements(W + "t").TextOf().Length)?.Element(W + "rPr"), SampleFont);

    private static void Dress(XElement paragraph, List<XElement> font)
    {
        foreach (var run in paragraph.Descendants(W + "r").Where(run => run.Element(W + "rPr")?.Element(W + "rStyle") is null))
        {
            foreach (var property in font.Where(property => run.Element(W + "rPr")?.Element(property.Name) is null))
            {
                MarkdownRenderer.RunProperty(run, new XElement(property));
            }
        }
    }

    private static List<XElement> Copied(XElement? properties, string[] names) =>
        [.. names.Select(name => properties?.Element(W + name)).OfType<XElement>()];

    /// <summary>
    /// Das Element, hinter dem neuer Text stehen darf. Er gehört nicht in ein Verzeichnis, das Word neu erstellt, nicht
    /// in ein Feld über mehrere Absätze und nicht in eine Textmarke, die mit dem Block endet.
    /// </summary>
    private XElement EndOf(int number)
    {
        var blocks = Blocks;
        static int Open(WordBlock block) =>
            block.Node.Descendants(W + "fldChar").Sum(mark => mark.Get(W + "fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 });

        var depth = blocks.Take(number).Sum(Open);
        var last = number;
        while (depth > 0 && last < blocks.Count)
        {
            depth += Open(blocks[last]);
            last++;
        }

        var node = blocks[(depth > 0 ? number : last) - 1].Node;
        foreach (var outer in node.Ancestors().TakeWhile(parent => parent != Parts.Body).ToList())
        {
            var isBuiltByWord = outer.Name == W + "sdt" && outer.Element(W + "sdtPr")?.Element(W + "docPartObj") is not null;
            if (isBuiltByWord || !node.ElementsAfterSelf().Any())
            {
                node = outer;
            }
        }

        while (node.ElementsAfterSelf().FirstOrDefault() is { } next && next.Name.LocalName.EndsWith("End", StringComparison.Ordinal))
        {
            node = next;
        }

        return node;
    }

    /// <summary>Der nächste gewöhnliche Absatz. Er zeigt, wie der Text an dieser Stelle aussieht.</summary>
    private sealed record Look(WordStyle? Style, List<XElement> Layout, List<XElement> Font, List<XElement> TableFont);

    private readonly Dictionary<int, Look> _surroundings = [];

    /// <summary>Merkt sich, wie der Text an dieser Stelle aussieht, bevor andere Änderungen ihn löschen oder umformatieren.</summary>
    public void RememberLook(int number) => _surroundings.TryAdd(number, Surroundings(number));

    private Look Surroundings(int number)
    {
        var sample = Sample(number);
        var table = Blocks.Where(block => block.IsTable).MinBy(block => Math.Abs(block.Number - number))?.Node;
        return new Look(sample is null ? null : Parts.Styles.OfParagraph(sample), Copied(sample?.Element(W + "pPr"), SampleLayout), Font(sample), Font(table ?? sample));
    }

    private XElement? Sample(int number)
    {
        var near = Blocks.Where(block => !block.IsTable && Math.Abs(block.Number - number) <= 30 && IsPlain(block.Node))
            .OrderBy(block => Math.Abs(block.Number - number)).ToList();
        return (near.Find(block => WordParts.PlainText(block.Node).Length >= 40) ?? near.FirstOrDefault())?.Node;
    }

    private bool IsPlain(XElement paragraph)
    {
        var chain = Parts.Styles.Chain(Parts.Styles.OfParagraph(paragraph)).ToList();
        return WordParts.OwnTextNodes(paragraph).TextOf().Trim().Length > 0
            && chain.Select(style => style.Node).Prepend(paragraph).All(node => node.Element(W + "pPr")?.Element(W + "numPr") is null)
            && Parts.Styles.HeadingLevel(paragraph) is null
            && !chain.Any(style => SpecialStyle().IsMatch(style.Name))
            && !paragraph.Ancestors(W + "sdt").Any();
    }

    [GeneratedRegex("^(title|subtitle|caption|toc|table of|quote|intense quote|list|header|footer|footnote|endnote|code|html)", RegexOptions.IgnoreCase)]
    private static partial Regex SpecialStyle();

    /// <summary>
    /// Bittet Word, Verzeichnisse und Querverweise beim Öffnen neu zu berechnen. Ihr gespeicherter Text passt nach dem
    /// Ergänzen nicht mehr. Kopf- und Fußzeilen aktualisiert Word ohnehin.
    /// </summary>
    public bool RefreshFields()
    {
        var hasFields = Parts.Body.Descendants(W + "instrText").Select(node => node.Value)
            .Concat(Parts.Body.Descendants(W + "fldSimple").Select(node => node.Get(W + "instr") ?? ""))
            .Any(text => StaleField().IsMatch(text));
        if (!hasFields || Parts.Part("settings") is not { } settings)
        {
            return false;
        }

        settings.Elements(W + "updateFields").Remove();
        var node = new XElement(W + "updateFields", new XAttribute(W + "val", "true"));
        if (settings.Elements().FirstOrDefault(child => AfterUpdateFields.Contains(child.Name.LocalName)) is { } next)
        {
            next.AddBeforeSelf(node);
        }
        else
        {
            settings.Add(node);
        }

        return true;
    }

    [GeneratedRegex(@"^\s*(TOC|REF|PAGEREF|NOTEREF|INDEX|SEQ)\b", RegexOptions.IgnoreCase)]
    private static partial Regex StaleField();

    /// <summary>Was in settings.xml laut Schema auf updateFields folgt, in dieser Reihenfolge.</summary>
    internal static readonly string[] AfterUpdateFields =
    [
        "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang",
        "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
        "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator", "docId",
        "conflictMode", "discardImageEditingData", "defaultImageDpi", "chartTrackingRefBased", "persistentDocumentId",
    ];

    /// <summary>Hängt Markdown an das Ende des Dokuments an.</summary>
    public void Append(string markdown, bool wholeDocument)
    {
        var end = LastSection;
        var anchor = end ?? new XElement(W + "p");
        if (end is null)
        {
            Parts.Body.Add(anchor);
        }

        var (previous, before) = (anchor.ElementsBeforeSelf().LastOrDefault(), anchor.ElementsBeforeSelf().LastOrDefault(node => !IsPlace(node)));
        new MarkdownRenderer(this, Parts.Main, anchor, null).Render(markdown, wholeDocument);
        Revisions?.MarkAsNew(Added(anchor, previous), before);
        if (end is null)
        {
            anchor.Remove();
        }
    }

    /// <summary>Breite des Textes in EMU, dort wo der Anker steht. Seitenformat und Spalten gelten je Abschnitt.</summary>
    public long TextWidth(XElement anchor)
    {
        var place = anchor.AncestorsAndSelf().FirstOrDefault(node => node.Parent == Parts.Body);
        var section = place?.ElementsAfterSelf().Prepend(place).Select(SectionOf).FirstOrDefault(node => node is not null) ?? LastSection;
        var (size, margins, columns) = (section?.Element(W + "pgSz"), section?.Element(W + "pgMar"), section?.Element(W + "cols"));
        var width = size.Int(W + "w", 21 * TwipsPerCm) - margins.Int(W + "left") - margins.Int(W + "right");
        var count = Math.Clamp(columns.Int(W + "num", 1), 1, 10);
        width = (width - ((count - 1) * columns.Int(W + "space", 720))) / count;
        return Math.Max(width, 5 * TwipsPerCm) * (long)EmuPerTwip;
    }

    /// <summary>Der Abschnitt, der mit diesem Element des Textkörpers endet.</summary>
    private static XElement? SectionOf(XElement node) =>
        node.Name == W + "sectPr" ? node : node.DescendantsAndSelf(W + "p").Select(p => p.Element(W + "pPr")?.Element(W + "sectPr")).FirstOrDefault(found => found is not null);

    /// <summary>In Word sind Zeilenumbrüche und Tabulatoren Elemente, keine Zeichen.</summary>
    public static void SplitLines(XElement node)
    {
        var text = Xml.Clean(node.Value);
        if (text.IndexOfAny(['\n', '\t']) < 0)
        {
            node.Value = text;
            if (text.Length != text.Trim().Length)
            {
                node.PreserveSpace();
            }

            return;
        }

        node.ReplaceWith(TextElements(text));
    }

    /// <summary>Text als Inhalt eines w:r, mit w:br und w:tab.</summary>
    public static IEnumerable<XElement> TextElements(string text)
    {
        var start = 0;
        for (var index = 0; index <= text.Length; index++)
        {
            if (index < text.Length && text[index] is not ('\n' or '\t'))
            {
                continue;
            }

            if (index > start)
            {
                var node = new XElement(W + "t", text[start..index]);
                node.PreserveSpace();
                yield return node;
            }

            if (index < text.Length)
            {
                yield return new XElement(W + (text[index] == '\n' ? "br" : "tab"));
            }

            start = index + 1;
        }
    }

    // Listen

    /// <summary>
    /// Nummer einer Liste. Aufzählungen teilen sich eine, jede nummerierte Liste bekommt ihre eigene und beginnt neu.
    /// </summary>
    public int NewList(bool isOrdered, int start, int depth)
    {
        var numbering = Numbering();
        if (!isOrdered)
        {
            return _bulletList ??= AddList(numbering, AbstractList(numbering, isOrdered: false), null);
        }

        // Eine Vorlage beschreibt für ihre nummerierte Liste meist nur die erste Ebene.
        var definition = (depth == 0 ? TemplateNumbering(numbering) : null) ?? (_numberedList ??= AbstractList(numbering, isOrdered: true));
        return AddList(numbering, definition, new XElement(
            W + "lvlOverride", new XAttribute(W + "ilvl", depth), new XElement(W + "startOverride", new XAttribute(W + "val", start))));
    }

    private XElement Numbering()
    {
        if (Parts.Part("numbering") is { } root)
        {
            return root;
        }

        root = new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W));
        Parts.Package.Add("word/numbering.xml", root, "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
        Parts.Package.Relate(Parts.Main, "numbering", "word/numbering.xml");
        return root;
    }

    private static int AddList(XElement numbering, int definition, XElement? change)
    {
        var number = numbering.Elements(W + "num").Select(node => node.Int(W + "numId")).Append(0).Max() + 1;
        numbering.Place(
            new XElement(W + "num", new XAttribute(W + "numId", number), new XElement(W + "abstractNumId", new XAttribute(W + "val", definition)), change),
            ["numPicBullet", "abstractNum", "num", "numIdMacAtCleanup"]);
        return number;
    }

    private int? TemplateNumbering(XElement numbering)
    {
        var number = ParagraphStyle("number", "List Number")?.Node.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Get(W + "val");
        return number is null
            ? null
            : numbering.Elements(W + "num").FirstOrDefault(node => node.Get(W + "numId") == number)?.Element(W + "abstractNumId").Int(W + "val");
    }

    private static int AbstractList(XElement numbering, bool isOrdered)
    {
        var number = numbering.Elements(W + "abstractNum").Select(node => node.Int(W + "abstractNumId")).Append(-1).Max() + 1;
        string[] formats = ["decimal", "lowerLetter", "lowerRoman"];
        var levels = Enumerable.Range(0, 9).Select(level => new XElement(
            W + "lvl",
            new XAttribute(W + "ilvl", level),
            new XElement(W + "start", new XAttribute(W + "val", 1)),
            new XElement(W + "numFmt", new XAttribute(W + "val", isOrdered ? formats[level % 3] : "bullet")),
            new XElement(W + "lvlText", new XAttribute(W + "val", isOrdered ? $"%{level + 1}." : Bullets[level % 3])),
            new XElement(W + "lvlJc", new XAttribute(W + "val", "left")),
            new XElement(
                W + "pPr", new XElement(W + "ind", new XAttribute(W + "left", 360 * (level + 1)), new XAttribute(W + "hanging", 360)))));
        numbering.Place(
            new XElement(
                W + "abstractNum",
                new XAttribute(W + "abstractNumId", number),
                new XElement(W + "multiLevelType", new XAttribute(W + "val", "multilevel")),
                levels),
            ["numPicBullet", "abstractNum", "num", "numIdMacAtCleanup"]);
        return number;
    }

    public byte[] Save(string? title)
    {
        Parts.Package.UpdateProperties(title, IsBlank);
        return Parts.Package.Save();
    }
}

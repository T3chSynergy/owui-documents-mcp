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
    private Revisions? _revisions;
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
        Language = language;
        _author = author;
        _roles = roles is null ? [] : new Dictionary<string, string>(roles, StringComparer.OrdinalIgnoreCase);
        if (IsBlank)
        {
            Parts.Part("styles")!.Descendants(W + "lang").ToList().ForEach(node => node.Set(W + "val", language));
        }

        _drawings = Parts.TextRoots().SelectMany(entry => entry.Root.Descendants(Ns.Wp + "docPr")).Select(node => node.Int("id")).Append(0).Max();
    }

    public WordParts Parts { get; }

    public Comments Comments { get; }

    public bool IsBlank { get; }

    public string Language { get; }

    public IReadOnlyDictionary<string, byte[]> Images { get; }

    public List<string> Warnings { get; } = [];

    public bool HasContent => Parts.Body.Elements().Any(node => node.Name != W + "sectPr" && (node.Value.Trim().Length > 0 || node.Descendants(W + "drawing").Any()));

    public int NextDrawingId() => ++_drawings;

    /// <summary>Ab jetzt sind ersetzter und eingefügter Text als Überarbeitung markiert.</summary>
    public void TrackChanges() => _revisions = new Revisions(Parts, _author);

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

    public Dictionary<string, int> Replace(IReadOnlyDictionary<string, string> replacements)
    {
        var counts = replacements.Keys.ToDictionary(key => key, _ => 0);
        foreach (var paragraph in Parts.TextRoots().SelectMany(entry => entry.Root.Descendants(W + "p")).ToList())
        {
            if (_revisions is not null)
            {
                // Jede Ersetzung teilt Textabschnitte, deshalb zählt für die nächste der neue Stand.
                foreach (var replacement in replacements)
                {
                    Placeholders.ReplaceLiterals(WordParts.OwnTextNodes(paragraph), [replacement], counts, _revisions.Replace);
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

    /// <summary>Eine Stelle, an der neuer Text entsteht. Absatz und Tabelle in der Nähe zeigen, wie er aussehen soll.</summary>
    private sealed record Place(XElement Anchor, XElement? Before, string Markdown, XElement? Sample, XElement? SampleTable);

    private readonly List<Place> _places = [];

    /// <summary>
    /// Merkt sich die Stellen für neuen Text. Das geschieht vor allen anderen Änderungen, weil die Nummern der Blöcke
    /// für das Dokument gelten, wie das Modell es gelesen hat.
    /// </summary>
    public void Reserve(IEnumerable<(int AfterBlock, string Markdown)> texts)
    {
        var blocks = Parts.Blocks();
        // Von hinten nach vorn, damit mehrere Texte an derselben Stelle in der Reihenfolge ihrer Nummern stehen.
        foreach (var text in texts.GroupBy(text => text.AfterBlock).OrderByDescending(group => group.Key))
        {
            if (text.Key < 0 || text.Key > blocks.Count)
            {
                throw new DocumentException($"insert: after_block must be between 0 and {blocks.Count}, as shown by read_docx.");
            }

            var anchor = new XElement(W + "p");
            var before = text.Key == 0 ? null : EndOf(blocks, text.Key);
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

            var table = blocks.Where(block => block.IsTable).MinBy(block => Math.Abs(block.Number - text.Key))?.Node;
            _places.Add(new Place(anchor, before, string.Join("\n\n", text.Select(entry => entry.Markdown)), Sample(blocks, text.Key), table));
        }
    }

    /// <summary>Schreibt den vorgemerkten Text an seine Stellen.</summary>
    public void Insert()
    {
        foreach (var (anchor, before, markdown, sample, table) in _places)
        {
            var style = sample is null ? null : Parts.Styles.OfParagraph(sample);
            var layout = Copied(sample?.Element(W + "pPr"), SampleLayout);
            var (font, tableFont) = (Font(sample), Font(table ?? sample));
            new MarkdownRenderer(this, Parts.Main, anchor, style is { IsDefault: false } ? style : null, layout).Render(markdown, wholeDocument: false);
            var added = Added(anchor, before);
            foreach (var paragraph in added.SelectMany(node => node.DescendantsAndSelf(W + "p")).Where(p => Parts.Styles.HeadingLevel(p) is null))
            {
                Dress(paragraph, paragraph.Parent!.Name == W + "tc" ? tableFont : font);
            }

            var isEnd = anchor.ElementsAfterSelf().All(node => node.Name == W + "sectPr");
            if (anchor.Element(W + "pPr")?.Element(W + "sectPr") is { } section && (added.LastOrDefault() ?? before) is { } last)
            {
                isEnd = true;
                section.Remove();
                MarkdownRenderer.Property(last, section);
            }

            anchor.Remove();
            _revisions?.MarkAsNew(added, isEnd ? before : null);
        }

        _places.Clear();
    }

    /// <summary>Was vor dem Anker neu entstanden ist, ohne andere Stellen, die noch auf ihren Text warten.</summary>
    private List<XElement> Added(XElement anchor, XElement? before) =>
        [.. anchor.ElementsBeforeSelf().Reverse().TakeWhile(node => node != before).Where(node => !IsPlace(node)).Reverse()];

    private bool IsPlace(XElement node) => _places.Exists(place => place.Anchor == node);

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
    private XElement EndOf(List<WordBlock> blocks, int number)
    {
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
    private XElement? Sample(List<WordBlock> blocks, int number)
    {
        var near = blocks.Where(block => !block.IsTable && Math.Abs(block.Number - number) <= 30 && IsPlain(block.Node))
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

    /// <summary>Was in settings.xml laut Schema auf updateFields folgt.</summary>
    private static readonly HashSet<string> AfterUpdateFields =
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

        var before = anchor.ElementsBeforeSelf().LastOrDefault(node => !IsPlace(node));
        new MarkdownRenderer(this, Parts.Main, anchor, null).Render(markdown, wholeDocument);
        _revisions?.MarkAsNew(Added(anchor, before), before);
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

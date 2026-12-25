using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>
/// Fuß- und Endnoten. Das Modell schreibt sie wie in Markdown: [^1] im Text und eine Zeile "[^1]: Text". Genau so zeigt
/// read_docx die vorhandenen, damit zurückgegebener Text nichts verändert.
/// </summary>
internal sealed partial class Notes(WordEditor editor)
{
    private const string ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";

    private static readonly XNamespace W = Ns.W;

    private readonly WordParts _parts = editor.Parts;

    /// <summary>Art und Nummer der Noten, die dieser Aufruf angelegt oder kopiert hat.</summary>
    private readonly HashSet<(string Kind, string Id)> _created = [];

    // Lesen

    /// <summary>Verweise auf Noten, wie read_docx sie im Text zeigt, also ohne die in gelöschtem Text.</summary>
    public static IEnumerable<XElement> References(XElement block) =>
        block.Descendants().Where(node => (node.Name == W + "footnoteReference" || node.Name == W + "endnoteReference")
            && !node.Ancestors().TakeWhile(outer => outer != block).Any(outer => outer.Name == W + "del" || outer.Name == W + "moveFrom"));

    /// <summary>Das Zeichen einer Note in read_docx: "2" für eine Fußnote, "e3" für eine Endnote.</summary>
    public static string MarkOf(XElement reference) => $"{(reference.Name == W + "endnoteReference" ? "e" : "")}{reference.Get(W + "id")}";

    /// <summary>Die Noten, auf die ein Block verweist, mit ihrem Text und in der Reihenfolge der Verweise.</summary>
    public static List<(string Mark, string Text)> Of(WordParts parts, XElement block)
    {
        var found = new List<(string Mark, string Text)>();
        foreach (var mark in References(block).Select(MarkOf).Distinct())
        {
            if (Find(parts, mark) is var (part, note, _))
            {
                found.Add((mark, Text(parts, part, note)));
            }
        }

        return found;
    }

    /// <summary>Der Text einer Note in einer Zeile. Mehrere Absätze sind wie in Tabellenzellen durch &lt;br&gt; getrennt.</summary>
    public static string Text(WordParts parts, string part, XElement note)
    {
        var texts = new List<string>();
        foreach (var child in note.Elements())
        {
            if (child.Name == W + "p")
            {
                texts.Add(Read(child));
            }
            else if (child.Name == W + "tbl")
            {
                texts.Add(new TableReader(parts).Nested(child));
            }
            else if (child.Name == W + "sdt")
            {
                texts.AddRange(child.Descendants(W + "p").Select(Read));
            }
        }

        return string.Join("<br>", texts.Where(text => text.Length > 0));

        string Read(XElement paragraph) => new ParagraphReader(parts.Package, part).Read(paragraph).Trim();
    }

    /// <summary>Alle Zeichen von Noten des Dokuments, für Meldungen.</summary>
    private static List<string> All(WordParts parts) =>
    [
        .. new[] { ("footnote", ""), ("endnote", "e") }.SelectMany(kind => parts.Part(kind.Item1 + "s")?.Elements(W + kind.Item1).Where(IsNote)
            .Select(note => kind.Item2 + note.Get(W + "id")) ?? []),
    ];

    /// <summary>Trennlinien stehen im selben Teil wie die Noten, sind aber keine.</summary>
    private static bool IsNote(XElement note) => note.Get(W + "type") is null or "normal";

    private static (string Part, XElement Note, string Kind)? Find(WordParts parts, string mark)
    {
        var (kind, id) = mark.StartsWith('e') ? ("endnote", mark[1..]) : ("footnote", mark);
        if (parts.Package.Related(parts.Main, kind + "s").FirstOrDefault() is not { } part)
        {
            return null;
        }

        var note = parts.Package.Tree(part).Elements(W + kind).FirstOrDefault(node => node.Get(W + "id") == id && IsNote(node));
        return note is null ? null : (part, note, kind);
    }

    // Markdown

    /// <summary>
    /// Nimmt Zeilen wie "[^1]: Text" aus einem Text. An ihrer Stelle bleibt eine Leerzeile, damit die Absätze davor und
    /// danach getrennt bleiben. Zeilen in Codeblöcken bleiben stehen.
    /// </summary>
    /// <param name="text">Markdown.</param>
    /// <param name="isWanted">Welche Zeichen gemeint sind.</param>
    /// <param name="found">Nimmt Zeichen und Text der gefundenen Zeilen auf.</param>
    /// <param name="leavesGap">Ob an der Stelle der Zeile eine Leerzeile bleibt. In einer Zelle wäre sie ein Zeilenumbruch.</param>
    public static string TakeLines(string text, Func<string, bool> isWanted, List<(string Mark, string Text)> found, bool leavesGap = true)
    {
        if (!text.Contains("]:", StringComparison.Ordinal))
        {
            return text;
        }

        var lines = text.Split('\n');
        var kept = new List<string>(lines.Length);
        string? fence = null;
        for (var index = 0; index < lines.Length; index++)
        {
            var line = lines[index];
            if (Fence().Match(line) is { Success: true } mark)
            {
                var signs = mark.Groups[1].Value;
                fence = fence is null ? signs : signs[0] == fence[0] && signs.Length >= fence.Length && mark.Groups[2].Value.Trim().Length == 0 ? null : fence;
                kept.Add(line);
                continue;
            }

            if (fence is not null || Definition().Match(line) is not { Success: true } match || !isWanted(match.Groups[1].Value))
            {
                kept.Add(line);
                continue;
            }

            // Eingerückte Zeilen direkt darunter setzen den Text fort.
            var parts = new List<string> { match.Groups[2].Value.Trim() };
            while (index + 1 < lines.Length && Continuation().IsMatch(lines[index + 1]))
            {
                parts.Add(lines[++index].Trim());
            }

            found.Add((match.Groups[1].Value, string.Join(' ', parts.Where(part => part.Length > 0))));
            if (leavesGap)
            {
                kept.Add("");
            }
        }

        return string.Join('\n', kept);
    }

    /// <summary>Das Zeichen einer Note, wie auch immer das Modell es schreibt: "2", "[^2]" oder "^2".</summary>
    public static string Tidy(string mark) => mark.Trim().TrimEnd(':').Trim('[', ']', ' ').TrimStart('^').Trim();

    [GeneratedRegex(@"^ {0,3}(`{3,}|~{3,})(.*)$")]
    private static partial Regex Fence();

    [GeneratedRegex(@"^[ \t]*\[\^([^\]\[\s]{1,40})\]:[ \t]*(.*)$")]
    private static partial Regex Definition();

    [GeneratedRegex(@"^(?: {2,}|\t)[ \t]*(?!\[\^[^\]\[\s]{1,40}\]:)[^\s⟦]")]
    private static partial Regex Continuation();

    /// <summary>Ein Verweis im Text.</summary>
    [GeneratedRegex(@"\[\^([^\]\[\s]{1,40})\]")]
    public static partial Regex Reference();

    // Neue Fußnoten

    /// <summary>Ob an dieser Stelle eine Fußnote stehen kann. Word kennt sie nur im Textkörper, nicht in Kopf- und Fußzeilen oder Textfeldern.</summary>
    public bool CanAdd(string part, XElement anchor) =>
        part == _parts.Main && !anchor.AncestorsAndSelf().Any(node => node.Name == W + "txbxContent");

    /// <summary>Legt eine Fußnote an.</summary>
    /// <param name="text">Ihr Text mit Auszeichnungen wie **fett**.</param>
    /// <returns>Der Textabschnitt mit dem Verweis, der in den Text gehört.</returns>
    public XElement Add(string text)
    {
        var (part, root) = Part();
        var id = root.Elements(W + "footnote").Select(node => node.Int(W + "id")).Append(0).Max() + 1;
        var paragraph = new XElement(W + "p", Number(new XElement(W + "footnoteRef")), Space());
        if (Style(StyleKind.Paragraph, "footnote text", "FootnoteText", TextStyle) is { } style)
        {
            MarkdownRenderer.Property(paragraph, new XElement(W + "pStyle", new XAttribute(W + "val", style)));
        }

        root.Add(new XElement(W + "footnote", new XAttribute(W + "id", id), paragraph));
        root.Declare("r", Ns.R);
        var content = editor.Line(text, part).Elements().Where(node => node.Name != W + "pPr").ToList();
        content.ForEach(node => node.Remove());
        paragraph.Add(content);
        if (editor.Revisions is { } revisions)
        {
            MarkNew(revisions, [.. paragraph.Elements().Where(node => node.Name != W + "pPr")]);
        }

        Created("footnote", id);
        return Number(new XElement(W + "footnoteReference", new XAttribute(W + "id", id)));
    }

    /// <summary>Merkt sich eine Note, die in diesem Aufruf entstanden ist, etwa als Kopie für einen kopierten Verweis.</summary>
    /// <param name="kind">"footnote" oder "endnote".</param>
    /// <param name="id">Ihre Nummer.</param>
    public void Created(string kind, int id) => _created.Add((kind, $"{id}"));

    /// <summary>
    /// Entfernt neue Noten, deren Verweis es nicht in den Text geschafft hat. Das trifft auch die Kopie für eine Zeile, die
    /// nach dem Vorbild einer anderen entstand und dann eigenen Text bekam.
    /// </summary>
    public void CleanUp()
    {
        foreach (var kind in _created.Select(entry => entry.Kind).Distinct().ToList())
        {
            var used = _parts.Body.Descendants(W + $"{kind}Reference").Select(node => node.Get(W + "id")).ToHashSet();
            _parts.Part($"{kind}s")?.Elements(W + kind).Where(note => note.Get(W + "id") is { } id && _created.Contains((kind, id)) && !used.Contains(id)).ToList()
                .ForEach(note => note.Remove());
        }
    }

    private static XElement Space()
    {
        var text = new XElement(W + "t", " ");
        text.PreserveSpace();
        return new XElement(W + "r", text);
    }

    /// <summary>Ein Textabschnitt mit der hochgestellten Nummer.</summary>
    private XElement Number(XElement mark)
    {
        var look = Style(StyleKind.Character, "footnote reference", "FootnoteReference", ReferenceStyle) is { } style
            ? new XElement(W + "rStyle", new XAttribute(W + "val", style))
            : new XElement(W + "vertAlign", new XAttribute(W + "val", "superscript"));
        return new XElement(W + "r", new XElement(W + "rPr", look), mark);
    }

    /// <summary>
    /// Markiert neuen Inhalt eines Absatzes als eingefügt. Ein Link darf nicht in einer Überarbeitung stehen, dort sind es
    /// seine Textabschnitte.
    /// </summary>
    private static void MarkNew(Revisions revisions, List<XElement> nodes)
    {
        var runs = new List<XElement>();
        foreach (var node in nodes)
        {
            if (node.Name == W + "r")
            {
                runs.Add(node);
                continue;
            }

            Flush();
            if (node.Name == W + "hyperlink" && node.Elements(W + "r").ToList() is { Count: > 0 } inner)
            {
                revisions.MarkInserted(inner);
            }
        }

        Flush();

        void Flush()
        {
            if (runs.Count > 0)
            {
                revisions.MarkInserted(runs);
                runs = [];
            }
        }
    }

    /// <summary>Der Teil mit den Fußnoten. Fehlt er, entsteht er so, wie Word ihn anlegt.</summary>
    private (string Part, XElement Root) Part()
    {
        var package = _parts.Package;
        if (package.Related(_parts.Main, "footnotes").FirstOrDefault() is { } known)
        {
            return (known, package.Tree(known));
        }

        var folder = _parts.Main[..(_parts.Main.LastIndexOf('/') + 1)];
        var name = package.Contains($"{folder}footnotes.xml") ? package.FreeName($"{folder}footnotes{{0}}.xml") : $"{folder}footnotes.xml";
        var root = new XElement(
            W + "footnotes", new XAttribute(XNamespace.Xmlns + "w", W), new XAttribute(XNamespace.Xmlns + "r", Ns.R),
            Line("separator", -1), Line("continuationSeparator", 0));
        package.Add(name, root, ContentType);
        package.Relate(_parts.Main, "footnotes", name);
        if (_parts.Part("settings") is { } settings && settings.Element(W + "footnotePr") is null)
        {
            // Hier steht, welche Einträge die Trennlinien sind.
            var node = new XElement(W + "footnotePr", new[] { -1, 0 }.Select(id => new XElement(W + "footnote", new XAttribute(W + "id", id))));
            var following = WordEditor.AfterUpdateFields.SkipWhile(other => other != "footnotePr").Skip(1).ToHashSet();
            if (settings.Elements().FirstOrDefault(child => following.Contains(child.Name.LocalName)) is { } next)
            {
                next.AddBeforeSelf(node);
            }
            else
            {
                settings.Add(node);
            }
        }

        return (name, root);
    }

    /// <summary>Die Linie zwischen Text und Fußnoten.</summary>
    private static XElement Line(string kind, int id) => new(
        W + "footnote", new XAttribute(W + "type", kind), new XAttribute(W + "id", id),
        new XElement(
            W + "p",
            new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto"))),
            new XElement(W + "r", new XElement(W + kind))));

    /// <summary>Die Kennung einer Formatvorlage, die Word mitbringt. Fehlt sie im Dokument, entsteht sie wie in Word.</summary>
    private string? Style(StyleKind kind, string name, string wanted, Func<string, XElement> build)
    {
        if (_parts.Styles.ByName(kind, name) is { } known)
        {
            return known.Id;
        }

        if (_parts.Part("styles") is not { } root)
        {
            return null;
        }

        var id = wanted;
        for (var number = 2; _parts.Styles.ById(id) is not null; number++)
        {
            id = $"{wanted}{number}";
        }

        var node = build(id);
        root.Add(node);
        return _parts.Styles.Add(node)?.Id;
    }

    private XElement TextStyle(string id)
    {
        // Word nimmt 10 Punkt. In einem Dokument mit kleiner Schrift wäre die Fußnote damit größer als der Text.
        var normal = _parts.Styles.Default(StyleKind.Paragraph);
        var body = _parts.Styles.Chain(normal).Select(style => style.Node.Element(W + "rPr")?.Element(W + "sz")).FirstOrDefault(size => size is not null)
            ?? _parts.Part("styles")?.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr")?.Element(W + "sz");
        var size = body.Int(W + "val", 20) is var points && points > 20 ? 20 : Math.Max(14, points - 4);
        return new XElement(
            W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", id),
            new XElement(W + "name", new XAttribute(W + "val", "footnote text")),
            normal is null ? null : new XElement(W + "basedOn", new XAttribute(W + "val", normal.Id)),
            new XElement(W + "uiPriority", new XAttribute(W + "val", 99)),
            new XElement(W + "semiHidden"),
            new XElement(W + "unhideWhenUsed"),
            new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto"))),
            new XElement(W + "rPr", new XElement(W + "sz", new XAttribute(W + "val", size)), new XElement(W + "szCs", new XAttribute(W + "val", size))));
    }

    private XElement ReferenceStyle(string id) => new(
        W + "style", new XAttribute(W + "type", "character"), new XAttribute(W + "styleId", id),
        new XElement(W + "name", new XAttribute(W + "val", "footnote reference")),
        _parts.Styles.Default(StyleKind.Character) is { } font ? new XElement(W + "basedOn", new XAttribute(W + "val", font.Id)) : null,
        new XElement(W + "uiPriority", new XAttribute(W + "val", 99)),
        new XElement(W + "semiHidden"),
        new XElement(W + "unhideWhenUsed"),
        new XElement(W + "rPr", new XElement(W + "vertAlign", new XAttribute(W + "val", "superscript"))));

    // Vorhandene Noten ändern

    /// <summary>Gibt einer vorhandenen Fuß- oder Endnote einen neuen Text. Wörter, die bleiben, behalten ihr Format.</summary>
    /// <param name="mark">Das Zeichen aus read_docx, etwa "2" oder "e3".</param>
    /// <param name="text">Der neue Text in einer Zeile.</param>
    /// <param name="place">Name des Arguments für Meldungen.</param>
    /// <returns>Ob sich etwas geändert hat.</returns>
    public bool Change(string mark, string text, string place)
    {
        if (Find(_parts, mark) is not var (part, note, kind))
        {
            var all = All(_parts);
            throw new DocumentException($"{place}: the document has no note '{mark}'. "
                + (all.Count == 0 ? "It has no footnotes or endnotes." : $"Its notes are {string.Join(", ", all.Take(60))}, as read_docx shows them: [^2] is '2', [^e3] is 'e3'."));
        }

        // Manche Modelle geben die ganze Zeile zurück.
        text = text.ReplaceLineEndings("\n").Trim();
        if (Definition().Match(text) is { Success: true } own && own.Groups[1].Value == mark && !text.Contains('\n', StringComparison.Ordinal))
        {
            text = own.Groups[2].Value.Trim();
        }

        if (text.Length == 0)
        {
            throw new DocumentException($"{place}: the text of note '{mark}' is empty. To remove a note, use replace_blocks and leave its [^{mark}] out of the block.");
        }

        if (text == Text(_parts, part, note))
        {
            return false;
        }

        if (note.Descendants(W + "tbl").Any())
        {
            throw new DocumentException($"{place}: note '{mark}' contains a table. Use `replace` to change words in it.");
        }

        var known = new ReadBack(_parts, [note], part);
        var rewriter = new ParagraphRewriter(editor, known.Keepsakes, part);
        var next = editor.Line(known.Prepare(text, 0), part);
        var paragraphs = note.Descendants(W + "p").Where(paragraph => !paragraph.Ancestors(W + "r").Any()).ToList();
        var number = note.Descendants(W + $"{kind}Ref").FirstOrDefault()?.Parent;
        if (paragraphs.TrueForAll(paragraph => rewriter.Read(paragraph, isNew: false).Tokens.Count == 0))
        {
            // Eine leere Note: Der Text gehört hinter die Nummer, nicht an den Anfang des Absatzes.
            var target = paragraphs.FirstOrDefault();
            if (target is null)
            {
                note.Add(target = new XElement(W + "p"));
            }

            var content = next.Elements().Where(node => node.Name != W + "pPr").ToList();
            content.ForEach(node => node.Remove());
            if (number?.Parent == target && number.NextNode is null)
            {
                content.Insert(0, Space());
            }

            target.Add(content);
            note.AncestorsAndSelf().Last().Declare("r", Ns.R);
            if (editor.Revisions is { } revisions)
            {
                MarkNew(revisions, content);
            }
        }
        else
        {
            new TableChanges(editor).Write(note, next, rewriter, isBody: false);
        }

        known.WarnAboutLosses(editor, place);
        KeepNumber(note, number);
        return true;
    }

    /// <summary>Ein Textabschnitt, der nur aus Leerraum besteht, wie er hinter der Nummer einer Note steht.</summary>
    private static bool IsSpace(XElement run) =>
        run.Name == W + "r" && run.Elements().Where(child => child.Name != W + "rPr").ToList() is { Count: > 0 } content
        && content.TrueForAll(child => child.Name == W + "tab" || ((child.Name == W + "t" || child.Name == W + "delText") && child.Value.Trim().Length == 0));

    /// <summary>
    /// Die Nummer steht am Anfang des ersten Absatzes. Fällt dieser weg oder kommt einer davor, zieht sie um, sonst hätte
    /// die Note keine Nummer mehr.
    /// </summary>
    private static void KeepNumber(XElement note, XElement? number)
    {
        var first = note.Descendants(W + "p").FirstOrDefault(paragraph => !paragraph.Ancestors(W + "r").Any());
        if (number is null || first is null || number.Parent == first)
        {
            return;
        }

        var space = number.NextNode is XElement next && IsSpace(next) ? next : null;
        foreach (var node in new[] { space, number })
        {
            var outer = node?.Parent;
            node?.Remove();
            if (outer is not null && outer.Name != W + "p" && !outer.HasElements)
            {
                outer.Remove();
            }
        }

        // Ein gelöschter Abstand hinter der Nummer zählt wieder als Text.
        space?.Elements(W + "delText").ToList().ForEach(text => text.Name = W + "t");
        var place = first.Element(W + "pPr");
        foreach (var node in new[] { space ?? Space(), number })
        {
            if (place is null)
            {
                first.AddFirst(node);
            }
            else
            {
                place.AddAfterSelf(node);
            }
        }
    }
}

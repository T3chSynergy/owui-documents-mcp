using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Word;

/// <summary>Ändert Zellen und Zeilen vorhandener Tabellen. Rahmen, Farben, Breiten und Schrift bleiben.</summary>
internal sealed partial class TableChanges(WordEditor editor)
{
    private static readonly XNamespace W = Ns.W;

    private readonly WordParts _parts = editor.Parts;

    // Eine neue Fassung der ganzen Tabelle

    /// <summary>Ob die neue Tabelle in die Zellen der alten passt.</summary>
    public bool CanRewrite(XElement old, XElement now, ParagraphRewriter rewriter) => Plan(old, now, rewriter) is not null;

    /// <summary>
    /// Ordnet jeder neuen Zeile die alte zu, die ihr am ähnlichsten ist, oder das Vorbild für eine zusätzliche. Verbundene
    /// Zellen müssen an denselben Stellen stehen, sonst gibt es keinen Plan.
    /// </summary>
    private static List<(XElement New, XElement? Old, XElement Model)>? Plan(XElement old, XElement now, ParagraphRewriter rewriter)
    {
        var (rows, wanted) = (Rows(old), now.Elements(W + "tr").ToList());
        if (rows.Count == 0 || wanted.Count == 0 || (long)rows.Count * wanted.Count > 1_000_000)
        {
            return null;
        }

        var (oldSlots, newSlots) = (rows.ConvertAll(Slots), wanted.ConvertAll(row => row.Elements(W + "tc").Select(cell => WordParts.PlainText(cell).Trim()).ToList()));
        // Die erste Zeile enthält die Überschriften und bleibt es.
        if (!Fits(oldSlots[0], newSlots[0]))
        {
            return null;
        }

        var (oldWords, newWords) = (rows.ConvertAll(row => rewriter.Words(row, isNew: false)), wanted.ConvertAll(row => rewriter.Words(row, isNew: true)));
        var pairs = Alignment.Find(rows.Count - 1, wanted.Count - 1, (i, j) => Fits(oldSlots[i + 1], newSlots[j + 1]) ? Alignment.Likeness(oldWords[i + 1], newWords[j + 1]) + 0.01 : -1)
            .ToDictionary(pair => pair.New + 1, pair => pair.Old + 1);
        pairs[0] = 0;
        var plan = new List<(XElement New, XElement? Old, XElement Model)>();
        var last = 0;
        for (var index = 0; index < wanted.Count; index++)
        {
            if (pairs.TryGetValue(index, out var known))
            {
                last = known;
                plan.Add((wanted[index], rows[known], rows[known]));
                continue;
            }

            // Eine zusätzliche Zeile sieht aus wie die nächstgelegene mit denselben Zellen, möglichst nicht wie die Überschriften.
            var model = Enumerable.Range(0, rows.Count).Where(row => Fits(oldSlots[row], newSlots[index]) && !oldSlots[row].Contains("^"))
                .OrderBy(row => row == 0 ? int.MaxValue : Math.Abs(row - last)).Cast<int?>().FirstOrDefault();
            if (model is null)
            {
                return null;
            }

            plan.Add((wanted[index], null, rows[model.Value]));
        }

        return plan;
    }

    /// <summary>Die Spalten einer Zeile: leer für Text, sonst das Zeichen, mit dem read_docx eine verbundene Zelle zeigt.</summary>
    private static List<string> Slots(XElement row) =>
        [.. Cells(row).SelectMany(cell => Enumerable.Repeat("<", cell.Span - 1).Prepend(cell.IsCovered ? "^" : WordParts.PlainText(cell.Node).Trim() is "<" or "^" ? "?" : ""))];

    private static bool Fits(List<string> old, List<string> now) =>
        old.Index().All(slot => slot.Item == "?" || (now.ElementAtOrDefault(slot.Index) is var text && (slot.Item.Length > 0 ? text == slot.Item : text is not ("<" or "^"))))
        && now.Skip(old.Count).All(text => text.Length == 0);

    /// <summary>Bringt eine Tabelle auf eine neue Fassung mit denselben Spalten.</summary>
    public void Rewrite(XElement old, XElement now, ParagraphRewriter rewriter)
    {
        MarkdownRenderer.DropOwnChoices(now);
        var plan = Plan(old, now, rewriter)!;
        var rows = Rows(old);
        var last = rows[0];
        foreach (var (wanted, known, model) in plan)
        {
            var texts = wanted.Elements(W + "tc").Select(cell => cell.Element(W + "p")!).ToList();
            var slot = 0;
            var open = new List<(Cell Cell, XElement Text)>();
            foreach (var cell in Cells(model))
            {
                if (!cell.IsCovered)
                {
                    open.Add((cell, texts.ElementAtOrDefault(slot) ?? new XElement(W + "p")));
                }

                slot += cell.Span;
            }

            if (known is null)
            {
                last = AddRow(last, isBefore: false, model, open.ConvertAll(entry => entry.Text), rewriter, keepsLook: false);
            }
            else
            {
                last = known;
                open.ForEach(entry => Write(entry.Cell.Node, entry.Text, rewriter));
            }
        }

        rows.Except(plan.Select(entry => entry.Old)).ToList().ForEach(row => DeleteRow(row!));
    }

    public static bool HasMergedCells(XElement block) =>
        block.Name == W + "tbl" && Rows(block).Exists(row => Cells(row).Exists(cell => cell.Span > 1 || cell.IsCovered));

    /// <summary>Verbindet in einer neuen Tabelle die Zellen, die mit &lt; oder ^ auf ihren Nachbarn verweisen.</summary>
    public static void Merge(XElement table)
    {
        XElement? above = null;
        foreach (var row in Rows(table))
        {
            foreach (var node in row.Elements(W + "tc").Skip(1).Reverse().Where(node => WordParts.PlainText(node).Trim() == "<").ToList())
            {
                var (own, left) = (node.Element(W + "tcPr")!, node.ElementsBeforeSelf(W + "tc").Last().Element(W + "tcPr")!);
                var span = left.Ensure(W + "gridSpan", CellOrder);
                span.Set(W + "val", span.Int(W + "val", 1) + (own.Element(W + "gridSpan")?.Int(W + "val", 1) ?? 1));
                left.Element(W + "tcW")!.Set(W + "w", left.Element(W + "tcW").Int(W + "w") + own.Element(W + "tcW").Int(W + "w"));
                node.Remove();
            }

            foreach (var cell in Cells(row).Where(cell => above is not null && WordParts.PlainText(cell.Node).Trim() == "^"))
            {
                if (Cells(above!).Find(other => other.Column == cell.Column && other.Span == cell.Span) is not { } upper)
                {
                    continue;
                }

                if (upper.Node.Element(W + "tcPr")!.Element(W + "vMerge") is null)
                {
                    upper.Node.Element(W + "tcPr")!.Ensure(W + "vMerge", CellOrder).Set(W + "val", "restart");
                }

                cell.Node.Element(W + "tcPr")!.Ensure(W + "vMerge", CellOrder).Set(W + "val", "continue");
                cell.Node.Descendants(W + "r").Remove();
            }

            above = row;
        }
    }

    private static readonly string[] CellOrder = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"];

    // Einzelne Änderungen

    /// <summary>Ändert Zellen und Zeilen, deren Nummern für die Tabelle gelten, wie das Modell sie gelesen hat.</summary>
    public void Change(XElement table, TableChangeInput change, string place)
    {
        var rows = Rows(table);
        var deleted = string.IsNullOrWhiteSpace(change.DeleteRows) ? [] : Selection.Parse(change.DeleteRows, rows.Count, $"{place}.delete_rows", "rows");
        if (deleted.Count == rows.Count && change.AddRows is not { Count: > 0 })
        {
            throw new DocumentException($"{place}.delete_rows takes all rows. Use delete_blocks to remove the table.");
        }

        foreach (var (address, text) in change.Cells ?? [])
        {
            var cell = Find(rows, address, place);
            if (!string.IsNullOrWhiteSpace(text) && deleted.Find(number => cell.Ancestors().Contains(rows[number - 1])) is var gone and > 0)
            {
                throw Selection.Deleted($"{place}.cells: '{address}'", $"row {gone}");
            }

            var known = new ReadBack(_parts, [cell]);
            editor.Removal.Remember([cell]);
            var prepared = known.Prepare(text, 0);
            foreach (var (mark, note) in known.Notes)
            {
                editor.Notes.Change(mark, note, $"{place}.cells.{address}, [^{mark}]");
            }

            Write(cell, editor.Line(prepared), new ParagraphRewriter(editor, known.Keepsakes));
            known.WarnAboutLosses(editor, $"{place}.cells.{address}");
        }

        if (change.AddRows is { Count: > 0 } added)
        {
            var after = change.AfterRow ?? rows.Count;
            if (after < 0 || after > rows.Count)
            {
                throw new DocumentException($"{place}.after_row must be between 0 and {rows.Count}.");
            }

            // Eine Zeile nach den Überschriften soll aussehen wie die Zeilen darunter.
            var model = after <= 1 && rows.Count > 1 ? rows[1] : rows[Math.Max(after, 1) - 1];
            var last = rows[Math.Max(after, 1) - 1];
            var isFirst = after == 0;
            foreach (var (index, values) in added.Index())
            {
                var count = Cells(model).Count(cell => !cell.IsCovered);
                if (values.Count > count)
                {
                    throw new DocumentException($"{place}.add_rows[{index}] has {values.Count} values, but the table has {count} columns.");
                }

                last = AddRow(last, isFirst, model, [.. values.Select(value => editor.Line(Placeholders.AsText(value)))], new ParagraphRewriter(editor, []), keepsLook: rows.Count > 1);
                isFirst = false;
            }
        }

        deleted.ForEach(number => DeleteRow(rows[number - 1]));
    }

    private sealed record Cell(XElement Node, int Column, int Span, bool IsCovered);

    private static List<XElement> Rows(XElement table) => [.. WordParts.Unwrapped(table, "tr")];

    private static List<Cell> Cells(XElement row)
    {
        var cells = new List<Cell>();
        var column = row.Element(W + "trPr")?.Element(W + "gridBefore").Int(W + "val") ?? 0;
        foreach (var node in WordParts.Unwrapped(row, "tc"))
        {
            var properties = node.Element(W + "tcPr");
            var span = Math.Clamp(properties?.Element(W + "gridSpan").Int(W + "val", 1) ?? 1, 1, 64);
            cells.Add(new Cell(node, column, span, properties?.Element(W + "vMerge") is { } merge && merge.Get(W + "val") != "restart"));
            column += span;
        }

        return cells;
    }

    private static XElement Find(List<XElement> rows, string address, string place)
    {
        var match = Address().Match(address.Trim());
        var number = match.Success ? int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture) : 0;
        if (number < 1 || number > rows.Count)
        {
            throw new DocumentException($"{place}.cells: '{address}' is not a cell of this table. Use column letter and row number such as B3. The table has {rows.Count} rows, the first one is row 1.");
        }

        var cells = Cells(rows[number - 1]);
        // read_docx zeigt die Spalten ohne eine Lücke am Anfang der Zeile.
        var column = match.Groups[1].Value.ToUpperInvariant().Aggregate(0, (sum, letter) => (sum * 26) + letter - 'A' + 1) - 1 + cells[0].Column;
        var cell = cells.Find(cell => column >= cell.Column && column < cell.Column + cell.Span)
            ?? throw new DocumentException($"{place}.cells: '{address}' does not exist. Row {number} has {cells.Sum(cell => cell.Span)} columns.");
        return cell.IsCovered ? throw new DocumentException($"{place}.cells: '{address}' is part of a merged cell. Use its topmost cell.")
            : cell.Node.Elements(W + "tbl").Any() ? throw new DocumentException($"{place}.cells: '{address}' contains a nested table. Use `replace` to change words in it.")
            : cell.Node;
    }

    /// <summary>Schreibt neuen Text in eine Zelle oder eine Fußnote. Mehrere Absätze darin entsprechen den Zeilen des neuen Textes.</summary>
    /// <param name="cell">Die Zelle oder Note.</param>
    /// <param name="next">Der neue Text als ein Absatz mit Zeilenumbrüchen.</param>
    /// <param name="rewriter">Vergleicht alt und neu Wort für Wort.</param>
    /// <param name="isBody">Ob die Zelle im Textkörper steht. Nur dort räumt <see cref="Removal"/> hinter gelöschten Absätzen auf.</param>
    public void Write(XElement cell, XElement next, ParagraphRewriter rewriter, bool isBody = true)
    {
        var all = cell.Descendants(W + "p").Where(paragraph => !paragraph.Ancestors(W + "r").Any()).ToList();
        if (all.Count == 0)
        {
            cell.Add(new XElement(W + "p"));
            all = [cell.Elements(W + "p").Last()];
        }

        if (cell.Descendants(W + "tbl").Any())
        {
            KeepNested(cell, next, rewriter);
            return;
        }

        var old = all.Where(paragraph => rewriter.Read(paragraph, isNew: false).Tokens.Count > 0).ToList();
        if (old.Count < 2)
        {
            rewriter.Rewrite(old.FirstOrDefault() ?? all[0], next);
            return;
        }

        // read_docx zeigt Absätze und Zeilenumbrüche in einer Zelle gleich. Also werden Zeilen verglichen.
        var known = old.SelectMany((paragraph, index) => rewriter.Lines(paragraph).Select(words => (Owner: index, Words: words))).ToList();
        var lines = Lines(next);
        var newWords = lines.ConvertAll(line => rewriter.Words(line, isNew: true));
        var owners = Alignment.Find(known.Count, lines.Count, (i, j) => Alignment.Likeness(known[i].Words, newWords[j]) + 0.01)
            .ToDictionary(pair => pair.New, pair => known[pair.Old].Owner);
        var texts = new List<(int? Owner, XElement Text)>();
        for (var index = 0; index < lines.Count; index++)
        {
            var open = texts.Count > 0 ? texts[^1].Owner : null;
            int? owner = owners.TryGetValue(index, out var found) ? found : open is not null && owners.Any(entry => entry.Key > index && entry.Value == open) ? open : null;
            if (owner is null && !lines[index].Descendants(W + "r").Any())
            {
                continue; // Umbrüche am Rand eines Absatzes, die dort schon stehen.
            }

            if (owner is not null && owner == open)
            {
                texts[^1].Text.Add(new XElement(W + "r", new XElement(W + "br")), lines[index].Elements());
            }
            else
            {
                texts.Add((owner, lines[index]));
            }
        }

        XElement? last = null;
        foreach (var (owner, text) in texts)
        {
            var paragraph = owner is null ? Emptied(last ?? old[0]) : old[owner.Value];
            if (owner is null)
            {
                if (last is null)
                {
                    old[0].AddBeforeSelf(paragraph);
                }
                else
                {
                    last.AddAfterSelf(paragraph);
                }

                editor.Revisions?.MarkAsNew([paragraph], null);
            }

            rewriter.Rewrite(paragraph, text);
            last = paragraph;
        }

        foreach (var paragraph in old.Where((_, index) => !texts.Exists(entry => entry.Owner == index)))
        {
            if (isBody)
            {
                editor.Removal.Delete([paragraph]);
            }
            else if (editor.Revisions is { } revisions)
            {
                revisions.DeleteBlock(paragraph);
            }
            else
            {
                paragraph.Remove();
            }

            if (paragraph.Parent == cell && !paragraph.ElementsAfterSelf().Any())
            {
                editor.Revisions?.KeepEnd(paragraph); // Eine Zelle endet immer mit einem Absatz.
            }
        }
    }

    /// <summary>Eine Zelle mit einer weiteren Tabelle bleibt, wie sie ist, wenn der neue Text sie so wiedergibt.</summary>
    private static void KeepNested(XElement cell, XElement next, ParagraphRewriter rewriter)
    {
        static bool IsWord(Token token) => !string.IsNullOrWhiteSpace(token.Text);

        var old = cell.Descendants(W + "p").Where(paragraph => paragraph.Ancestors(W + "tc").First() == cell && !paragraph.Ancestors(W + "r").Any())
            .SelectMany(paragraph => rewriter.Read(paragraph, isNew: false).Tokens).Select(entry => entry.Token).Where(IsWord);
        var now = rewriter.Read(next, isNew: true).Tokens.Select(entry => entry.Token).Where(IsWord).ToList();
        var tables = now.RemoveAll(token => token.IsFixed && token.Text.StartsWith("(nested table: ", StringComparison.Ordinal));
        if (tables != cell.Descendants(W + "tbl").Count(table => table.Ancestors(W + "tc").First() == cell) || !old.SequenceEqual(now))
        {
            throw new DocumentException("replace_blocks: a cell with a nested table can only stay as read_docx shows it, including \"(nested table: …)\". Use `replace` to change words in it.");
        }
    }

    private static List<XElement> Lines(XElement paragraph)
    {
        var lines = new List<XElement> { new(W + "p") };
        foreach (var node in paragraph.Elements().Where(node => node.Name != W + "pPr").ToList())
        {
            if (node.Name == W + "r" && node.Elements().All(child => child.Name == W + "br" || child.Name == W + "rPr"))
            {
                lines.Add(new XElement(W + "p"));
            }
            else
            {
                lines[^1].Add(node);
            }
        }

        return lines;
    }

    /// <summary>Ein leerer Absatz, der aussieht wie dieser. Die Absatzmarke merkt sich seine Schrift.</summary>
    private static XElement Emptied(XElement paragraph)
    {
        var properties = new XElement(paragraph.Element(W + "pPr") ?? new XElement(W + "pPr"));
        properties.Elements().Where(node => node.Name.LocalName is "rPr" or "sectPr" or "pPrChange").Remove();
        var run = ParagraphText.OwnRuns(paragraph).FirstOrDefault(run => run.Elements(W + "t").Any());
        var font = new XElement(run?.Element(W + "rPr") ?? paragraph.Element(W + "pPr")?.Element(W + "rPr") ?? new XElement(W + "rPr"));
        font.Elements().Where(node => node.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo" or "rPrChange").Remove();
        if (font.HasElements)
        {
            properties.Place(font, WordEditor.ParagraphOrder);
        }

        return new XElement(W + "p", properties.HasElements ? properties : null);
    }

    // Zeilen

    /// <summary>Fügt eine Zeile ein, die aussieht wie das Vorbild.</summary>
    private XElement AddRow(XElement place, bool isBefore, XElement model, List<XElement> texts, ParagraphRewriter rewriter, bool keepsLook)
    {
        var source = new XElement(model);
        source.Element(W + "trPr")?.Elements().Where(node => node.Name.LocalName is "tblHeader" or "ins" or "del").Remove();
        var row = editor.Copy(source)[0];
        var looks = new Dictionary<XElement, XElement>();
        foreach (var cell in WordParts.Unwrapped(row, "tc"))
        {
            // Nur wenn die Zeile mitten in einer verbundenen Zelle entsteht, gehört auch die neue Zelle dazu.
            var merge = cell.Element(W + "tcPr")?.Element(W + "vMerge");
            if (merge is not null && (isBefore || !ContinuesBelow(place, cell)))
            {
                merge.Remove();
            }

            var paragraph = cell.Descendants(W + "p").FirstOrDefault(paragraph => !paragraph.Ancestors(W + "r").Any());
            if (keepsLook && paragraph is not null)
            {
                looks[cell] = paragraph;
            }

            var empty = paragraph is null ? new XElement(W + "p") : Emptied(paragraph);
            cell.Elements().Where(node => node.Name != W + "tcPr").Remove();
            cell.Add(empty);
        }

        // Ein Steuerelement um das Vorbild, etwa für wiederholte Zeilen, umschließt auch die neue Zeile.
        if (isBefore)
        {
            place.AddBeforeSelf(row);
        }
        else
        {
            place.AddAfterSelf(row);
        }

        editor.Revisions?.MarkAsNew([row], null);
        foreach (var (cell, text) in Cells(row).Where(cell => !cell.IsCovered).Zip(texts))
        {
            if (looks.TryGetValue(cell.Node, out var look))
            {
                rewriter.TakeLook(look, text);
            }

            rewriter.Rewrite(cell.Node.Element(W + "p")!, text);
        }

        return row;
    }

    private static bool ContinuesBelow(XElement place, XElement cell)
    {
        var next = place.ElementsAfterSelf(W + "tr").FirstOrDefault();
        var column = Cells(cell.Parent!).Find(other => other.Node == cell)?.Column;
        return next is not null && Cells(next).Exists(other => other.Column == column && other.IsCovered);
    }

    private void DeleteRow(XElement row)
    {
        if (editor.Revisions is null && row.ElementsAfterSelf(W + "tr").FirstOrDefault() is { } next)
        {
            // Beginnt hier eine verbundene Zelle, beginnt sie jetzt eine Zeile tiefer.
            foreach (var cell in Cells(row).Where(cell => cell.Node.Element(W + "tcPr")?.Element(W + "vMerge")?.Get(W + "val") == "restart"))
            {
                Cells(next).Find(other => other.Column == cell.Column && other.IsCovered)?.Node.Element(W + "tcPr")!.Element(W + "vMerge")!.Set(W + "val", "restart");
            }
        }

        editor.Removal.Delete([row]);
    }

    [GeneratedRegex("^([A-Za-z]{1,2})([0-9]{1,5})$")]
    private static partial Regex Address();
}

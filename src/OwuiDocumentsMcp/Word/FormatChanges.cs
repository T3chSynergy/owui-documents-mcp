using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Word;

/// <summary>Ändert das Aussehen von vorhandenem Text: Formatvorlage, Ausrichtung, Schrift und Farbe.</summary>
internal sealed partial class FormatChanges(WordEditor editor, IReadOnlyDictionary<XElement, XElement> successors)
{
    private static readonly XNamespace W = Ns.W;

    private static readonly Dictionary<string, string> Colors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["black"] = "000000",
        ["white"] = "FFFFFF",
        ["red"] = "FF0000",
        ["darkred"] = "C00000",
        ["orange"] = "ED7D31",
        ["yellow"] = "FFC000",
        ["green"] = "00B050",
        ["darkgreen"] = "385723",
        ["blue"] = "0070C0",
        ["darkblue"] = "002060",
        ["purple"] = "7030A0",
        ["gray"] = "7F7F7F",
        ["grey"] = "7F7F7F",
        ["auto"] = "auto",
        ["automatic"] = "auto",
    };

    /// <summary>Wortlaut, der formatiert werden sollte und nicht vorkommt.</summary>
    public List<string> NotFound { get; } = [];

    public void Apply(FormatInput input, string place)
    {
        if (string.IsNullOrWhiteSpace(input.Blocks) && string.IsNullOrWhiteSpace(input.Text))
        {
            throw new DocumentException($"{place} needs a place: `blocks`, `text` or both.");
        }

        var changes = Changes(input, place).ToList();
        var style = string.IsNullOrWhiteSpace(input.Style) ? null : Find(input.Style.Trim(), place);
        if (changes.Count == 0 && style is null && input.Align is null)
        {
            throw new DocumentException($"{place} changes nothing. Give for example `style`, `bold`, `color` or `align`.");
        }

        var blocks = string.IsNullOrWhiteSpace(input.Blocks) ? null : Blocks(input.Blocks, place);
        if (style is { Kind: StyleKind.Table })
        {
            Restyle(blocks ?? [], style, place);
            style = null;
        }

        var paragraphs = (blocks ?? editor.Parts.TextRoots().Select(entry => entry.Root)).SelectMany(node => node.DescendantsAndSelf(W + "p"))
            .Where(paragraph => blocks is null || !paragraph.Ancestors(W + "txbxContent").Any()).ToList();
        if (style is { Kind: StyleKind.Character })
        {
            changes.Insert(0, new XElement(W + "rStyle", Value(style.Id)));
            style = null;
        }

        var found = false;
        foreach (var paragraph in paragraphs)
        {
            var runs = string.IsNullOrWhiteSpace(input.Text) ? null : Matches(paragraph, input.Text);
            if (runs is { Count: 0 })
            {
                continue;
            }

            found = true;
            Relayout(paragraph, style, input.Align);
            if (changes.Count == 0)
            {
                continue;
            }

            (runs ?? OwnRuns(paragraph)).ForEach(run => Change(run, changes));
            if (runs is null)
            {
                Change(Properties(paragraph), changes); // Aufzählungszeichen richten sich nach der Absatzmarke.
            }
        }

        if (!found)
        {
            NotFound.Add(input.Text!);
        }
    }

    private List<XElement> Blocks(string blocks, string place) =>
        Selection.Parse(blocks, editor.Blocks.Count, $"{place}.blocks", "blocks").ConvertAll(number =>
        {
            var node = editor.Blocks[number - 1].Node;
            node = successors.GetValueOrDefault(node) ?? node;
            return node.Parent is not null ? node : throw new DocumentException($"{place}: block {number} does not exist any more after the other changes of this call.");
        });

    private static List<XElement> OwnRuns(XElement paragraph) =>
    [
        .. paragraph.Descendants(W + "r").Where(run => !run.Elements(W + "commentReference").Any()
            && !run.Ancestors().TakeWhile(outer => outer != paragraph).Any(outer => outer.Name.LocalName is "r" or "del" or "moveFrom")),
    ];

    /// <summary>Alle Stellen mit diesem Wortlaut, jede als eigener Textabschnitt.</summary>
    private List<XElement> Matches(XElement paragraph, string text)
    {
        var runs = new List<XElement>();
        var count = Comments.Search(paragraph, text).Count;
        // Von hinten nach vorn, damit die Positionen der früheren Stellen gültig bleiben.
        for (var index = count - 1; index >= 0; index--)
        {
            var match = Comments.Search(paragraph, text)[index];
            runs.AddRange(Comments.Pieces(paragraph, match).Select(piece => Runs.Isolate(editor.Parts, piece.Node, piece.Start, piece.End)));
        }

        return runs;
    }

    private WordStyle Find(string name, string place)
    {
        var styles = editor.Parts.Styles;
        return new[] { StyleKind.Paragraph, StyleKind.Character, StyleKind.Table }.Select(kind => styles.ByName(kind, name)).FirstOrDefault(style => style is not null)
            ?? throw new DocumentException($"{place}.style: the document has no style '{name}'. It has: "
                + string.Join(", ", styles.All.Where(style => style.Kind != StyleKind.Other && !style.IsHidden).Select(style => style.Name).Take(80)));
    }

    private static XAttribute Value(object value) => new(W + "val", value);

    /// <summary>Die gewünschten Zeichenformate als Elemente von w:rPr.</summary>
    private static IEnumerable<XElement> Changes(FormatInput input, string place)
    {
        foreach (var (isOn, names) in new (bool?, string[])[] { (input.Bold, ["b", "bCs"]), (input.Italic, ["i", "iCs"]), (input.Strikethrough, ["strike"]) })
        {
            if (isOn is { } on)
            {
                foreach (var name in names)
                {
                    yield return new XElement(W + name, on ? null : Value(0));
                }
            }
        }

        if (input.Underline is { } underline)
        {
            yield return new XElement(W + "u", Value(underline ? "single" : "none"));
        }

        if (!string.IsNullOrWhiteSpace(input.Color))
        {
            var color = Colors.GetValueOrDefault(input.Color.Trim()) ?? input.Color.Trim().TrimStart('#').ToUpperInvariant();
            yield return color == "auto" || Hex().IsMatch(color)
                ? new XElement(W + "color", Value(color))
                : throw new DocumentException($"{place}.color: '{input.Color}' is not a color. Use hex such as 'C00000' or one of: {string.Join(", ", Colors.Keys)}");
        }

        if (input.Highlight is { } highlight)
        {
            yield return new XElement(W + "highlight", Value(highlight));
        }

        if (!string.IsNullOrWhiteSpace(input.Font))
        {
            yield return new XElement(W + "rFonts", new[] { "ascii", "hAnsi", "cs" }.Select(name => new XAttribute(W + name, input.Font.Trim())));
        }

        if (input.FontSize is { } size)
        {
            if (size is < 1 or > 400)
            {
                throw new DocumentException($"{place}.font_size must be between 1 and 400 points.");
            }

            var half = ((int)Math.Round(size * 2)).ToString(CultureInfo.InvariantCulture);
            yield return new XElement(W + "sz", Value(half));
            yield return new XElement(W + "szCs", Value(half));
        }
    }

    /// <summary>Ändert Zeichenformate eines Textabschnitts oder einer Absatzmarke.</summary>
    private void Change(XElement owner, List<XElement> changes)
    {
        var properties = owner.Element(W + "rPr");
        if (properties is null)
        {
            properties = new XElement(W + "rPr");
            if (owner.Name == W + "pPr")
            {
                owner.Place(properties, WordEditor.ParagraphOrder);
            }
            else
            {
                owner.AddFirst(properties);
            }
        }

        editor.Revisions?.KeepFormat(properties);
        foreach (var change in changes)
        {
            properties.Elements(change.Name).Remove();
            properties.Place(new XElement(change), MarkdownRenderer.RunOrder);
        }
    }

    private static XElement Properties(XElement paragraph)
    {
        if (paragraph.Element(W + "pPr") is not { } properties)
        {
            paragraph.AddFirst(properties = new XElement(W + "pPr"));
        }

        return properties;
    }

    private void Relayout(XElement paragraph, WordStyle? style, string? align)
    {
        if (style is null && align is null)
        {
            return;
        }

        var properties = Properties(paragraph);
        editor.Revisions?.KeepFormat(properties);
        if (style is not null)
        {
            // Was vorher von Hand eingestellt war, würde die Formatvorlage sonst überdecken.
            properties.Elements().Where(node => node.Name.LocalName is not ("rPr" or "sectPr" or "framePr" or "bidi" or "pPrChange")).Remove();
            if (!style.IsDefault)
            {
                properties.AddFirst(new XElement(W + "pStyle", Value(style.Id)));
            }

            ClearCommonFormat(paragraph);
        }

        if (align is not null)
        {
            properties.Elements(W + "jc").Remove();
            properties.Place(new XElement(W + "jc", Value(align == "justify" ? "both" : align)), WordEditor.ParagraphOrder);
        }
    }

    /// <summary>Formate, die für den ganzen Absatz gleich sind, gehörten zum alten Aussehen. Einzelne fette Wörter bleiben.</summary>
    private void ClearCommonFormat(XElement paragraph)
    {
        var runs = OwnRuns(paragraph).Where(run => run.Elements(W + "t").Any()).ToList();
        string[] names = ["rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "color", "spacing", "sz", "szCs", "u"];
        var common = names.Where(name => runs.Count > 0 && runs[0].Element(W + "rPr")?.Element(W + name) is { } first
            && runs.TrueForAll(run => XNode.DeepEquals(run.Element(W + "rPr")?.Element(W + name), first))).ToList();
        foreach (var run in common.Count == 0 ? [] : runs)
        {
            var properties = run.Element(W + "rPr")!;
            editor.Revisions?.KeepFormat(properties);
            common.ForEach(name => properties.Elements(W + name).Remove());
        }
    }

    private void Restyle(List<XElement> blocks, WordStyle style, string place)
    {
        var tables = blocks.Where(block => block.Name == W + "tbl").ToList();
        if (tables.Count == 0)
        {
            throw new DocumentException($"{place}.style: '{style.Name}' is a table style. Give the number of a table in `blocks`.");
        }

        foreach (var table in tables)
        {
            if (table.Element(W + "tblPr") is not { } properties)
            {
                table.AddFirst(properties = new XElement(W + "tblPr"));
            }

            editor.Revisions?.KeepFormat(properties);
            properties.Elements(W + "tblStyle").Remove();
            properties.AddFirst(new XElement(W + "tblStyle", Value(style.Id)));
        }
    }

    [GeneratedRegex("^[0-9A-F]{6}$")]
    private static partial Regex Hex();
}

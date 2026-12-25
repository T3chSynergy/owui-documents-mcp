using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

internal enum StyleKind
{
    Paragraph,
    Character,
    Table,
    Other,
}

/// <summary>Eine Formatvorlage. Der Name ist so geschrieben, wie Word ihn (englisch) anzeigt.</summary>
internal sealed record WordStyle(string Id, string Name, StyleKind Kind, string? BasedOn, XElement Node)
{
    public bool IsDefault => Node.Flag(Ns.W + "default");

    public bool IsCustom => Node.Flag(Ns.W + "customStyle");

    public bool IsHidden => Node.Element(Ns.W + "semiHidden") is { } node && node.Flag(Ns.W + "val", fallback: true);

    public bool IsLinked => Node.Element(Ns.W + "link") is not null;
}

/// <summary>Die Formatvorlagen eines Word-Dokuments aus styles.xml.</summary>
internal sealed partial class WordStyles
{
    private static readonly Dictionary<string, string> ShownNames =
        new() { ["caption"] = "Caption", ["header"] = "Header", ["footer"] = "Footer" };

    private readonly Dictionary<string, WordStyle> _byId = [];

    public WordStyles(XElement? root)
    {
        foreach (var node in root?.Elements(Ns.W + "style") ?? [])
        {
            Add(node);
        }
    }

    /// <summary>Nimmt eine Formatvorlage auf, die in styles.xml steht oder gerade dort angelegt wurde.</summary>
    public WordStyle? Add(XElement node)
    {
        if (node.Get(Ns.W + "styleId") is not { } id)
        {
            return null;
        }

        var kind = node.Get(Ns.W + "type") switch
        {
            "paragraph" or null => StyleKind.Paragraph,
            "character" => StyleKind.Character,
            "table" => StyleKind.Table,
            _ => StyleKind.Other,
        };
        var name = node.Element(Ns.W + "name")?.Get(Ns.W + "val") ?? id;
        name = ShownNames.GetValueOrDefault(name) ?? HeadingName().Replace(name, "Heading $1");
        _byId.TryAdd(id, new WordStyle(id, name, kind, node.Element(Ns.W + "basedOn")?.Get(Ns.W + "val"), node));
        return _byId[id];
    }

    public IReadOnlyCollection<WordStyle> All => _byId.Values;

    public WordStyle? Default(StyleKind kind) => All.FirstOrDefault(style => style.Kind == kind && style.IsDefault);

    public WordStyle? ById(string? id) => id is null ? null : _byId.GetValueOrDefault(id);

    public WordStyle? ByName(StyleKind kind, string name) =>
        All.FirstOrDefault(style => style.Kind == kind && style.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    public WordStyle? OfParagraph(XElement paragraph) =>
        ById(paragraph.Element(Ns.W + "pPr")?.Element(Ns.W + "pStyle")?.Get(Ns.W + "val")) ?? Default(StyleKind.Paragraph);

    /// <summary>Die Vorlage und alle, auf denen sie aufbaut.</summary>
    public IEnumerable<WordStyle> Chain(WordStyle? style)
    {
        var seen = new HashSet<string>();
        while (style is not null && seen.Add(style.Id))
        {
            yield return style;
            style = ById(style.BasedOn);
        }
    }

    /// <summary>Ebene einer Überschrift, auch bei eigenen Vorlagen, die auf Überschriften aufbauen.</summary>
    public int? HeadingLevel(XElement paragraph)
    {
        foreach (var style in Chain(OfParagraph(paragraph)))
        {
            if (HeadingName().Match(style.Name) is { Success: true } match)
            {
                return match.Groups[1].Value[0] - '0';
            }

            if (style.Node.Element(Ns.W + "pPr")?.Element(Ns.W + "outlineLvl").Int(Ns.W + "val", 9) is { } level and >= 0 and < 9)
            {
                return level + 1;
            }
        }

        return null;
    }

    [GeneratedRegex("^heading ([1-9])$", RegexOptions.IgnoreCase)]
    private static partial Regex HeadingName();
}

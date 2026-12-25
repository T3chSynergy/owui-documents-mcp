using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Ein Absatz oder eine Tabelle des Textkörpers mit der Nummer, unter der das Modell sie kennt.</summary>
internal sealed record WordBlock(int Number, XElement Node, string? Control)
{
    public bool IsTable => Node.Name == Ns.W + "tbl";
}

/// <summary>Die Teile eines Word-Dokuments, die Lesen und Schreiben gemeinsam brauchen.</summary>
internal sealed class WordParts
{
    public WordParts(Package package)
    {
        Package = package;
        Main = package.MainPart()!;
        Body = package.Tree(Main).Element(Ns.W + "body") ?? throw new DocumentException("The Word document has no content.");
        Styles = new WordStyles(Part("styles"));
        NoteMarks = new NoteMarks(Body);
    }

    public Package Package { get; }

    public string Main { get; }

    public XElement Body { get; }

    public WordStyles Styles { get; }

    /// <summary>Die Zeichen der Fuß- und Endnoten, wie die geladene Datei sie hat.</summary>
    public NoteMarks NoteMarks { get; }

    private int? _marks;
    private XElement? _numbering;

    /// <summary>Eine freie Nummer für Markierungen im Text wie Einfügungen und Löschungen.</summary>
    public int NextMarkId()
    {
        // Manche Programme vergeben zufällige, sehr große Nummern. Dahinter wäre kein Platz mehr.
        _marks ??= TextRoots().Concat(NoteRoots()).SelectMany(entry => entry.Root.Descendants()).Select(node => node.Int(Ns.W + "id")).Where(id => id < 1_000_000_000).Append(0).Max();
        _marks++;
        return _marks.Value;
    }

    public XElement? Part(string kind) => Package.Related(Main, kind).FirstOrDefault() is { } part ? Package.Tree(part) : null;

    /// <summary>Absätze und Tabellen des Textkörpers, auch die in Steuerelementen, fortlaufend nummeriert ab 1.</summary>
    public List<WordBlock> Blocks()
    {
        var blocks = new List<WordBlock>();
        AddBlocks(Body, null);
        return blocks;

        void AddBlocks(XElement parent, string? control)
        {
            foreach (var child in parent.Elements())
            {
                if (child.Name == Ns.W + "p" || child.Name == Ns.W + "tbl")
                {
                    blocks.Add(new WordBlock(blocks.Count + 1, child, control));
                }
                else if (child.Name == Ns.W + "sdt")
                {
                    if (child.Element(Ns.W + "sdtContent") is { } content)
                    {
                        AddBlocks(content, ControlName(child) ?? control);
                    }
                }
                else if (child.Name == Ns.W + "ins" || child.Name == Ns.W + "customXml" || child.Name == Ns.W + "smartTag")
                {
                    AddBlocks(child, control);
                }
            }
        }
    }

    /// <summary>Textkörper, Kopf- und Fußzeilen: die Teile, in denen Platzhalter gefüllt werden.</summary>
    public IEnumerable<(string Part, XElement Root)> TextRoots() =>
        Package.Related(Main, "header").Concat(Package.Related(Main, "footer")).Distinct()
            .Select(part => (part, Package.Tree(part))).Prepend((Main, Body));

    /// <summary>Die Teile mit den Fuß- und den Endnoten.</summary>
    public IEnumerable<(string Part, XElement Root)> NoteRoots() =>
        new[] { "footnotes", "endnotes" }.SelectMany(kind => Package.Related(Main, kind).Take(1)).Select(part => (part, Package.Tree(part)));

    /// <summary>Textknoten dieses Absatzes, ohne die von verankerten Textfeldern und ohne verschobenen Text am alten Ort.</summary>
    public static List<XElement> OwnTextNodes(XElement paragraph) =>
        [.. paragraph.Descendants(Ns.W + "t")
            .Where(node => node.Ancestors().TakeWhile(outer => outer != paragraph).All(outer => outer.Name != Ns.W + "p" && outer.Name != Ns.W + "moveFrom"))];

    /// <summary>Ebene (ab 0) und Art der Liste, zu der ein Absatz gehört.</summary>
    public (bool IsOrdered, int Level)? ListOf(XElement paragraph)
    {
        var properties = Styles.Chain(Styles.OfParagraph(paragraph)).Select(style => style.Node).Prepend(paragraph)
            .Select(node => node.Element(Ns.W + "pPr")?.Element(Ns.W + "numPr")).FirstOrDefault(node => node is not null);
        if (properties?.Element(Ns.W + "numId")?.Get(Ns.W + "val") is not { } number || number == "0")
        {
            return null;
        }

        var level = properties.Element(Ns.W + "ilvl").Int(Ns.W + "val");
        var numbering = _numbering ??= Part("numbering");
        var list = numbering?.Elements(Ns.W + "num").FirstOrDefault(node => node.Get(Ns.W + "numId") == number)?.Element(Ns.W + "abstractNumId")?.Get(Ns.W + "val");
        var format = numbering?.Elements(Ns.W + "abstractNum").FirstOrDefault(node => node.Get(Ns.W + "abstractNumId") == list)
            ?.Elements(Ns.W + "lvl").FirstOrDefault(node => node.Int(Ns.W + "ilvl") == level)?.Element(Ns.W + "numFmt")?.Get(Ns.W + "val");
        return (format != "bullet", level);
    }

    public static string PlainText(XElement paragraph) => paragraph.Descendants(Ns.W + "t").TextOf();

    /// <summary>Die Teile der Diagramme in einem Block, in ihrer Reihenfolge im Text.</summary>
    public static IEnumerable<string> Charts(Package package, string part, XElement block) =>
        block.Descendants(Ns.C + "chart").Select(node => package.Relation(part, node.Get(Ns.R + "id"))?.Target)
            .OfType<string>().Where(package.Contains).Distinct(StringComparer.OrdinalIgnoreCase);

    /// <summary>Zeilen oder Zellen, auch wenn sie in Steuerelementen oder Änderungen stecken.</summary>
    public static IEnumerable<XElement> Unwrapped(XElement parent, string name)
    {
        foreach (var child in parent.Elements())
        {
            if (child.Name == Ns.W + name)
            {
                yield return child;
            }
            else if (child.Name == Ns.W + "sdt" || child.Name == Ns.W + "sdtContent" || child.Name == Ns.W + "customXml" || child.Name == Ns.W + "ins")
            {
                foreach (var inner in Unwrapped(child, name))
                {
                    yield return inner;
                }
            }
        }
    }

    /// <summary>Kennung oder Titel, unter dem ein Inhaltssteuerelement gefüllt werden kann.</summary>
    public static string? ControlName(XElement control)
    {
        var properties = control.Element(Ns.W + "sdtPr");
        return new[] { "tag", "alias" }.Select(name => properties?.Element(Ns.W + name)?.Get(Ns.W + "val"))
            .FirstOrDefault(name => !string.IsNullOrEmpty(name));
    }

    /// <summary>Was das Dokument zum Füllen anbietet: {{Platzhalter}} und Inhaltssteuerelemente.</summary>
    public (List<string> Tokens, List<string> Controls) Fillable()
    {
        var roots = TextRoots().Select(entry => entry.Root).ToList();
        var tokens = roots.Concat(NoteRoots().Select(entry => entry.Root)).SelectMany(root => root.Descendants(Ns.W + "p")).SelectMany(p => Placeholders.Tokens(OwnTextNodes(p).TextOf()));
        var controls = roots.SelectMany(root => root.Descendants(Ns.W + "sdt"))
            .Where(control => control.Element(Ns.W + "sdtPr")?.Element(Ns.W + "docPartObj") is null)
            .Select(ControlName).OfType<string>();
        return ([.. tokens.Distinct()], [.. controls.Distinct()]);
    }
}

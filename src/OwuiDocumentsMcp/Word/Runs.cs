using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Teilt Textabschnitte (w:r), damit eine Markierung mitten im Text beginnen und enden kann.</summary>
internal static class Runs
{
    private static readonly XNamespace W = Ns.W;

    /// <summary>
    /// Teilt den Abschnitt vor diesem Zeichen. Der Textknoten behält den vorderen Teil. Ergebnis ist der Abschnitt, der
    /// mit dem Zeichen beginnt.
    /// </summary>
    public static XElement CutBefore(WordParts parts, XElement text, int offset)
    {
        var run = text.Parent!;
        if (offset == 0 && text.ElementsBeforeSelf().All(node => node.Name == W + "rPr"))
        {
            return run;
        }

        var rest = Continuation(parts, run);
        if (offset < text.Value.Length)
        {
            rest.Add(Part(text, text.Value[offset..]));
        }

        var following = text.NodesAfterSelf().ToList();
        following.ForEach(node => node.Remove());
        rest.Add(following);
        run.AddAfterSelf(rest);
        text.Value = text.Value[..offset];
        text.PreserveSpace();
        if (offset == 0)
        {
            text.Remove();
        }

        return rest;
    }

    /// <summary>Löst die Zeichen aus ihrem Abschnitt. Ergebnis ist ein Abschnitt, der nur sie enthält.</summary>
    public static XElement Isolate(WordParts parts, XElement text, int start, int end)
    {
        if (end < text.Value.Length || text.ElementsAfterSelf().Any())
        {
            CutBefore(parts, text, end);
        }

        return CutBefore(parts, text, start);
    }

    /// <summary>Löst ein Element wie ein Bild oder einen Tabulator aus seinem Abschnitt.</summary>
    public static XElement Isolate(WordParts parts, XElement child)
    {
        if (child.ElementsAfterSelf().Any())
        {
            Cut(parts, child, isBefore: false);
        }

        return child.ElementsBeforeSelf().All(node => node.Name == W + "rPr") ? child.Parent! : Cut(parts, child, isBefore: true);
    }

    /// <summary>Teilt den Abschnitt vor oder hinter diesem Element. Ergebnis ist der hintere Teil.</summary>
    private static XElement Cut(WordParts parts, XElement child, bool isBefore)
    {
        var run = child.Parent!;
        var rest = Continuation(parts, run);
        var following = (isBefore ? child.NodesAfterSelf().Prepend(child) : child.NodesAfterSelf()).ToList();
        following.ForEach(node => node.Remove());
        rest.Add(following);
        run.AddAfterSelf(rest);
        return rest;
    }

    /// <summary>Ein leerer Abschnitt mit demselben Format.</summary>
    private static XElement Continuation(WordParts parts, XElement run)
    {
        var rest = new XElement(run.Name, run.Attributes(), run.Element(W + "rPr"));
        rest.Descendants(W + "rPrChange").ToList().ForEach(change => change.Set(W + "id", parts.NextMarkId()));
        return rest;
    }

    /// <summary>
    /// Schiebt ein Element hinter die Klammer, in der es steht, etwa eine Einfügung oder einen Link. Was in ihr noch
    /// folgt, bekommt eine zweite gleiche Klammer.
    /// </summary>
    public static void Lift(WordParts parts, XElement node)
    {
        var outer = node.Parent!;
        var rest = new XElement(outer.Name, outer.Attributes());
        if (rest.Get(W + "id") is not null)
        {
            rest.Set(W + "id", parts.NextMarkId());
        }

        var following = node.NodesAfterSelf().ToList();
        following.ForEach(other => other.Remove());
        rest.Add(following);
        node.Remove();
        if (rest.HasElements)
        {
            outer.AddAfterSelf(rest);
        }

        outer.AddAfterSelf(node);
        if (!outer.HasElements)
        {
            outer.Remove();
        }
    }

    /// <summary>Schreibt ein einfaches Feld als Folge von Abschnitten. Nur so lässt es sich als gelöscht oder neu markieren.</summary>
    public static List<XElement> Expand(XElement field)
    {
        XElement Mark(string kind) => new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", kind)));

        var instruction = new XElement(W + "instrText", field.Get(W + "instr"));
        instruction.PreserveSpace();
        var content = field.Elements().Where(node => node.Name != W + "fldData").ToList();
        content.ForEach(node => node.Remove());
        List<XElement> runs = [Mark("begin"), new XElement(W + "r", instruction), Mark("separate"), .. content, Mark("end")];
        field.ReplaceWith(runs);
        return runs;
    }

    private static XElement Part(XElement text, string value)
    {
        var part = new XElement(text) { Value = value };
        part.PreserveSpace();
        return part;
    }
}

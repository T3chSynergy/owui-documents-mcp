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

        var rest = new XElement(run.Name, run.Attributes(), run.Element(W + "rPr"));
        rest.Descendants(W + "rPrChange").ToList().ForEach(change => change.Set(W + "id", parts.NextMarkId()));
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

    private static XElement Part(XElement text, string value)
    {
        var part = new XElement(text) { Value = value };
        part.PreserveSpace();
        return part;
    }
}

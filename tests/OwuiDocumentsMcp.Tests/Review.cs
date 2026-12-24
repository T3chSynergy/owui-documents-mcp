using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Nimmt die Überarbeitungen des Servers an oder lehnt sie ab, wie es Word tut.</summary>
internal static class Review
{
    private const string Author = "KI-Assistent";

    private static readonly XNamespace W = Ns.W;

    public static void Reject(XElement body) => Resolve(body, "del", "ins", change =>
    {
        // Der alte Stand kennt weder den Abschnittswechsel noch die Absatzmarke, sie bleiben.
        var properties = change.Parent!;
        var kept = properties.Elements().Where(node => node.Name.LocalName is "sectPr" or "ins" or "del" || (properties.Name == W + "pPr" && node.Name == W + "rPr"));
        properties.ReplaceNodes(change.Elements().First().Elements(), kept.ToList());
    });

    public static void Accept(XElement body) => Resolve(body, "ins", "del", change => change.Remove());

    /// <summary>Der Inhalt in einer Form, die nicht davon abhängt, wie Text auf Abschnitte verteilt ist.</summary>
    public static IEnumerable<string> Show(XElement node)
    {
        foreach (var child in node.Elements().Where(child => !child.Name.LocalName.StartsWith("bookmark", StringComparison.Ordinal)))
        {
            if (child.Name != W + "p")
            {
                yield return $"<{child.Name.LocalName}>";
                foreach (var line in child.Name.LocalName is "sectPr" or "tblPr" or "tcPr" or "tblGrid" ? [Plain(child)] : Show(child))
                {
                    yield return line;
                }

                continue;
            }

            var text = new StringBuilder(string.Concat(child.Element(W + "pPr")?.Elements().Where(property => property.Name != W + "rPr").Select(Plain) ?? []));
            var look = "";
            foreach (var run in child.Descendants(W + "r"))
            {
                var now = string.Concat(run.Parent!.Name == W + "p" ? "" : run.Parent.Name.LocalName, string.Concat(run.Element(W + "rPr")?.Elements().Select(Plain) ?? []));
                text.Append(now == look ? "" : $"{{{now}}}");
                look = now;
                run.Elements().Where(part => part.Name != W + "rPr").ToList().ForEach(part => text.Append(part.Name == W + "t" ? part.Value : Plain(part)));
            }

            yield return text.ToString();
        }

        static string Plain(XElement node) => Regex.Replace(node.ToString(SaveOptions.DisableFormatting), " xmlns:\\w+=\"[^\"]*\"", "");
    }

    private static List<XElement> Own(XElement body, string name) =>
        [.. body.Descendants(W + name).Where(node => node.Get(W + "author") == Author)];

    private static bool IsParagraphMark(XElement mark) => mark.Parent!.Name == W + "rPr" && mark.Parent.Parent!.Name == W + "pPr";

    private static void Resolve(XElement body, string kept, string gone, Action<XElement> restore)
    {
        foreach (var name in new[] { "rPrChange", "pPrChange" })
        {
            Own(body, name).ForEach(restore);
        }

        foreach (var mark in Own(body, gone).Where(mark => mark.Parent!.Name == W + "trPr"))
        {
            mark.Parent!.Parent!.Remove();
        }

        body.Descendants(W + "tbl").Where(table => !table.Elements(W + "tr").Any()).ToList().ForEach(table => table.Remove());
        Own(body, gone).Where(mark => !IsParagraphMark(mark)).ToList().ForEach(mark => mark.Remove());
        foreach (var mark in Own(body, kept))
        {
            mark.Descendants(W + "delText").Where(text => text.Ancestors(W + "del").First() == mark).ToList().ForEach(text => text.Name = W + "t");
            mark.Descendants(W + "delInstrText").ToList().ForEach(text => text.Name = W + "instrText");
            mark.ReplaceWith(mark.Elements());
        }

        // Fällt eine Absatzmarke weg, gehört der Text zum folgenden Absatz und übernimmt dessen Format.
        foreach (var paragraph in Own(body, gone).Select(mark => mark.Ancestors(W + "p").First()).Reverse())
        {
            var content = paragraph.Elements().Where(node => node.Name != W + "pPr").ToList();
            if (content.Exists(node => node.DescendantsAndSelf(W + "r").Any()))
            {
                var next = paragraph.ElementsAfterSelf().First(node => node.Name == W + "p");
                (next.Element(W + "pPr") is { } properties ? (Action<object>)properties.AddAfterSelf : next.AddFirst)(content);
            }

            paragraph.Remove();
        }

        body.Descendants().Where(node => node.Name.LocalName is "rPr" or "pPr" or "trPr" && !node.HasElements).ToList().ForEach(node => node.Remove());
    }
}

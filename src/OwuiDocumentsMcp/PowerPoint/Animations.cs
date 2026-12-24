using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Räumt Animationen auf, deren Form es nicht mehr gibt. PowerPoint hält die Datei sonst für beschädigt.</summary>
internal static class Animations
{
    private static readonly XNamespace P = Ns.P;

    public static void Forget(XElement slide, IReadOnlySet<string> ids)
    {
        foreach (var timing in slide.Descendants(P + "timing").ToList())
        {
            timing.Element(P + "bldLst")?.Elements().Where(node => ids.Contains(node.Get("spid") ?? "")).Remove();
            if (timing.Element(P + "bldLst") is { HasElements: false } empty)
            {
                empty.Remove();
            }

            while (timing.Parent is not null && timing.Descendants().FirstOrDefault(node => node.Name.LocalName is "spTgt" or "inkTgt" or "subSp" && ids.Contains(node.Get("spid") ?? "")) is { } target)
            {
                Remove(timing, target);
            }

            if (timing.Parent is not null && !timing.Descendants(P + "childTnLst").Any())
            {
                timing.Remove();
            }
        }
    }

    /// <summary>Entfernt den kleinsten Schritt um ein Ziel und danach jeden Schritt, der dadurch leer ist.</summary>
    private static void Remove(XElement timing, XElement target)
    {
        var step = target.Ancestors().TakeWhile(node => node != timing).FirstOrDefault(node => node.Parent!.Name == P + "childTnLst" || node.Parent.Name == P + "subTnLst");
        while (step is not null)
        {
            var list = step.Parent!;
            step.Remove();
            if (list.HasElements)
            {
                return;
            }

            step = list.Name == P + "subTnLst" ? null : list.Ancestors().TakeWhile(node => node != timing).FirstOrDefault(node => node.Parent!.Name == P + "childTnLst");
            list.Remove();
        }

        if (target.Ancestors().Contains(timing))
        {
            timing.Remove();
        }
    }
}

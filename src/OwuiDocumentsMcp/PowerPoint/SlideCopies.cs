using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Verdoppelt Folien. Diagramme, SmartArt und Notizen bekommen eigene Kopien, Bilder und Layouts teilen sich beide.</summary>
internal sealed partial class SlideCopies(Package package)
{
    /// <summary>Teile, die mehrere Folien gemeinsam verwenden.</summary>
    private static readonly HashSet<string> Shared = ["slideLayout", "slideMaster", "notesMaster", "theme", "image", "media", "video", "audio", "slide", "tableStyles", "font"];

    /// <summary>Kommentare gelten der ursprünglichen Folie.</summary>
    private static readonly HashSet<string> Dropped = ["comments", "threadedComment"];

    /// <summary>Kopiert eine Folie mit allem, was ihr allein gehört.</summary>
    /// <returns>Der Name des neuen Teils.</returns>
    public string Copy(string slide)
    {
        var copies = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var copy = Copy(slide, copies);
        var root = package.Tree(copy);
        var relations = package.Relations(copy).Select(relation => relation.Id).ToHashSet();
        root.Descendants().Where(node => node.Name.LocalName == "commentRel" && !relations.Contains(node.Get(Ns.R + "id") ?? "")).Select(node => node.Parent!).ToList()
            .ForEach(extension => extension.Remove());
        foreach (var id in copies.Values.Where(part => part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).SelectMany(part => package.Tree(part).Descendants())
            .Where(node => node.Name.LocalName == "creationId" && node.Name.NamespaceName.Contains("powerpoint", StringComparison.Ordinal)))
        {
            id.Set("val", (uint)RandomNumberGenerator.GetInt32(1, int.MaxValue));
        }

        foreach (var list in root.Descendants(Ns.P + "extLst").Where(list => !list.HasElements).ToList())
        {
            list.Remove();
        }

        return copy;
    }

    private string Copy(string part, Dictionary<string, string> copies)
    {
        var name = package.FreeName(Number().Replace(part.Replace("{", "{{", StringComparison.Ordinal).Replace("}", "}}", StringComparison.Ordinal), "{0}$1", 1));
        copies[part] = name;
        package.Add(name, package.Read(part), package.ContentType(part) ?? "application/octet-stream");
        foreach (var relation in package.Relations(part).Where(relation => !Dropped.Contains(relation.Kind)))
        {
            var target = relation.IsExternal || Shared.Contains(relation.Kind) && !copies.ContainsKey(relation.Target) || !package.Contains(relation.Target) ? relation.Target
                : copies.GetValueOrDefault(relation.Target) ?? Copy(relation.Target, copies);
            package.Relate(name, relation with { Target = target });
        }

        return name;
    }

    /// <summary>Die Nummer am Ende eines Teilenamens, oder die Stelle vor der Endung.</summary>
    [GeneratedRegex(@"\d*(\.[^./]+)$")]
    private static partial Regex Number();
}

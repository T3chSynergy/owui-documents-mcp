using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Die Bilder in einer Office-Datei, benannt nach ihrem Teil im Paket, z. B. image3.png.</summary>
internal static class Media
{
    private static readonly HashSet<string> Extensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".jpe", ".jfif", ".gif", ".bmp", ".dib", ".webp", ".svg", ".tif", ".tiff", ".emf", ".wmf", ".emz", ".wmz", ".wdp", ".jxr",
    };

    /// <summary>Alle Bilder, in der Reihenfolge ihrer Nummern. Das Vorschaubild der Datei gehört nicht dazu.</summary>
    public static IReadOnlyList<string> Parts(Package package) =>
    [
        .. package.Names.Where(part => Extensions.Contains(Path.GetExtension(part)) && !part.StartsWith("docProps/", StringComparison.OrdinalIgnoreCase))
            .OrderBy(part => part.Length).ThenBy(part => part, StringComparer.OrdinalIgnoreCase),
    ];

    /// <summary>Namen der Bilder in einem Stück XML.</summary>
    /// <param name="package">Die Datei.</param>
    /// <param name="part">Teil des Pakets, in dem das XML steht.</param>
    /// <param name="node">Eine Form oder Zeichnung.</param>
    public static IReadOnlyList<string> NamesIn(Package package, string part, XElement node) =>
    [
        .. node.DescendantsAndSelf().Select(element => element.Name.LocalName switch
            {
                "blip" => element.Get(Ns.R + "embed"),
                "imagedata" => element.Get(Ns.R + "id"),
                _ => null,
            })
            .Select(id => package.Relation(part, id))
            .Where(relation => relation is { IsExternal: false } && package.Contains(relation.Target))
            .Select(relation => Path.GetFileName(relation!.Target)).Distinct(),
    ];
}

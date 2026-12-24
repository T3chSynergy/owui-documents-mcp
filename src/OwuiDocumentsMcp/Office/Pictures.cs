using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Tauscht vorhandene Bilder aus, gleich für Word und PowerPoint.</summary>
internal static class Pictures
{
    /// <summary>Stellen in einem Teil der Datei, die dieses Bild zeigen: a:blip, oder v:imagedata in älteren Dateien.</summary>
    public static List<XElement> Uses(Package package, string part, XElement root, string name) =>
    [
        .. root.Descendants().Where(node => IdOf(node) is { } id
            && package.Relation(part, id) is { IsExternal: false } relation && Path.GetFileName(relation.Target).Equals(name, StringComparison.OrdinalIgnoreCase)),
    ];

    /// <summary>Die Beziehung, über die ein Element auf sein Bild verweist.</summary>
    public static string? IdOf(XElement node) => node.Name.LocalName switch
    {
        "blip" => node.Get(Ns.R + "embed"),
        "imagedata" => node.Get(Ns.R + "id"),
        _ => null,
    };

    /// <summary>Legt das neue Bild neben die vorhandenen und verknüpft es mit dem Teil, der es zeigt.</summary>
    public static string Add(Package package, string part, byte[] data, ImageInfo info)
    {
        var folder = part[..(part.IndexOf('/', StringComparison.Ordinal) + 1)];
        var name = package.FreeName($"{folder}media/image{{0}}.{info.Extension}");
        package.Add(name, data, info.MimeType);
        return package.Relate(part, "image", name);
    }

    /// <summary>
    /// Zeigt an dieser Stelle ein anderes Bild. Zuschnitt, SVG-Fassung und Beschreibung gehören zum alten Bild und
    /// entfallen.
    /// </summary>
    public static void Point(XElement use, string id)
    {
        use.Set(Ns.R + (use.Name.LocalName == "blip" ? "embed" : "id"), id);
        if (use.Name.LocalName != "blip")
        {
            return;
        }

        use.Set(Ns.R + "link", null);
        use.Element(Ns.A + "extLst")?.Elements().Where(extension => extension.Descendants().Any(node => node.Name.LocalName == "svgBlip")).Remove();
        if (use.Element(Ns.A + "extLst") is { HasElements: false } empty)
        {
            empty.Remove();
        }

        use.Parent!.Elements(Ns.A + "srcRect").Remove();
    }

    /// <summary>Die Größe des neuen Bildes in der Fläche des alten, ohne es zu verzerren.</summary>
    public static (long Width, long Height) Fit(ImageInfo info, long width, long height)
    {
        var scale = Math.Min((double)width / info.WidthEmu, (double)height / info.HeightEmu);
        return (Math.Max(1, (long)(info.WidthEmu * scale)), Math.Max(1, (long)(info.HeightEmu * scale)));
    }

    /// <summary>Löst eine Verknüpfung, die in diesem Teil nicht mehr vorkommt.</summary>
    public static void DropIfUnused(Package package, string part, string id)
    {
        if (!package.Tree(part).DescendantsAndSelf().Attributes().Any(attribute => attribute.Value == id && attribute.Name.LocalName != "Id"))
        {
            package.DropRelation(part, id);
        }
    }
}

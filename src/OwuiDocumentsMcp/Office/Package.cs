using System.Buffers;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Verweis von einem Teil auf einen anderen. Interne Ziele sind vollständige Teilenamen.</summary>
internal sealed record Relation(string Id, string Type, string Target, bool IsExternal)
{
    /// <summary>Letzter Abschnitt des Typs, z. B. "worksheet" oder "image".</summary>
    public string Kind => Type[(Type.LastIndexOf('/') + 1)..];
}

/// <summary>
/// Eine Office-Datei als Zip-Paket aus XML-Teilen. Die direkte Arbeit an den Teilen erhält alles, was eine Vorlage
/// enthält, auch Formen, Datenschnitte oder neuere Formate, die Bibliotheken beim Speichern verlieren würden.
/// </summary>
internal sealed class Package
{
    private const int MaxParts = 10_000;
    private const string TypesPart = "[Content_Types].xml";
    private const string CoreType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    private readonly Dictionary<string, byte[]> _parts;
    private readonly Dictionary<string, XElement> _trees = new(StringComparer.OrdinalIgnoreCase);

    private Package(Dictionary<string, byte[]> parts) => _parts = parts;

    public IReadOnlyList<string> Names => [.. _parts.Keys.Union(_trees.Keys, StringComparer.OrdinalIgnoreCase)];

    public static Package Load(byte[] data, long maxUnpacked = 500L * 1024 * 1024, string name = "The file")
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var archive = new ZipArchive(new MemoryStream(data, writable: false), ZipArchiveMode.Read);
            if (archive.Entries.Count > MaxParts || archive.Entries.Sum(entry => entry.Length) > maxUnpacked)
            {
                throw new DocumentException($"{name} is too large when unpacked.");
            }

            var left = maxUnpacked;
            foreach (var entry in archive.Entries)
            {
                var part = entry.FullName.Replace('\\', '/').TrimStart('/');
                if (part.Length == 0 || part.EndsWith('/'))
                {
                    continue;
                }

                // Die Größe im Verzeichnis kann gelogen sein, deshalb zählt das tatsächlich Entpackte.
                parts[part] = Unpack(entry, ref left) ?? throw new DocumentException($"{name} is too large when unpacked.");
            }
        }
        catch (Exception error) when (error is InvalidDataException or NotSupportedException or EndOfStreamException or ArgumentException)
        {
            throw new DocumentException($"{name} is not a readable Office file.", error);
        }

        if (!parts.ContainsKey(TypesPart))
        {
            throw new DocumentException($"{name} is not an Office file.");
        }

        return new Package(parts);
    }

    private static byte[]? Unpack(ZipArchiveEntry entry, ref long left)
    {
        using var source = entry.Open();
        using var target = new MemoryStream((int)Math.Min(entry.Length, 1 << 26));
        var buffer = ArrayPool<byte>.Shared.Rent(81_920);
        try
        {
            int count;
            while ((count = source.Read(buffer)) > 0)
            {
                left -= count;
                if (left < 0)
                {
                    return null;
                }

                target.Write(buffer, 0, count);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }

        return target.ToArray();
    }

    public byte[] Save()
    {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            // Office erwartet das Inhaltsverzeichnis am Anfang.
            foreach (var name in Names.OrderBy(name => name switch { TypesPart => 0, "_rels/.rels" => 1, _ => 2 }))
            {
                using var target = archive.CreateEntry(name, CompressionLevel.Optimal).Open();
                target.Write(Read(name));
            }
        }

        return buffer.ToArray();
    }

    public bool Contains(string name) => _parts.ContainsKey(name) || _trees.ContainsKey(name);

    public byte[] Read(string name) => _trees.TryGetValue(name, out var tree) ? Xml.ToBytes(tree) : _parts[name];

    /// <summary>Der Teil als XML-Baum. Änderungen daran werden gespeichert.</summary>
    public XElement Tree(string name)
    {
        if (!_trees.TryGetValue(name, out var tree))
        {
            if (!_parts.TryGetValue(name, out var data))
            {
                throw new DocumentException($"The file is damaged: the part {name} is missing.");
            }

            _trees[name] = tree = Xml.Parse(data);
            _parts[name] = [];
        }

        return tree;
    }

    /// <summary>Zählt, wie oft ein Stück XML in allen Teilen vorkommt, ohne sie einzulesen.</summary>
    public int Count(string text)
    {
        var wanted = Encoding.ASCII.GetBytes(text);
        var total = 0;
        foreach (var name in Names.Where(name => name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            var rest = Read(name).AsSpan();
            int index;
            while ((index = rest.IndexOf(wanted)) >= 0)
            {
                total++;
                rest = rest[(index + wanted.Length)..];
            }
        }

        return total;
    }

    public void Write(string name, byte[] data)
    {
        _trees.Remove(name);
        _parts[name] = data;
    }

    public void Add(string name, byte[] data, string contentType)
    {
        Write(name, data);
        SetContentType(name, contentType);
    }

    public void Add(string name, XElement root, string contentType)
    {
        _parts[name] = [];
        _trees[name] = root;
        SetContentType(name, contentType);
    }

    public void Remove(string name)
    {
        _parts.Remove(name);
        _trees.Remove(name);
        Overrides(name).ToList().ForEach(node => node.Remove());
    }

    /// <summary>Entfernt alle Teile, auf die nichts mehr verweist, etwa Bilder und Diagramme gelöschter Folien.</summary>
    public void RemoveUnused()
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var open = new Stack<string>([""]);
        while (open.TryPop(out var part))
        {
            foreach (var relation in Relations(part).Where(relation => !relation.IsExternal && Contains(relation.Target) && used.Add(relation.Target)))
            {
                open.Push(relation.Target);
            }
        }

        var kept = used.Select(RelationsPart).Concat(used).Append(TypesPart).Append(RelationsPart("")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var name in Names.Where(name => !kept.Contains(name)))
        {
            Remove(name);
        }
    }

    private IEnumerable<XElement> Overrides(string name) =>
        Tree(TypesPart).Elements(Ns.ContentTypes + "Override")
            .Where(node => SamePart((node.Get("PartName") ?? "").TrimStart('/'), name));

    private static bool SamePart(string one, string other) => one.Equals(other, StringComparison.OrdinalIgnoreCase);

    public string? ContentType(string name)
    {
        if (Overrides(name).FirstOrDefault() is { } found)
        {
            return found.Get("ContentType");
        }

        var extension = Path.GetExtension(name).TrimStart('.');
        return Tree(TypesPart).Elements(Ns.ContentTypes + "Default")
            .FirstOrDefault(node => extension.Equals(node.Get("Extension"), StringComparison.OrdinalIgnoreCase))
            ?.Get("ContentType");
    }

    public void SetContentType(string name, string contentType)
    {
        if (Overrides(name).FirstOrDefault() is { } found)
        {
            found.Set("ContentType", contentType);
            return;
        }

        Tree(TypesPart).Add(new XElement(
            Ns.ContentTypes + "Override", new XAttribute("PartName", "/" + name), new XAttribute("ContentType", contentType)));
    }

    /// <summary>Der erste freie Teilename zu einem Muster wie "xl/worksheets/sheet{0}.xml".</summary>
    public string FreeName(string pattern)
    {
        for (var number = 1; ; number++)
        {
            var name = string.Format(System.Globalization.CultureInfo.InvariantCulture, pattern, number);
            if (!Contains(name))
            {
                return name;
            }
        }
    }

    public static string RelationsPart(string part)
    {
        var cut = part.LastIndexOf('/') + 1;
        return $"{part[..cut]}_rels/{part[cut..]}.rels";
    }

    public IReadOnlyList<Relation> Relations(string part)
    {
        var name = RelationsPart(part);
        if (!Contains(name))
        {
            return [];
        }

        return
        [
            .. Tree(name).Elements(Ns.PackageRelations + "Relationship").Select(node =>
            {
                var external = node.Get("TargetMode") == "External";
                var target = node.Get("Target") ?? "";
                return new Relation(
                    node.Get("Id") ?? "", node.Get("Type") ?? "", external ? target : Resolve(part, target), external);
            }),
        ];
    }

    public Relation? Relation(string part, string? id) =>
        id is null ? null : Relations(part).FirstOrDefault(relation => relation.Id == id);

    /// <summary>Die vorhandenen Teile, auf die ein Teil mit dieser Art von Beziehung verweist.</summary>
    public IReadOnlyList<string> Related(string part, string kind) =>
        [.. Relations(part).Where(r => !r.IsExternal && r.Kind == kind && Contains(r.Target)).Select(r => r.Target)];

    public string Relate(string part, string kind, string target) =>
        AddRelation(part, $"{Ns.R}/{kind}", RelativePath(part, target), external: false);

    /// <summary>Für Teile, deren Art nicht zum Standard gehört, etwa Antworten auf Kommentare.</summary>
    public string RelateAs(string part, string type, string target) => AddRelation(part, type, RelativePath(part, target), external: false);

    public string RelateExternal(string part, string kind, string address)
    {
        var known = Relations(part).FirstOrDefault(r => r.IsExternal && r.Kind == kind && r.Target == address);
        return known?.Id ?? AddRelation(part, $"{Ns.R}/{kind}", address, external: true);
    }

    /// <summary>Übernimmt eine Beziehung von einem anderen Teil mit derselben Kennung.</summary>
    public void Relate(string part, Relation relation)
    {
        var id = AddRelation(part, relation.Type, relation.IsExternal ? relation.Target : RelativePath(part, relation.Target), relation.IsExternal);
        Tree(RelationsPart(part)).Elements().Last(node => node.Get("Id") == id).Set("Id", relation.Id);
    }

    private string AddRelation(string part, string type, string target, bool external)
    {
        var name = RelationsPart(part);
        if (!Contains(name))
        {
            Write(name, Encoding.UTF8.GetBytes($"<Relationships xmlns=\"{Ns.PackageRelations}\"/>"));
            if (ContentType(name) is null)
            {
                SetContentType(name, "application/vnd.openxmlformats-package.relationships+xml"); // Manche Programme führen jeden Teil einzeln auf.
            }
        }

        var root = Tree(name);
        var used = root.Elements().Select(node => node.Get("Id")).ToHashSet();
        var number = used.Count + 1;
        while (used.Contains($"rId{number}"))
        {
            number++;
        }

        root.Add(new XElement(
            Ns.PackageRelations + "Relationship",
            new XAttribute("Id", $"rId{number}"),
            new XAttribute("Type", type),
            new XAttribute("Target", target),
            external ? new XAttribute("TargetMode", "External") : null));
        return $"rId{number}";
    }

    public void Unrelate(string part, string target)
    {
        var ids = Relations(part).Where(r => !r.IsExternal && SamePart(r.Target, target)).Select(r => r.Id).ToHashSet();
        if (ids.Count > 0)
        {
            Tree(RelationsPart(part)).Elements().Where(node => ids.Contains(node.Get("Id") ?? "")).ToList()
                .ForEach(node => node.Remove());
        }
    }

    public void DropRelation(string part, string id)
    {
        if (Contains(RelationsPart(part)))
        {
            Tree(RelationsPart(part)).Elements().Where(node => node.Get("Id") == id).Remove();
        }
    }

    public string? MainPart() => Related("", "officeDocument").FirstOrDefault();

    private static string Resolve(string part, string target)
    {
        // Verweise dürfen Sonderzeichen als %20 usw. enthalten, die Teilenamen im Zip meist nicht.
        var path = target.StartsWith('/') ? target : part[..(part.LastIndexOf('/') + 1)] + target;
        var steps = new List<string>();
        foreach (var step in path.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (step == ".." && steps.Count > 0)
            {
                steps.RemoveAt(steps.Count - 1);
            }
            else if (step is not ("." or ".."))
            {
                steps.Add(step);
            }
        }

        return Uri.UnescapeDataString(string.Join('/', steps));
    }

    private static string RelativePath(string part, string target)
    {
        var from = part.Split('/')[..^1];
        var to = target.Split('/');
        var common = 0;
        while (common < from.Length && common < to.Length - 1 && from[common] == to[common])
        {
            common++;
        }

        return string.Join('/', Enumerable.Repeat("..", from.Length - common).Concat(to[common..]));
    }

    /// <summary>Setzt Titel und Datum. Neue Dateien erben sonst Verfasser und Datum der leeren Grunddatei.</summary>
    public void UpdateProperties(string? title, bool isNew)
    {
        var part = Relations("").FirstOrDefault(r => r.Kind == "core-properties" && Contains(r.Target))?.Target;
        if (part is null)
        {
            part = "docProps/core.xml";
            var empty = new XElement(
                Ns.CoreProperties + "coreProperties",
                new XAttribute(XNamespace.Xmlns + "cp", Ns.CoreProperties),
                new XAttribute(XNamespace.Xmlns + "dc", Ns.Dc),
                new XAttribute(XNamespace.Xmlns + "dcterms", Ns.DcTerms),
                new XAttribute(XNamespace.Xmlns + "xsi", Ns.Xsi));
            Add(part, empty, "application/vnd.openxmlformats-package.core-properties+xml");
            AddRelation("", CoreType, part, external: false);
        }

        var root = Tree(part);
        var now = DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture);
        if (isNew)
        {
            root.Elements().Remove();
            SetDate(root, "created", now);
        }

        if (!string.IsNullOrWhiteSpace(title))
        {
            root.SetElementValue(Ns.Dc + "title", title.Length > 255 ? title[..255] : title);
        }

        SetDate(root, "modified", now);
        DropOutdated();
    }

    /// <summary>
    /// Das Vorschaubild und die Liste der Überschriften zeigen den alten Inhalt, auch gelöschte Folien. Office legt beides
    /// beim Speichern neu an.
    /// </summary>
    private void DropOutdated()
    {
        foreach (var relation in Relations("").Where(relation => relation is { IsExternal: false, Kind: "thumbnail" or "extended-properties" } && Contains(relation.Target)).ToList())
        {
            if (relation.Kind == "thumbnail")
            {
                DropRelation("", relation.Id);
                Remove(relation.Target);
            }
            else
            {
                Tree(relation.Target).Elements().Where(node => node.Name.LocalName is "HeadingPairs" or "TitlesOfParts" or "Pages" or "Words" or "Characters"
                    or "CharactersWithSpaces" or "Lines" or "Paragraphs" or "Slides" or "HiddenSlides" or "Notes" or "MMClips").Remove();
            }
        }
    }

    private static void SetDate(XElement root, string name, string value)
    {
        root.Elements(Ns.DcTerms + name).Remove();
        root.Declare("dcterms", Ns.DcTerms);
        root.Add(new XElement(Ns.DcTerms + name, new XAttribute(Ns.Xsi + "type", "dcterms:W3CDTF"), value));
    }

    /// <summary>
    /// Entfernt Makros. Neue Dateien sind einfache Dokumente, und Office öffnet sie nicht, wenn Makroteile übrig sind.
    /// </summary>
    public void RemoveMacros()
    {
        string[] kinds = ["vbaproject", "vbadata", "keymapcustomizations", "attachedtoolbars"];
        foreach (var name in Names)
        {
            var type = ContentType(name)?.ToLowerInvariant() ?? "";
            if (!kinds.Any(type.Contains))
            {
                continue;
            }

            foreach (var owner in Names.Where(n => !n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            {
                Unrelate(owner, name);
            }

            Remove(name);
            Remove(RelationsPart(name));
        }
    }
}

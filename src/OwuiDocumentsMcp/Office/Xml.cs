using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Lesen und Schreiben der XML-Teile einer Office-Datei.</summary>
internal static partial class Xml
{
    private const int MaxDepth = 400;
    private const int MaxTreeBytes = 200 * 1024 * 1024;

    public static XElement Parse(byte[] data)
    {
        if (data.Length > MaxTreeBytes)
        {
            throw new DocumentException("The file is too large to be processed. Ask the user for a smaller extract.");
        }

        try
        {
            using var reader = Open(data);
            reader.MoveToContent();
            return (XElement)XNode.ReadFrom(reader);
        }
        catch (XmlException error)
        {
            throw new DocumentException($"The file is damaged: {error.Message}", error);
        }
    }

    /// <summary>Zum Lesen großer Teile, ohne sie ganz in einen Baum zu laden.</summary>
    public static XmlReader Open(byte[] data) => new SafeReader(new MemoryStream(data, writable: false));

    public static XElement Parse(string text) => Parse(Encoding.UTF8.GetBytes(text));

    public static byte[] ToBytes(XElement root)
    {
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            // Umbrüche in Text und Attributen bleiben so, wie sie im Original standen.
            NewLineHandling = NewLineHandling.Entitize,
        };
        using var buffer = new MemoryStream();
        using (var writer = XmlWriter.Create(buffer, settings))
        {
            writer.WriteStartDocument(standalone: true);
            root.WriteTo(writer);
        }

        return buffer.ToArray();
    }

    /// <summary>Text ohne Zeichen, die in XML verboten sind. Zeilenumbrüche werden einheitlich zu \n.</summary>
    public static string Clean(string text) =>
        Forbidden().Replace(text.ReplaceLineEndings("\n"), "");

    [GeneratedRegex(@"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]")]
    private static partial Regex Forbidden();

    /// <summary>
    /// Ohne DTD und ohne externe Verweise. Die begrenzte Tiefe schützt vor präparierten Dateien, die sonst den
    /// Aufrufstapel und damit den ganzen Prozess zum Absturz bringen.
    /// </summary>
    [SuppressMessage("Security", "CA3075", Justification = "DTD und Resolver sind abgeschaltet.")]
    private sealed class SafeReader : XmlTextReader
    {
        public SafeReader(Stream stream)
            : base(stream)
        {
            DtdProcessing = DtdProcessing.Prohibit;
            XmlResolver = null;
            Normalization = true;
            WhitespaceHandling = WhitespaceHandling.All;
        }

        public override bool Read()
        {
            var more = base.Read();
            if (more && Depth > MaxDepth)
            {
                throw new XmlException("too many nested elements");
            }

            return more;
        }
    }
}

internal static class XmlExtensions
{
    public static string? Get(this XElement element, XName name) => element.Attribute(name)?.Value;

    public static int Int(this XElement? element, XName name, int fallback = 0) => (int)element.Long(name, fallback);

    public static long Long(this XElement? element, XName name, long fallback = 0) =>
        element?.Attribute(name) is { } attribute
        && double.TryParse(attribute.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
        && Math.Abs(number) < 1e15
            ? (long)number
            : fallback;

    /// <summary>Schalter wie b="1". Fehlt das Attribut, gilt der Standardwert.</summary>
    public static bool Flag(this XElement? element, XName name, bool fallback = false) =>
        element?.Attribute(name)?.Value is { } value ? value is "1" or "true" or "on" : fallback;

    public static void Set(this XElement element, XName name, object? value) => element.SetAttributeValue(name, value);

    public static string TextOf(this IEnumerable<XElement> nodes) => string.Concat(nodes.Select(node => node.Value));

    /// <summary>Hält Leerzeichen am Rand, die Office sonst beim Öffnen entfernt.</summary>
    public static void PreserveSpace(this XElement node) => node.Set(XNamespace.Xml + "space", "preserve");

    /// <summary>Vergibt ein Präfix im Wurzelelement, wenn der Namensraum dort noch keines hat.</summary>
    public static void Declare(this XElement root, string prefix, XNamespace space)
    {
        if (root.GetPrefixOfNamespace(space) is null && root.Attribute(XNamespace.Xmlns + prefix) is null)
        {
            root.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }
    }

    /// <summary>Fügt ein Kind an der Stelle ein, die das Schema mit seiner Reihenfolge verlangt.</summary>
    public static void Place(this XElement parent, XElement child, IReadOnlyList<string> order)
    {
        var rank = IndexOf(order, child.Name.LocalName);
        foreach (var other in parent.Elements())
        {
            if (IndexOf(order, other.Name.LocalName) is var known && known >= 0 && known > rank)
            {
                other.AddBeforeSelf(child);
                return;
            }
        }

        parent.Add(child);
    }

    /// <summary>Das Kind mit diesem Namen. Fehlt es, wird es an der richtigen Stelle angelegt.</summary>
    public static XElement Ensure(this XElement parent, XName name, IReadOnlyList<string> order)
    {
        if (parent.Element(name) is { } found)
        {
            return found;
        }

        var child = new XElement(name);
        parent.Place(child, order);
        return child;
    }

    private static int IndexOf(IReadOnlyList<string> order, string name)
    {
        for (var index = 0; index < order.Count; index++)
        {
            if (order[index] == name)
            {
                return index;
            }
        }

        return -1;
    }
}

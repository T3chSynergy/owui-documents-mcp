using System.Buffers.Binary;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;
using Svg;
using Svg.Skia;
using Svg.Skia.TypefaceProviders;

namespace OwuiDocumentsMcp.Images;

/// <summary>
/// Zeichnet SVG als PNG. Word und PowerPoint zeigen SVG nur neben einem solchen Bild an und verstehen vieles darin nicht.
/// Das SVG stammt vom Modell oder aus einer Datei und gilt als nicht vertrauenswürdig: Es darf nichts nachladen und den
/// Server nicht überlasten.
/// </summary>
internal static partial class SvgImage
{
    /// <summary>Längste Seite des Bildes in Pixeln. Das reicht für scharfen Druck über eine Seitenbreite.</summary>
    private const float Longest = 3000;

    /// <summary>Darüber hinaus könnte das PNG seine Größe in cm nicht mehr angeben, siehe <see cref="ImageInfo"/>.</summary>
    private const float MaxScale = 25;

    private const int Stripe = 300;

    private const int MaxBytes = 10 * 1024 * 1024;
    private const int MaxDepth = 100;
    private const int MaxElements = 50_000;

    private static readonly TimeSpan MaxTime = TimeSpan.FromSeconds(8);

    private static readonly XNamespace S = "http://www.w3.org/2000/svg";

    /// <summary>Fällt weg: Skripte, HTML und Bewegungen. Das Bild zeigt so den Grundzustand.</summary>
    private static readonly HashSet<string> Dropped =
        ["script", "handler", "foreignObject", "iframe", "animate", "animateTransform", "animateMotion", "animateColor", "set"];

    /// <summary>Seltene Filterschritte, die bei großen Flächen minutenlang rechnen. Filter damit fallen weg.</summary>
    private static readonly HashSet<string> Slow =
        ["feConvolveMatrix", "feDiffuseLighting", "feImage", "feMorphology", "feSpecularLighting", "feTurbulence"];

    static SvgImage()
    {
        // Zweite Sicherung neben Clean: Die Bibliothek würde sonst Bilder aus dem Netz und von der Festplatte laden.
        SvgDocument.ResolveExternalImages = ExternalType.None;
        SvgDocument.ResolveExternalElements = ExternalType.None;
        SvgDocument.ResolveExternalXmlEntites = ExternalType.None;
    }

    /// <summary>
    /// Fragt die Schriftverwaltung des Systems. Unter Linux kennt sie für Arial, Calibri und andere Schriften von Office
    /// freie Schriften mit denselben Maßen. Die Bibliothek nähme nur Schriften, die genau so heißen, und zeichnete Arial
    /// dort mit Serifen.
    /// </summary>
    private sealed class SystemFonts : ITypefaceProvider
    {
        public SKTypeface? FromFamilyName(string fontFamily, SKFontStyleWeight fontWeight, SKFontStyleWidth fontWidth, SKFontStyleSlant fontStyle) =>
            SKFontManager.Default.MatchFamily(fontFamily, new SKFontStyle(fontWeight, fontWidth, fontStyle));
    }

    public static bool IsSvg(byte[] data) =>
        Start().IsMatch(Encoding.UTF8.GetString(data, 0, Math.Min(data.Length, 4096)));

    public static byte[] ToPng(byte[] data)
    {
        var svg = Clean(Parse(data));
        if (Paint(svg) is { } png)
        {
            return png;
        }

        // Meist kosten Schatten und Unschärfe die Zeit. Ohne sie sieht das Bild etwas schlichter aus.
        svg.Descendants(S + "filter").Remove();
        return Paint(svg) ?? throw new DocumentException("Drawing the SVG takes too long. Simplify it or use a PNG instead.");
    }

    private static XElement Parse(byte[] data)
    {
        if (data.Length > MaxBytes)
        {
            throw new DocumentException("The SVG is too large. Use a PNG instead.");
        }

        try
        {
            // Zu tiefe Verschachtelung brächte sonst den Aufrufstapel und damit den ganzen Prozess zum Absturz.
            using (var reader = Open(data))
            {
                while (reader.Read())
                {
                    if (reader.Depth > MaxDepth)
                    {
                        throw new DocumentException("The SVG has too many nested elements.");
                    }
                }
            }

            using var content = Open(data);
            var root = XElement.Load(content);
            return root.Name.LocalName == "svg" ? root : throw new DocumentException("The SVG must start with <svg>.");
        }
        catch (XmlException error)
        {
            throw new DocumentException($"The SVG is not valid XML: {error.Message}", error);
        }
    }

    private static XmlReader Open(byte[] data)
    {
        // Modelle vergessen gern, den Namensraum zu xlink:href anzugeben.
        var names = new XmlNamespaceManager(new NameTable());
        names.AddNamespace("xlink", "http://www.w3.org/1999/xlink");
        return XmlReader.Create(
            new MemoryStream(data, writable: false),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true },
            new XmlParserContext(names.NameTable, names, null, XmlSpace.None));
    }

    // Bereinigen

    private static XElement Clean(XElement root)
    {
        // Modelle lassen den Namensraum gern weg oder verschreiben sich darin.
        var given = root.Name.Namespace;
        foreach (var node in root.DescendantsAndSelf().Where(node => node.Name.Namespace == given || node.Name.Namespace == XNamespace.None).ToList())
        {
            node.Name = S + node.Name.LocalName;
        }

        root.Attributes("xmlns").Remove();
        root.Descendants().Where(node => Dropped.Contains(node.Name.LocalName)).Remove();
        root.Descendants().Where(node => node.Name.LocalName == "filter" && node.Descendants().Any(step => Slow.Contains(step.Name.LocalName))).Remove();
        foreach (var node in root.DescendantsAndSelf().ToList())
        {
            foreach (var attribute in node.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).ToList())
            {
                // An leeren Angaben wie clip-path="" scheitert die Bibliothek.
                if (attribute.Value.Length == 0 || attribute.Name.LocalName == "base" || (attribute.Name.LocalName is "href" or "src" && !IsInside(attribute.Value)))
                {
                    attribute.Remove();
                }
                else if (attribute.Name.LocalName != "href" && ForeignUrl().IsMatch(attribute.Value))
                {
                    attribute.Value = ForeignUrl().Replace(attribute.Value, "none");
                }
            }

            if (node.Name.LocalName == "style")
            {
                node.Value = CleanStyles(node.Value);
            }
        }

        Fit(root);
        CheckEffort(root);
        return root;
    }

    /// <summary>Verweise innerhalb des SVG und eingebettete Bilder. Alles andere müsste der Server laden.</summary>
    private static bool IsInside(string address) => address.TrimStart().StartsWith('#') || EmbeddedImage().IsMatch(address);

    private static string CleanStyles(string css)
    {
        // Über Schrägstriche ließe sich "url" verschlüsselt schreiben.
        var clean = ForeignUrl().Replace(Import().Replace(css.Replace("\\", "", StringComparison.Ordinal), ""), "none");
        return clean.Contains("@import", StringComparison.OrdinalIgnoreCase) ? "" : clean;
    }

    /// <summary>Ohne feste Maße gilt der sichtbare Bereich, denn "100 %" von etwas gibt es hier nicht.</summary>
    private static void Fit(XElement root)
    {
        var area = (root.Get("viewBox") ?? "").Split([' ', ',', '\n', '\t'], StringSplitOptions.RemoveEmptyEntries);
        foreach (var (name, index) in new[] { ("width", 2), ("height", 3) })
        {
            var isFixed = root.Get(name) is { } size && FixedSize().IsMatch(size);
            if (!isFixed)
            {
                root.SetAttributeValue(name, area.Length == 4 ? area[index] : null);
            }
        }
    }

    /// <summary>
    /// Zählt die Elemente so, wie sie gezeichnet werden: Was über Verweise mehrfach vorkommt, zählt mehrfach. Wenige
    /// Zeilen können sonst Milliarden Formen beschreiben.
    /// </summary>
    private static void CheckEffort(XElement root)
    {
        var ids = root.DescendantsAndSelf().Where(node => node.Get("id") is not null).DistinctBy(node => node.Get("id")).ToDictionary(node => node.Get("id")!);
        var known = new Dictionary<XElement, long>();
        var open = new HashSet<XElement>();
        if (Count(root) > MaxElements)
        {
            throw new DocumentException("The SVG has too many elements. Simplify it or use a PNG instead.");
        }

        long Count(XElement node)
        {
            if (known.TryGetValue(node, out var total))
            {
                return total;
            }

            if (!open.Add(node))
            {
                throw new DocumentException($"The SVG element '{node.Get("id")}' refers to itself.");
            }

            if (open.Count > 3 * MaxDepth)
            {
                throw new DocumentException("The SVG has too many nested references.");
            }

            total = 1;
            foreach (var child in node.Elements())
            {
                total = Math.Min(total + Count(child), int.MaxValue);
            }

            foreach (var attribute in node.Attributes())
            {
                var targets = attribute.Name.LocalName == "href" ? [attribute.Value.Trim().TrimStart('#')] : OwnUrl().Matches(attribute.Value).Select(match => match.Groups[1].Value);
                foreach (var target in targets)
                {
                    total = Math.Min(total + (ids.TryGetValue(target, out var found) ? Count(found) : 0), int.MaxValue);
                }
            }

            open.Remove(node);
            return known[node] = total;
        }
    }

    // Zeichnen

    /// <summary>Das fertige PNG oder nichts, wenn das Zeichnen zu lange dauert.</summary>
    private static byte[]? Paint(XElement svg)
    {
        using var drawing = new SKSvg();
        drawing.Settings.TypefaceProviders?.Insert(0, new SystemFonts());
        SKPicture? picture;
        try
        {
            picture = drawing.FromSvg(svg.ToString(SaveOptions.DisableFormatting));
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            throw new DocumentException($"The SVG cannot be drawn: {error.Message}", error);
        }

        var area = picture?.CullRect ?? default;
        if (picture is null || !float.IsFinite(area.Width) || !float.IsFinite(area.Height) || area.Width <= 0 || area.Height <= 0)
        {
            throw new DocumentException("The SVG has no size. Add a viewBox such as viewBox=\"0 0 800 400\".");
        }

        var scale = Math.Min(MaxScale, Longest / Math.Max(area.Width, area.Height));
        var size = new SKImageInfo(
            Math.Max(1, (int)Math.Ceiling(area.Width * scale)), Math.Max(1, (int)Math.Ceiling(area.Height * scale)), SKColorType.Rgba8888, SKAlphaType.Premul);
        using var surface = SKSurface.Create(size) ?? throw new DocumentException("The SVG cannot be drawn.");
        surface.Canvas.Clear(SKColors.Transparent);
        // In Streifen, weil sich ein laufender Zeichenbefehl nicht abbrechen lässt.
        var clock = Stopwatch.StartNew();
        for (var top = 0; top < size.Height; top += Stripe)
        {
            if (clock.Elapsed > MaxTime)
            {
                return null;
            }

            using var _ = new SKAutoCanvasRestore(surface.Canvas);
            surface.Canvas.ClipRect(new SKRect(0, top, size.Width, top + Stripe));
            surface.Canvas.Scale(scale);
            surface.Canvas.Translate(-area.Left, -area.Top);
            surface.Canvas.DrawPicture(picture);
        }

        using var pixels = surface.PeekPixels()!;
        if (!pixels.GetPixelSpan<uint>().ContainsAnyExcept(0u))
        {
            throw new DocumentException("The SVG shows nothing. Check positions, sizes and colors, and use plain shapes and text instead of HTML.");
        }

        using var png = pixels.Encode(SKEncodedImageFormat.Png, 100)!;
        return WithResolution(png.ToArray(), 96 * scale);
    }

    /// <summary>Ergänzt im PNG die Auflösung (pHYs), damit das Bild im Dokument so groß wird wie das SVG und nicht wie seine Pixel.</summary>
    private static byte[] WithResolution(byte[] png, double dpi)
    {
        const int Start = 33; // Kennung und Kopf (IHDR) am Anfang jeder PNG-Datei
        var chunk = new byte[21];
        BinaryPrimitives.WriteInt32BigEndian(chunk, 9);
        "pHYs"u8.CopyTo(chunk.AsSpan(4));
        BinaryPrimitives.WriteInt32BigEndian(chunk.AsSpan(8), (int)Math.Round(dpi / 0.0254));
        BinaryPrimitives.WriteInt32BigEndian(chunk.AsSpan(12), (int)Math.Round(dpi / 0.0254));
        chunk[16] = 1;
        BinaryPrimitives.WriteUInt32BigEndian(chunk.AsSpan(17), Checksum(chunk.AsSpan(4, 13)));
        return [.. png.AsSpan(0, Start), .. chunk, .. png.AsSpan(Start)];
    }

    /// <summary>CRC-32, wie PNG sie verlangt.</summary>
    private static uint Checksum(ReadOnlySpan<byte> data)
    {
        var sum = uint.MaxValue;
        foreach (var value in data)
        {
            sum ^= value;
            for (var bit = 0; bit < 8; bit++)
            {
                sum = (sum >> 1) ^ ((sum & 1) * 0xEDB88320u);
            }
        }

        return ~sum;
    }

    [GeneratedRegex(@"^\uFEFF?\s*(<\?xml[^>]*>|<!--.*?-->|<!DOCTYPE[^>\[]*(\[.*?\]\s*)?>|\s)*<(\w+:)?svg[\s>]", RegexOptions.Singleline | RegexOptions.IgnoreCase, 1000)]
    private static partial Regex Start();

    [GeneratedRegex(@"^\s*data:image/(png|jpe?g|gif|webp|bmp);base64,", RegexOptions.IgnoreCase)]
    private static partial Regex EmbeddedImage();

    [GeneratedRegex(@"url\(\s*(?![""']?\s*#)[^)]*\)?", RegexOptions.IgnoreCase)]
    private static partial Regex ForeignUrl();

    [GeneratedRegex(@"url\(\s*[""']?\s*#([^""')\s]+)", RegexOptions.IgnoreCase)]
    private static partial Regex OwnUrl();

    [GeneratedRegex(@"@import[^;]*;?", RegexOptions.IgnoreCase)]
    private static partial Regex Import();

    [GeneratedRegex(@"^\s*[0-9.]+(e[0-9]+)?\s*(px|pt|pc|mm|cm|in)?\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex FixedSize();
}

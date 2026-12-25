using System.Xml.Linq;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Füllt Flächen und zieht Linien, wie es Elemente wie a:solidFill, a:gradFill und a:ln beschreiben.</summary>
internal sealed class Brush(SKCanvas canvas, Package package) : IDisposable
{
    private const float EmuPerPoint = 12_700;

    /// <summary>Bilder werden nur so groß gelesen, wie eine Folie sie höchstens zeigt.</summary>
    private const int LongestImage = 2048;
    private const long MaxImagePixels = 60_000_000;

    private static readonly HashSet<string> Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    private readonly Dictionary<string, (SKImage Image, SKSize Size)?> _images = [];
    private long _pixels;

    public SKCanvas Canvas => canvas;

    /// <summary>Bilder in Formaten, die sich hier nicht zeichnen lassen, z. B. EMF.</summary>
    public SortedSet<string> Unreadable { get; } = [];

    /// <summary>Zum Messen einer Folie braucht es die Bilder nicht. Sie zu laden kostet die meiste Zeit.</summary>
    public bool SkipsPictures { get; init; }

    public void Dispose()
    {
        foreach (var image in _images.Values)
        {
            image?.Image.Dispose();
        }

        _images.Clear();
    }

    /// <summary>Die Füllung in einem Element. Ein Verlauf ohne Farben meint den aus der Formatvorlage und zählt nicht.</summary>
    public static XElement? FillIn(XElement? holder) =>
        holder?.Elements().FirstOrDefault(node => Fills.Contains(node.Name.LocalName) && (node.Name.LocalName != "gradFill" || node.Element(Ns.A + "gsLst") is not null));

    /// <summary>Füllt eine Fläche.</summary>
    /// <param name="path">Die Fläche.</param>
    /// <param name="fill">Element wie a:solidFill.</param>
    /// <param name="area">Bezugsfläche für Verläufe und Bilder.</param>
    /// <param name="theme">Design mit den Farben.</param>
    /// <param name="part">Teil des Pakets, zu dem die Verweise auf Bilder gehören.</param>
    /// <param name="own">Farbe der Form, die das Design mit phClr meint.</param>
    /// <param name="shade">Abstufung einer Teilfläche wie darkenLess.</param>
    public void Fill(SKPath path, XElement? fill, SKRect area, Theme theme, string part, SKColor? own = null, string shade = "norm")
    {
        if (fill?.Name.LocalName == "blipFill")
        {
            using var _ = new SKAutoCanvasRestore(canvas);
            canvas.ClipPath(path, SKClipOperation.Intersect, antialias: true);
            Picture(fill, area, theme, part, own);
            return;
        }

        if (shade == "none" || Paint(fill, area, theme, own, shade) is not { } paint)
        {
            return;
        }

        using (paint)
        {
            canvas.DrawPath(path, paint);
        }
    }

    private static SKPaint? Paint(XElement? fill, SKRect area, Theme theme, SKColor? own, string shade = "norm")
    {
        SKColor Shaded(SKColor color) => shade switch
        {
            "darken" => Mix(color, SKColors.Black, 0.4f),
            "darkenLess" => Mix(color, SKColors.Black, 0.2f),
            "lighten" => Mix(color, SKColors.White, 0.4f),
            "lightenLess" => Mix(color, SKColors.White, 0.2f),
            _ => color,
        };
        switch (fill?.Name.LocalName)
        {
            case "solidFill" when theme.Color(fill, own) is { } color:
                return new SKPaint { Color = Shaded(color), IsAntialias = true };
            case "gradFill" when Stops(fill, theme, own) is { Count: > 0 } stops:
                using (var shader = Gradient(fill, area, [.. stops.Select(stop => Shaded(stop.Color))], [.. stops.Select(stop => stop.Position)]))
                {
                    return new SKPaint { Shader = shader, IsAntialias = true };
                }

            case "pattFill":
                // Muster erscheinen als Mischfarbe. Bei der Größe der Vorschau wären sie ohnehin kaum zu erkennen.
                var name = fill.Get("prst") ?? "";
                var share = name.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(name[3..], out var percent) ? percent / 100f
                    : name.StartsWith("dk", StringComparison.Ordinal) ? 0.5f : 0.25f;
                var (front, back) = (theme.Color(fill.Element(Ns.A + "fgClr"), own) ?? SKColors.Black, theme.Color(fill.Element(Ns.A + "bgClr"), own) ?? SKColors.White);
                return new SKPaint { Color = Shaded(Mix(back, front, share)), IsAntialias = true };
            default:
                return null;
        }
    }

    /// <summary>Eine einzelne Farbe für Text und Linien. Bei Verläufen ist es die erste.</summary>
    public static SKColor? Color(XElement? fill, Theme theme, SKColor? own = null) => fill?.Name.LocalName switch
    {
        "solidFill" => theme.Color(fill, own),
        "gradFill" => Stops(fill, theme, own) is { Count: > 0 } stops ? stops[0].Color : null,
        "pattFill" => theme.Color(fill.Element(Ns.A + "fgClr"), own),
        "noFill" => SKColors.Transparent,
        _ => null,
    };

    public static SKColor Mix(SKColor from, SKColor to, float share)
    {
        byte Part(byte first, byte second) => (byte)(first + ((second - first) * Math.Clamp(share, 0, 1)));
        return new SKColor(Part(from.Red, to.Red), Part(from.Green, to.Green), Part(from.Blue, to.Blue), from.Alpha);
    }

    private static List<(float Position, SKColor Color)> Stops(XElement fill, Theme theme, SKColor? own) =>
    [
        .. (fill.Element(Ns.A + "gsLst")?.Elements() ?? []).Take(100)
            .Select(stop => (Math.Clamp(stop.Int("pos") / 100_000f, 0, 1), theme.Color(stop, own) ?? SKColors.Transparent)).OrderBy(stop => stop.Item1),
    ];

    private static SKShader Gradient(XElement fill, SKRect area, SKColor[] colors, float[] positions)
    {
        var middle = new SKPoint(area.MidX, area.MidY);
        if (fill.Element(Ns.A + "path") is { } path)
        {
            var focus = path.Element(Ns.A + "fillToRect");
            var center = new SKPoint(
                area.Left + (area.Width * (focus.Int("l") + 100_000 - focus.Int("r")) / 200_000f),
                area.Top + (area.Height * (focus.Int("t") + 100_000 - focus.Int("b")) / 200_000f));
            var radius = new[] { new SKPoint(area.Left, area.Top), new SKPoint(area.Right, area.Top), new SKPoint(area.Left, area.Bottom), new SKPoint(area.Right, area.Bottom) }
                .Max(corner => SKPoint.Distance(corner, center));
            return SKShader.CreateRadialGradient(center, Math.Max(radius, 0.01f), colors, positions, SKShaderTileMode.Clamp);
        }

        var (sin, cos) = MathF.SinCos(fill.Element(Ns.A + "lin").Int("ang") / 60_000f * MathF.PI / 180);
        var half = Math.Max(((area.Width * Math.Abs(cos)) + (area.Height * Math.Abs(sin))) / 2, 0.01f);
        var reach = new SKPoint(cos * half, sin * half);
        return SKShader.CreateLinearGradient(middle - reach, middle + reach, colors, positions, SKShaderTileMode.Clamp);
    }

    // Linien

    /// <summary>Eine Linie nach a:ln. Fehlende Angaben kommen aus den weiteren Elementen, z. B. vom Layout oder vom Design.</summary>
    public static SKPaint? Line(IReadOnlyList<XElement> sources, Theme theme, SKColor? own = null)
    {
        var fill = sources.Select(FillIn).FirstOrDefault(node => node is not null);
        if (Color(fill, theme, own) is not { Alpha: > 0 } color)
        {
            return null;
        }

        var width = sources.Select(node => node.Get("w")).FirstOrDefault(text => text is not null) is null ? 0.75f : sources.First(node => node.Get("w") is not null).Long("w") / EmuPerPoint;
        var paint = new SKPaint
        {
            Color = color,
            IsStroke = true,
            // Haarlinien zeigt auch PowerPoint mindestens ein Pixel breit.
            StrokeWidth = Math.Clamp(width, 0.5f, 1000),
            IsAntialias = true,
            StrokeCap = sources.Select(node => node.Get("cap")).FirstOrDefault(text => text is not null) switch { "rnd" => SKStrokeCap.Round, "sq" => SKStrokeCap.Square, _ => SKStrokeCap.Butt },
            StrokeJoin = sources.Any(node => node.Element(Ns.A + "miter") is not null) ? SKStrokeJoin.Miter : SKStrokeJoin.Round,
        };
        var dash = sources.Select(node => node.Element(Ns.A + "prstDash")).FirstOrDefault(node => node is not null)?.Get("val") switch
        {
            "dash" or "sysDash" => [4f, 3],
            "dot" or "sysDot" => [1f, 2],
            "lgDash" => [8f, 3],
            "dashDot" or "sysDashDot" => [4f, 3, 1, 3],
            "lgDashDot" => [8f, 3, 1, 3],
            "lgDashDotDot" or "sysDashDotDot" => [8f, 3, 1, 3, 1, 3],
            _ => (float[]?)null,
        };
        if (dash is not null)
        {
            using var effect = SKPathEffect.CreateDash([.. dash.Select(length => length * paint.StrokeWidth)], 0);
            paint.PathEffect = effect;
        }

        return paint;
    }

    /// <summary>Pfeilspitzen an den Enden einer offenen Linie.</summary>
    public void Arrows(SKPath path, IReadOnlyList<XElement> sources, SKPaint line)
    {
        using var measure = new SKPathMeasure(path);
        foreach (var (name, distance, direction) in new[] { ("headEnd", 0f, -1f), ("tailEnd", measure.Length, 1f) })
        {
            var end = sources.Select(node => node.Element(Ns.A + name)).FirstOrDefault(node => node is not null);
            if (end?.Get("type") is not { } kind || kind == "none" || !measure.GetPositionAndTangent(distance, out var tip, out var tangent))
            {
                continue;
            }

            static float Factor(string? size) => size switch { "sm" => 2, "lg" => 5, _ => 3 };
            var thickness = Math.Max(line.StrokeWidth, 1.5f);
            var (length, half) = (thickness * Factor(end.Get("len")), thickness * Factor(end.Get("w")) / 2);
            using var _ = new SKAutoCanvasRestore(canvas);
            canvas.Translate(tip);
            canvas.RotateRadians(MathF.Atan2(tangent.Y * direction, tangent.X * direction));
            using var builder = new SKPathBuilder();
            switch (kind)
            {
                case "oval":
                    builder.AddOval(new SKRect(-length / 2, -half, length / 2, half));
                    break;
                case "diamond":
                    builder.AddPoly([new(-length / 2, 0), new(0, -half), new(length / 2, 0), new(0, half)]);
                    break;
                case "stealth":
                    builder.AddPoly([new(0, 0), new(-length, -half), new(-length * 0.6f, 0), new(-length, half)]);
                    break;
                case "arrow":
                    builder.AddPoly([new(-length, -half), new(0, 0), new(-length, half)], close: false);
                    break;
                default:
                    builder.AddPoly([new(0, 0), new(-length, -half), new(-length, half)]);
                    break;
            }

            using var shape = builder.Detach();
            using var paint = new SKPaint { Color = line.Color, IsAntialias = true, IsStroke = kind == "arrow", StrokeWidth = line.StrokeWidth };
            canvas.DrawPath(shape, paint);
        }
    }

    // Bilder

    /// <summary>Zeichnet das Bild eines blipFill in eine Fläche.</summary>
    public void Picture(XElement fill, SKRect area, Theme theme, string part, SKColor? own = null)
    {
        var blip = fill.Element(Ns.A + "blip");
        if (SkipsPictures || package.Relation(part, blip?.Get(Ns.R + "embed")) is not { IsExternal: false } relation || !package.Contains(relation.Target))
        {
            return;
        }

        if (Image(relation.Target) is not var (image, natural))
        {
            using var gray = new SKPaint { Color = new SKColor(0xD9, 0xD9, 0xD9) };
            canvas.DrawRect(area, gray);
            return;
        }

        var opacity = blip!.Element(Ns.A + "alphaModFix")?.Int("amt", 100_000) ?? 100_000;
        using var paint = new SKPaint { IsAntialias = true, Color = SKColors.White.WithAlpha((byte)(Math.Clamp(opacity / 100_000f, 0, 1) * 255)) };
        using var tint = Tint(blip, theme, own);
        paint.ColorFilter = tint;
        var smooth = new SKSamplingOptions(SKFilterMode.Linear, SKMipmapMode.Linear);
        var tile = fill.Element(Ns.A + "tile");
        if (tile is not null || (fill.Name.Namespace == Ns.A && fill.Element(Ns.A + "stretch") is null))
        {
            var (scaleX, scaleY) = (Math.Clamp(tile.Int("sx", 100_000) / 100_000f, 0.05f, 20) * natural.Width / image.Width, Math.Clamp(tile.Int("sy", 100_000) / 100_000f, 0.05f, 20) * natural.Height / image.Height);
            var place = SKMatrix.CreateScaleTranslation(scaleX, scaleY, area.Left + (tile.Long("tx") / EmuPerPoint), area.Top + (tile.Long("ty") / EmuPerPoint));
            using var shader = image.ToShader(SKShaderTileMode.Repeat, SKShaderTileMode.Repeat, smooth, place);
            paint.Shader = shader;
            canvas.DrawRect(area, paint);
            return;
        }

        var source = Inset(new SKRect(0, 0, image.Width, image.Height), fill.Element(Ns.A + "srcRect"));
        var target = Inset(area, fill.Element(Ns.A + "stretch")?.Element(Ns.A + "fillRect"));
        if (source.Width > 0 && source.Height > 0)
        {
            using var _ = new SKAutoCanvasRestore(canvas);
            canvas.ClipRect(area);
            canvas.ClipRect(target);
            // Ein Ausschnitt kann über den Rand des Bildes hinausgehen, dann bleibt dort Platz frei.
            var whole = new SKRect(
                target.Left - (source.Left * target.Width / source.Width),
                target.Top - (source.Top * target.Height / source.Height),
                target.Right + ((image.Width - source.Right) * target.Width / source.Width),
                target.Bottom + ((image.Height - source.Bottom) * target.Height / source.Height));
            canvas.DrawImage(image, whole, smooth, paint);
        }
    }

    /// <summary>Färbt ein Bild um. Viele Designs von Office legen so ein Muster in ihrer Farbe hinter die Folien.</summary>
    private static SKColorFilter? Tint(XElement blip, Theme theme, SKColor? own)
    {
        var tones = blip.Element(Ns.A + "duotone")?.Elements().Select(node => theme.Color(new XElement("x", node), own) ?? SKColors.Black).ToList();
        if (tones?.Count != 2 && blip.Element(Ns.A + "grayscl") is null)
        {
            return null;
        }

        var gray = SKColorFilter.CreateColorMatrix([0.3f, 0.59f, 0.11f, 0, 0, 0.3f, 0.59f, 0.11f, 0, 0, 0.3f, 0.59f, 0.11f, 0, 0, 0, 0, 0, 1, 0]);
        if (tones?.Count != 2)
        {
            return gray;
        }

        byte[] same = [.. Enumerable.Range(0, 256).Select(value => (byte)value)];
        byte[] Table(Func<SKColor, byte> part) => [.. Enumerable.Range(0, 256).Select(light => part(Mix(tones[0], tones[1], light / 255f)))];
        using (gray)
        {
            using var colors = SKColorFilter.CreateTable(same, Table(color => color.Red), Table(color => color.Green), Table(color => color.Blue));
            return SKColorFilter.CreateCompose(colors, gray);
        }
    }

    /// <summary>Rückt die Seiten um Anteile in Tausendstel Prozent nach innen.</summary>
    private static SKRect Inset(SKRect area, XElement? sides) => new(
        area.Left + (area.Width * sides.Int("l") / 100_000f),
        area.Top + (area.Height * sides.Int("t") / 100_000f),
        area.Right - (area.Width * sides.Int("r") / 100_000f),
        area.Bottom - (area.Height * sides.Int("b") / 100_000f));

    /// <summary>Ein Bild mit seiner natürlichen Größe in Punkt.</summary>
    private (SKImage Image, SKSize Size)? Image(string part)
    {
        if (_images.TryGetValue(part, out var known))
        {
            return known;
        }

        try
        {
            var data = package.Read(part);
            using var bitmap = PictureConverter.Load(data, LongestImage);
            var size = ImageInfo.TryRead(data) is { } info ? new SKSize(info.WidthEmu / EmuPerPoint, info.HeightEmu / EmuPerPoint) : new SKSize(bitmap.Width * 0.75f, bitmap.Height * 0.75f);
            if (_pixels > MaxImagePixels)
            {
                Dispose();
                _pixels = 0;
            }

            _pixels += (long)bitmap.Width * bitmap.Height;
            return _images[part] = (SKImage.FromBitmap(bitmap), size);
        }
        catch (DocumentException)
        {
            Unreadable.Add(Path.GetFileName(part));
            return _images[part] = null;
        }
    }
}

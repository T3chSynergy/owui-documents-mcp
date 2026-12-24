using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Farben, Schriften und vorbereitete Füllungen eines Designs.</summary>
/// <param name="part">Teil des Pakets mit dem Design. Bilder in seinen Füllungen gehören zu ihm.</param>
/// <param name="root">Das Element a:theme.</param>
/// <param name="map">Zuordnung wie bg1 → lt1 aus Master oder Layout.</param>
internal sealed class Theme(string part, XElement? root, XElement? map)
{
    private static readonly HashSet<string> Kinds = ["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"];

    /// <summary>Diagramme aus einer anderen Präsentation bringen deren Farben ohne diese Zwischenstufe mit.</summary>
    private readonly XElement? _elements = root?.Element(Ns.A + "themeElements") ?? root;

    public string Part => part;

    private XElement? Formats => _elements?.Element(Ns.A + "fmtScheme");

    /// <summary>Füllung nach Nummer. Ab 1001 zählen die Hintergründe.</summary>
    public XElement? Fill(int number) => number > 1000
        ? Formats?.Element(Ns.A + "bgFillStyleLst")?.Elements().ElementAtOrDefault(number - 1001)
        : Formats?.Element(Ns.A + "fillStyleLst")?.Elements().ElementAtOrDefault(number - 1);

    public XElement? Line(int number) => Formats?.Element(Ns.A + "lnStyleLst")?.Elements().ElementAtOrDefault(number - 1);

    public XElement? Effects(int number) =>
        Formats?.Element(Ns.A + "effectStyleLst")?.Elements().ElementAtOrDefault(number - 1)?.Element(Ns.A + "effectLst");

    /// <summary>Schriftname. "+mj-lt" steht für die Schrift der Überschriften, "+mn-lt" für die des Textes.</summary>
    public string? Font(string? name)
    {
        if (name is null || !name.StartsWith('+'))
        {
            return string.IsNullOrWhiteSpace(name) ? null : name;
        }

        var set = _elements?.Element(Ns.A + "fontScheme")?.Element(Ns.A + (name.StartsWith("+mj", StringComparison.Ordinal) ? "majorFont" : "minorFont"));
        var script = name[^2..] switch { "ea" => "ea", "cs" => "cs", _ => "latin" };
        return set?.Element(Ns.A + script)?.Get("typeface") is { Length: > 0 } found ? found : null;
    }

    /// <summary>Die Farbe, die in einem Element wie a:solidFill steht.</summary>
    /// <param name="holder">Das Element mit der Farbe.</param>
    /// <param name="own">Farbe der Form, die das Design mit phClr meint.</param>
    public SKColor? Color(XElement? holder, SKColor? own = null)
    {
        var node = holder?.Elements().FirstOrDefault(child => Kinds.Contains(child.Name.LocalName));
        var value = node?.Get("val") ?? "";
        SKColor? color = node?.Name.LocalName switch
        {
            "srgbClr" => Hex(value),
            "schemeClr" => value == "phClr" ? own ?? SKColors.Black : Named(value),
            "sysClr" => Hex(node.Get("lastClr")) ?? (value.StartsWith("window", StringComparison.Ordinal) && value != "windowText" ? SKColors.White : SKColors.Black),
            "prstClr" => Preset(value),
            "scrgbClr" => (SKColor)new SKColorF(FromLinear(Share(node, "r")), FromLinear(Share(node, "g")), FromLinear(Share(node, "b"))),
            "hslClr" => (SKColor)SKColorF.FromHsl(node.Int("hue") / 60_000f, Share(node, "sat") * 100, Share(node, "lum") * 100),
            _ => null,
        };
        return color is { } found ? node!.Elements().Aggregate(found, Change) : null;
    }

    /// <summary>Farbe nach ihrem Namen im Design, z. B. accent1 oder bg1.</summary>
    public SKColor Named(string name)
    {
        var target = map?.Attributes().FirstOrDefault(entry => entry.Name.LocalName == name)?.Value ?? name switch { "bg1" => "lt1", "tx1" => "dk1", "bg2" => "lt2", "tx2" => "dk2", _ => name };
        var holder = _elements?.Element(Ns.A + "clrScheme")?.Elements().FirstOrDefault(node => node.Name.LocalName == target);
        return holder?.Elements().Any(child => child.Name.LocalName == "schemeClr") == false && Color(holder) is { } color
            ? color
            : target.StartsWith("lt", StringComparison.Ordinal) ? SKColors.White : SKColors.Black;
    }

    private static SKColor? Hex(string? text) =>
        text?.Length == 6 && uint.TryParse(text, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb) ? new SKColor(0xFF000000 | rgb) : null;

    private static SKColor? Preset(string name)
    {
        var known = System.Drawing.Color.FromName(name.Replace("dk", "dark", StringComparison.Ordinal)
            .Replace("lt", "light", StringComparison.Ordinal).Replace("med", "medium", StringComparison.Ordinal).Replace("mediumium", "medium", StringComparison.Ordinal));
        return known.IsKnownColor ? new SKColor(known.R, known.G, known.B) : null;
    }

    /// <summary>Anteil in Tausendstel Prozent, z. B. 75000 für 0,75.</summary>
    private static float Share(XElement node, string name = "val") => Math.Clamp(node.Long(name) / 100_000f, -10, 10);

    /// <summary>Wendet eine Änderung wie "20 % heller" an.</summary>
    private static SKColor Change(SKColor color, XElement step)
    {
        var value = Share(step);
        switch (step.Name.LocalName)
        {
            case "alpha":
                return color.WithAlpha(Byte(value));
            case "alphaMod":
                return color.WithAlpha(Byte(color.Alpha / 255f * value));
            case "alphaOff":
                return color.WithAlpha(Byte((color.Alpha / 255f) + value));
            case "shade":
                return Each(color, part => part * value);
            case "tint":
                return Each(color, part => (part * value) + 1 - value);
            case "gray":
                var gray = Byte(((0.3f * color.Red) + (0.59f * color.Green) + (0.11f * color.Blue)) / 255);
                return new SKColor(gray, gray, gray, color.Alpha);
            case "inv":
                return new SKColor((byte)~color.Red, (byte)~color.Green, (byte)~color.Blue, color.Alpha);
        }

        ((SKColorF)color).ToHsl(out var hue, out var saturation, out var light);
        (hue, saturation, light) = step.Name.LocalName switch
        {
            "lum" => (hue, saturation, value * 100),
            "lumMod" => (hue, saturation, light * value),
            "lumOff" => (hue, saturation, light + (value * 100)),
            "sat" => (hue, value * 100, light),
            "satMod" => (hue, saturation * value, light),
            "satOff" => (hue, saturation + (value * 100), light),
            "hue" => (step.Int("val") / 60_000f, saturation, light),
            "hueMod" => (hue * value, saturation, light),
            "hueOff" => (hue + (step.Int("val") / 60_000f), saturation, light),
            "comp" => (hue + 180, saturation, light),
            _ => (hue, saturation, light),
        };
        return ((SKColor)SKColorF.FromHsl(((hue % 360) + 360) % 360, Math.Clamp(saturation, 0, 100), Math.Clamp(light, 0, 100))).WithAlpha(color.Alpha);
    }

    /// <summary>Tönen und Abdunkeln rechnen mit der Lichtmenge und nicht mit den gespeicherten Farbwerten.</summary>
    private static SKColor Each(SKColor color, Func<float, float> change)
    {
        byte Apply(byte part) => Byte(FromLinear(change(part <= 10 ? part / 255f / 12.92f : MathF.Pow(((part / 255f) + 0.055f) / 1.055f, 2.4f))));
        return new SKColor(Apply(color.Red), Apply(color.Green), Apply(color.Blue), color.Alpha);
    }

    private static float FromLinear(float part) => part <= 0.0031308f ? Math.Max(part, 0) * 12.92f : (1.055f * MathF.Pow(Math.Min(part, 1), 1 / 2.4f)) - 0.055f;

    private static byte Byte(float part) => (byte)Math.Round(Math.Clamp(part, 0, 1) * 255);
}

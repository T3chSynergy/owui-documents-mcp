using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>
/// Schriften des Servers. Fehlt eine, springt eine ähnliche ein. Dann laufen Zeilen etwas anders als in PowerPoint, und
/// das erfährt das Modell über <see cref="Missing"/>.
/// </summary>
internal sealed class FontBook : IDisposable
{
    private static readonly string[] Substitutes = ["Segoe UI", "Arial", "Liberation Sans", "DejaVu Sans"];

    /// <summary>Häufige Aufzählungszeichen aus Symbolschriften, falls es die Schrift hier nicht gibt.</summary>
    private static readonly Dictionary<char, string> Symbols = new()
    {
        ['§'] = "▪",
        ['ü'] = "✓",
        ['Ø'] = "➢",
        ['q'] = "❑",
        ['v'] = "❖",
        ['l'] = "●",
        ['n'] = "■",
        ['à'] = "→",
        ['o'] = "o",
        ['·'] = "•",
        ['\u009F'] = "•",
    };

    /// <summary>
    /// Schnitte, die Office im Namen der Schrift nennt, etwa „Calibri Light“ oder „Arial Narrow“. Windows führt sie
    /// als Schnitte der Familien Calibri und Arial und findet sie unter dem zusammengesetzten Namen nicht.
    /// </summary>
    private static readonly (string Word, int Weight, int Width)[] Cuts =
    [
        ("Thin", 100, 0), ("ExtraLight", 200, 0), ("UltraLight", 200, 0), ("Light", 300, 0), ("Semilight", 350, 0),
        ("Medium", 500, 0), ("Semibold", 600, 0), ("Demibold", 600, 0), ("Demi", 600, 0), ("ExtraBold", 800, 0),
        ("UltraBold", 800, 0), ("Black", 900, 0), ("Heavy", 900, 0),
        ("ExtraCondensed", 0, 2), ("Condensed", 0, 3), ("Cond", 0, 3), ("Narrow", 0, 3), ("SemiCondensed", 0, 4),
        ("Expanded", 0, 7), ("Extended", 0, 7),
    ];

    private readonly Dictionary<(string Name, bool Bold, bool Italic), SKTypeface?> _faces = [];
    private readonly Dictionary<(SKTypeface Face, float Size), SKFont> _fonts = [];
    private readonly Dictionary<(int Letter, bool Bold), SKTypeface?> _helpers = [];

    public SortedSet<string> Missing { get; } = new(StringComparer.OrdinalIgnoreCase);

    public void Dispose()
    {
        // Die Schriftarten selbst teilen sich alle Aufrufe, sie bleiben deshalb bestehen.
        foreach (var font in _fonts.Values)
        {
            font.Dispose();
        }
    }

    public SKTypeface Face(string name, bool bold, bool italic)
    {
        if (Find(name, bold, italic) is { } face)
        {
            return face;
        }

        Missing.Add(name);
        return Substitutes.Select(other => Find(other, bold, italic)).FirstOrDefault(other => other is not null) ?? SKTypeface.Default;
    }

    public SKFont Font(SKTypeface face, float size)
    {
        if (!_fonts.TryGetValue((face, size), out var font))
        {
            _fonts[(face, size)] = font = new SKFont(face, size) { Edging = SKFontEdging.Antialias, Subpixel = true, Hinting = SKFontHinting.None, LinearMetrics = true };
        }

        return font;
    }

    /// <summary>Teilt Text dort, wo die Schrift ein Zeichen nicht hat und eine andere einspringen muss.</summary>
    public IEnumerable<(string Text, SKTypeface Face)> Split(string text, SKTypeface face, bool bold)
    {
        var letters = Font(face, 10);
        if (letters.ContainsGlyphs(text))
        {
            yield return (text, face);
            yield break;
        }

        var start = 0;
        var current = face;
        for (var index = 0; index < text.Length;)
        {
            var letter = char.IsSurrogatePair(text, index) ? char.ConvertToUtf32(text, index) : text[index];
            var next = letters.ContainsGlyph(letter) ? face : Helper(letter, bold) ?? face;
            if (next != current && index > start)
            {
                yield return (text[start..index], current);
                start = index;
            }

            current = next;
            index += letter > char.MaxValue ? 2 : 1;
        }

        yield return (text[start..], current);
    }

    /// <summary>Zeichen einer Symbolschrift wie Wingdings, notfalls ein ähnliches aus einer normalen Schrift.</summary>
    public (string Text, string Font) Symbol(string text, string font)
    {
        if (text.Length != 1 || !(font.StartsWith("Wingdings", StringComparison.OrdinalIgnoreCase) || font.Equals("Symbol", StringComparison.OrdinalIgnoreCase)))
        {
            return (text, font);
        }

        // Symbolschriften legen ihre Zeichen in einen eigenen Bereich ab F000.
        var letter = text[0] == 'Ÿ' ? '\u009F' : (char)(text[0] & 0xFF);
        if (Find(font, bold: false, italic: false) is { } face && Font(face, 10).ContainsGlyph(letter + 0xF000))
        {
            return (((char)(letter + 0xF000)).ToString(), font);
        }

        return (Symbols.GetValueOrDefault(letter, "•"), Substitutes[1]);
    }

    /// <summary>Trennt den Schnitt vom Namen: „Calibri Light“ ist die Familie Calibri mit Strichstärke 300.</summary>
    internal static (string Family, int? Weight, int? Width) Split(string name)
    {
        var family = name.Trim();
        int? weight = null;
        int? width = null;
        while (true)
        {
            var cut = Cuts.FirstOrDefault(cut =>
                family.Length > cut.Word.Length + 1 && family[^(cut.Word.Length + 1)] == ' ' && family.EndsWith(cut.Word, StringComparison.OrdinalIgnoreCase)
                && (cut.Weight > 0 ? weight is null : width is null));
            if (cut.Word is null)
            {
                return (family, weight, width);
            }

            family = family[..^(cut.Word.Length + 1)].TrimEnd();
            weight = cut.Weight > 0 ? cut.Weight : weight;
            width = cut.Width > 0 ? cut.Width : width;
        }
    }

    private SKTypeface? Find(string name, bool bold, bool italic)
    {
        if (!_faces.TryGetValue((name, bold, italic), out var face))
        {
            var slant = italic ? SKFontStyleSlant.Italic : SKFontStyleSlant.Upright;
            var style = new SKFontStyle(bold ? SKFontStyleWeight.Bold : SKFontStyleWeight.Normal, SKFontStyleWidth.Normal, slant);
            _faces[(name, bold, italic)] = face = SKFontManager.Default.MatchFamily(name, style) ?? Cut(name, bold, slant);
        }

        return face;
    }

    /// <summary>
    /// Sucht eine Schrift, deren Name den Schnitt enthält, in ihrer Familie. Hat die Familie genau diesen Schnitt nicht,
    /// gilt die Schrift als fehlend: Der nächstbeste Schnitt wäre anders breit, ohne dass das Modell davon erfährt.
    /// </summary>
    private static SKTypeface? Cut(string name, bool bold, SKFontStyleSlant slant)
    {
        var (family, weight, width) = Split(name);
        if (weight is null && width is null)
        {
            return null;
        }

        // Fett gibt es von einem leichten Schnitt nicht, dann gilt das Fett der Familie. Ein Schnitt, der schon fetter
        // ist, bleibt.
        var heavy = (int)SKFontStyleWeight.Bold;
        var wanted = bold ? Math.Max(weight ?? heavy, heavy) : weight ?? (int)SKFontStyleWeight.Normal;
        var face = SKFontManager.Default.MatchFamily(family, new SKFontStyle(wanted, width ?? (int)SKFontStyleWidth.Normal, slant));
        var found = face is not null && (width is null || face.FontWidth == width) && (weight is null || (bold && weight < heavy) || face.FontWeight == weight);
        return found ? face : null;
    }

    private SKTypeface? Helper(int letter, bool bold)
    {
        if (!_helpers.TryGetValue((letter, bold), out var face))
        {
            _helpers[(letter, bold)] = face = SKFontManager.Default.MatchCharacter(null, bold ? SKFontStyle.Bold : SKFontStyle.Normal, null, letter);
        }

        return face;
    }
}

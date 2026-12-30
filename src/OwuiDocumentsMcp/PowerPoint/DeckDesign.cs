using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using OwuiDocumentsMcp.Tools;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Ändert Farben und Schriften im Design einer Präsentation. Alles, was sich auf das Design bezieht, wechselt damit von
/// selbst: Überschriften, Formen, Tabellen und Diagramme. Fest eingetragene Farben nennt der Server dem Modell.
/// </summary>
internal sealed class DeckDesign(PresentationEditor editor)
{
    private const int MaxListed = 12;

    /// <summary>Ab diesem Kontrast ist großer Text wie eine Überschrift lesbar.</summary>
    private const double Readable = 3;

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    /// <summary>Zusätze, mit denen Schriften einer Familie ihre Strichstärke nennen, etwa "Open Sans SemiBold".</summary>
    private static readonly HashSet<string> Weights = new(StringComparer.OrdinalIgnoreCase)
    {
        "Thin", "ExtraLight", "Light", "Regular", "Medium", "SemiBold", "DemiBold", "Bold", "ExtraBold", "Black", "Heavy",
    };

    private readonly Presentation _deck = editor.Deck;

    private Package Package => _deck.Package;

    private List<string> Masters => [.. _deck.Layouts.Select(layout => layout.Master).Distinct()];

    /// <param name="input">Die neuen Farben und Schriften.</param>
    public void Apply(DesignInput input)
    {
        var colors = new Dictionary<string, string>();
        foreach (var (name, value) in input.Colors ?? [])
        {
            var slot = DeckColor.Slot(name) ?? throw new DocumentException($"design.colors: there is no color '{name}'. Use: {string.Join(", ", DeckColor.DesignNames)}.");
            colors[slot] = ColorNames.Hex(value) ?? throw new DocumentException($"design.colors.{name}: '{value}' is not a color. Use hex such as 'C00000'.");
        }

        // Vor den neuen Namen, damit sich alte Namen im Aufruf auf die Datei beziehen, wie das Modell sie gelesen hat.
        ReplaceColors(input.ReplaceColors ?? [], isStrict: colors.Count == 0);
        ReplaceFonts(input.ReplaceFonts ?? [], isStrict: Clean(input.HeadingFont) is null && Clean(input.BodyFont) is null);
        foreach (var master in Masters)
        {
            if (Package.Related(master, "theme").FirstOrDefault() is not { } part || Package.Tree(part).Element(A + "themeElements") is not { } theme)
            {
                throw new DocumentException("The design of this presentation cannot be changed, it has no theme.");
            }

            if (colors.Count > 0)
            {
                Recolor(master, theme, colors);
            }
        }

        SetFonts(Clean(input.HeadingFont), Clean(input.BodyFont));
        if (colors.Count > 0)
        {
            ReportFixed();
        }

        static string? Clean(string? font) => string.IsNullOrWhiteSpace(font) ? null : font.Trim();
    }

    // Farben

    /// <summary>Das Design, wie es für einen Master, ein Layout oder eine Folie gilt.</summary>
    public Theme ThemeOf(string part) => ThemeOf(_deck, part);

    private static Theme ThemeOf(Presentation deck, string part)
    {
        var layout = deck.Layouts.FirstOrDefault(layout => layout.Part == part) ?? deck.LayoutOf(part);
        var master = layout?.Master ?? part;
        var theme = deck.Package.Related(master, "theme").FirstOrDefault();
        return new Theme(theme ?? master, theme is null ? null : deck.Package.Tree(theme), MapOf(deck, part, layout));
    }

    private static XElement? Override(XElement root) => root.Element(P + "clrMapOvr")?.Element(A + "overrideClrMapping");

    private static XElement? MapOf(Presentation deck, string part, Layout? layout) =>
        Override(deck.Package.Tree(part)) ?? (layout is null ? null : Override(layout.Root)) ?? deck.Package.Tree(layout?.Master ?? part).Element(P + "clrMap");

    private void Recolor(string master, XElement theme, Dictionary<string, string> colors)
    {
        var scheme = theme.Element(A + "clrScheme")!;
        var map = Package.Tree(master).Element(P + "clrMap")!;
        var before = ThemeOf(master);
        SKColor New(string slot) => colors.TryGetValue(slot, out var hex) ? SKColor.Parse(hex) : before.Named(slot);

        var (back, text) = (New("bg1"), New("tx1"));
        if (colors.ContainsKey("bg1") && !colors.ContainsKey("tx1") && DeckColor.Contrast(back, text) < 4.5)
        {
            text = DeckColor.Contrast(back, SKColors.White) > DeckColor.Contrast(back, SKColors.Black) ? SKColors.White : SKColors.Black;
            editor.Notes.Add($"The text color of the design became {DeckColor.Hex(text)}, because the old one is hard to read on the new background.");
        }
        else if (DeckColor.Contrast(back, text) < 4.5)
        {
            editor.Warnings.Add($"Text {DeckColor.Hex(text)} is hard to read on the background {DeckColor.Hex(back)}. Pass other design.colors for text or background.");
        }

        // Office hält eine dunkle und eine helle Farbe bereit und ordnet beide zu. Ein dunkles Design tauscht nur die
        // Zuordnung. So bleiben Tabellen lesbar, deren Formatvorlagen die dunkle Farbe auch auf hellen Zellen verwenden.
        var isDark = DeckColor.Light(back) < DeckColor.Light(text);
        if ((colors.ContainsKey("bg1") || colors.ContainsKey("tx1")) && isDark != (Target(map, "bg1") is "dk1" or "dk2"))
        {
            Swap(map);
            // Titelfolien stehen oft hell auf der dunklen Textfarbe. Sie sollen im dunklen Design nicht als einzige hell werden.
            foreach (var part in _deck.Layouts.Where(layout => layout.Master == master).Select(layout => layout.Part).Concat(_deck.Slides.Where(slide => _deck.LayoutOf(slide)?.Master == master)))
            {
                var root = Package.Tree(part);
                if (Override(root) is null && root.Element(P + "cSld")?.Element(P + "bg") is { } own && own.Descendants(A + "schemeClr").Any(node => node.Get("val") is "tx1" or "tx2"))
                {
                    own.Descendants(A + "schemeClr").ToList().ForEach(node => node.Set("val", node.Get("val") switch { "tx1" => "bg1", "tx2" => "bg2", var name => name }));
                    Straighten(root);
                }
            }
        }

        // Nach dem Tausch, weil die zweiten Farben dann andere sind. Überschriften stehen oft in der zweiten Textfarbe.
        var after = ThemeOf(master);
        if (!colors.ContainsKey("tx2") && DeckColor.Contrast(back, after.Named("tx2")) < Readable)
        {
            colors = new(colors) { ["tx2"] = DeckColor.Hex(text) };
        }

        if (colors.ContainsKey("bg1") && !colors.ContainsKey("bg2"))
        {
            // Sonst stünden Titelfolien und Flächen weiter in der alten zweiten Hintergrundfarbe, etwa blau in einem braunen Design.
            colors = new(colors) { ["bg2"] = DeckColor.Hex(Brush.Mix(back, text, 0.1f)) };
        }

        Set(scheme, Target(map, "bg1"), DeckColor.Hex(back), isGiven: colors.ContainsKey("bg1"));
        Set(scheme, Target(map, "tx1"), DeckColor.Hex(text), isGiven: colors.ContainsKey("bg1") || colors.ContainsKey("tx1"));
        foreach (var (slot, hex) in colors.Where(entry => entry.Key is not ("bg1" or "tx1")))
        {
            Set(scheme, Target(map, slot), hex, isGiven: true);
        }

        scheme.Set("name", "Design");
    }

    private static string Target(XElement map, string slot) => map.Get(slot) ?? slot;

    private static void Set(XElement scheme, string name, string hex, bool isGiven)
    {
        if (isGiven && scheme.Element(A + name) is { } holder)
        {
            holder.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", hex)));
        }
    }

    /// <summary>Vertauscht helle und dunkle Farben von Text und Hintergrund, wie es die dunklen Varianten in PowerPoint tun.</summary>
    private static void Swap(XElement map)
    {
        foreach (var (back, text) in new[] { ("bg1", "tx1"), ("bg2", "tx2") })
        {
            var (first, second) = (map.Get(back), map.Get(text));
            map.Set(back, second);
            map.Set(text, first);
        }
    }

    /// <summary>
    /// Ein Layout mit eigenem, umgekehrtem Hintergrund schreibt in der Hintergrundfarbe des Designs. Verliert es ihn,
    /// gehört sein Text in die Textfarbe.
    /// </summary>
    public static void Straighten(XElement root) =>
        root.Descendants(P + "txBody").Descendants(A + "schemeClr").ToList().ForEach(node => node.Set("val", node.Get("val") switch { "bg1" => "tx1", "bg2" => "tx2", var name => name }));

    /// <summary>Lässt für eine Folie oder ein Layout wieder die Zuordnung der Farben gelten, die der Master vorgibt.</summary>
    /// <returns>Ob es eine eigene gab.</returns>
    public static bool DropOverride(XElement root)
    {
        if (Override(root) is not { } own)
        {
            return false;
        }

        own.ReplaceWith(new XElement(A + "masterClrMapping"));
        return true;
    }

    /// <summary>
    /// Sorgt dafür, dass Text in den Farben des Designs auf einem neuen Hintergrund lesbar bleibt: Ist er zu dunkel oder
    /// zu hell dafür, tauschen auf dieser Folie oder in diesem Master Text- und Hintergrundfarbe die Rollen.
    /// </summary>
    /// <param name="part">Folie oder Master.</param>
    /// <param name="back">Die mittlere Farbe des Hintergrunds.</param>
    /// <param name="label">Wie Meldungen die Stelle nennen.</param>
    /// <param name="isChosen">Ob das Modell die Textfarbe im selben Aufruf selbst festgelegt hat.</param>
    public void KeepReadable(string part, SKColor back, string label, bool isChosen = false)
    {
        var theme = ThemeOf(part);
        var (text, reverse) = (theme.Named("tx1"), theme.Named("bg1"));
        var (now, other) = (DeckColor.Contrast(back, text), DeckColor.Contrast(back, reverse));
        if (now >= Readable)
        {
            return;
        }

        var number = _deck.Slides.ToList().IndexOf(part) + 1;
        if (number > 0 && other > now)
        {
            // Eine Folie zeigt selbst, ob der Tausch hilft: Auf einer Titelfolie ist der Text vielleicht schon hell.
            var before = Unreadable(number);
            Reverse(part);
            if (Unreadable(number) <= before)
            {
                ReportReverse(label, reverse, text);
            }
            else
            {
                Reverse(part);
            }

            return;
        }

        if (isChosen || other <= now)
        {
            editor.Warnings.Add($"{label}: the text color {DeckColor.Hex(text)} of the design is hard to read on this background.");
            return;
        }

        Reverse(part);
        ReportReverse(label, reverse, text);
    }

    private int Unreadable(int slide)
    {
        try
        {
            using var painter = new SlidePainter(_deck);
            return painter.Unreadable(slide).Count;
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            return 0; // Lässt sich die Folie nicht zeichnen, entscheidet die Farbe allein.
        }
    }

    private void ReportReverse(string label, SKColor now, SKColor before) =>
        editor.Notes.Add($"{label}: text in design colors became {(DeckColor.Light(now) > DeckColor.Light(before) ? "light" : "dark")}, so it stays readable on the new background.");

    /// <summary>Tauscht auf einer Folie oder in einem Master die Rollen von Text- und Hintergrundfarbe. Ein zweites Mal macht das rückgängig.</summary>
    private void Reverse(string part)
    {
        var root = Package.Tree(part);
        if (root.Element(P + "clrMap") is { } map)
        {
            Swap(map);
            return;
        }

        var own = new XElement(A + "overrideClrMapping", MapOf(_deck, part, _deck.LayoutOf(part))!.Attributes().Where(entry => !entry.IsNamespaceDeclaration));
        Swap(own);
        root.Elements(P + "clrMapOvr").Remove();
        // Gleicht die Zuordnung danach der des Layouts, braucht die Folie keine eigene.
        root.Element(P + "cSld")!.AddAfterSelf(new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));
        if (MapOf(_deck, part, _deck.LayoutOf(part)) is not { } inherited || own.Attributes().Any(entry => inherited.Get(entry.Name) != entry.Value))
        {
            root.Element(P + "clrMapOvr")!.ReplaceNodes(own);
        }
    }

    // Schriften

    private static string Family(string font) =>
        string.Join(' ', font.Split(' ', StringSplitOptions.RemoveEmptyEntries).Reverse().SkipWhile(Weights.Contains).Reverse());

    /// <summary>Setzt die Schriften des Designs. Text, der die alten fest eingetragen hat, bekommt sie auch.</summary>
    private void SetFonts(string? heading, string? body)
    {
        if (heading is null && body is null)
        {
            return;
        }

        var (oldHeadings, oldBodies) = (new HashSet<string>(StringComparer.OrdinalIgnoreCase), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var scheme in Masters.SelectMany(master => Package.Related(master, "theme")).Select(part => Package.Tree(part).Element(A + "themeElements")?.Element(A + "fontScheme")).OfType<XElement>())
        {
            foreach (var (name, font, old) in new[] { ("majorFont", heading, oldHeadings), ("minorFont", body, oldBodies) })
            {
                if (scheme.Element(A + name)?.Element(A + "latin") is not { } latin)
                {
                    continue;
                }

                old.Add(latin.Get("typeface") ?? "");
                if (font is not null)
                {
                    latin.ReplaceAttributes(new XAttribute("typeface", font));
                }
            }

            scheme.Set("name", "Design");
        }

        var bodies = oldBodies.Select(Family).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var headings = oldHeadings.Select(Family).Except(bodies, StringComparer.OrdinalIgnoreCase).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var others = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        foreach (var (node, place) in Fonts())
        {
            var font = node.Get("typeface")!;
            var isHeading = (oldHeadings.Contains(font) && !oldBodies.Contains(font)) || headings.Contains(Family(font));
            if (isHeading || bodies.Contains(Family(font)))
            {
                if ((isHeading ? heading : body) is not null)
                {
                    node.ReplaceAttributes(new XAttribute("typeface", isHeading ? "+mj-lt" : "+mn-lt"));
                }
            }
            else
            {
                Remember(others, font, place);
            }
        }

        if (others.Count > 0)
        {
            editor.Notes.Add($"These fonts are set directly and stay: {List(others)}. Change them with design.replace_fonts if they do not fit.");
        }
    }

    private void ReplaceFonts(Dictionary<string, string> fonts, bool isStrict)
    {
        foreach (var (old, now) in fonts)
        {
            var found = Fonts().Where(entry => entry.Node.Get("typeface")!.Equals(old.Trim(), StringComparison.OrdinalIgnoreCase)).ToList();
            if (found.Count == 0 && !isStrict)
            {
                editor.Notes.Add($"design.replace_fonts: no text sets the font '{old}' directly. Fonts of the design change with heading_font and body_font.");
                continue;
            }

            if (found.Count == 0)
            {
                var known = Fonts().Select(entry => entry.Node.Get("typeface")!).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                throw new DocumentException($"design.replace_fonts: no text sets the font '{old}' directly. "
                    + (known.Count == 0 ? "All fonts come from the design, use heading_font and body_font." : $"There are: {string.Join(", ", known)}. For the fonts of the design use heading_font and body_font."));
            }

            found.ForEach(entry => entry.Node.ReplaceAttributes(new XAttribute("typeface", FontName(now))));
        }
    }

    /// <summary>Der Wert für typeface. "heading" und "body" stehen für die Schriften des Designs.</summary>
    public static string FontName(string font) => font.Trim() switch { var name when name.Equals("heading", StringComparison.OrdinalIgnoreCase) => "+mj-lt", var name when name.Equals("body", StringComparison.OrdinalIgnoreCase) => "+mn-lt", var name => name };

    /// <summary>Schriften, die direkt am Text stehen, mit ihrer Stelle.</summary>
    private IEnumerable<(XElement Node, string Place)> Fonts() =>
        Parts().SelectMany(entry => Package.Tree(entry.Part).Descendants(A + "latin").Where(node => node.Get("typeface") is { Length: > 0 } font && font[0] != '+').ToList().Select(node => (node, entry.Place)));

    // Fest eingetragene Farben

    /// <param name="colors">Alte und neue Farben.</param>
    /// <param name="isStrict">Ob eine Farbe, die es nicht gibt, ein Fehler ist. Zusammen mit neuen Designfarben nennt das Modell oft auch die alten des Designs, die wechseln ohnehin.</param>
    private void ReplaceColors(Dictionary<string, string> colors, bool isStrict)
    {
        var missing = new List<string>();
        // Erst alles suchen, dann ändern: So lassen sich zwei Farben auch vertauschen.
        var changes = new List<(XElement Node, XElement Now)>();
        foreach (var (old, now) in colors)
        {
            var hex = ColorNames.Hex(old) ?? throw new DocumentException($"design.replace_colors: '{old}' is not a color. Use hex such as 'C00000'.");
            var found = Fixed().Where(entry => entry.Node.Get("val")!.Equals(hex, StringComparison.OrdinalIgnoreCase)).ToList();
            if (found.Count == 0 && !isStrict)
            {
                missing.Add(hex);
                continue;
            }

            if (found.Count == 0)
            {
                throw new DocumentException($"design.replace_colors: nothing has the fixed color {hex}. "
                    + (Listed() is { Length: > 0 } known ? $"There are: {known}. " : "There are no fixed colors. ") + "Colors of the design change with design.colors.");
            }

            changes.AddRange(found.Select(entry => (entry.Node, DeckColor.Element(now, $"design.replace_colors.{old}"))));
        }

        if (missing.Count > 0)
        {
            editor.Notes.Add($"design.replace_colors: nothing sets {string.Join(", ", missing)} directly. Colors of the design change with design.colors.");
        }

        foreach (var (node, now) in changes)
        {
            now.Add(node.Elements()); // Etwa die Durchsichtigkeit.
            node.ReplaceWith(now);
        }
    }

    private IEnumerable<(XElement Node, string Place)> Fixed() =>
        Parts().SelectMany(entry => Package.Tree(entry.Part).Descendants(A + "srgbClr")
            .Where(node => node.Get("val") is { Length: 6 } && !node.Ancestors().Any(parent => parent.Name.LocalName is "effectLst" or "extLst" or "clrChange")).ToList().Select(node => (node, NameOf(node) + entry.Place)));

    /// <summary>Der Name der Form gehört dazu, an ihm erkennt das Modell etwa ein Logo.</summary>
    private static string NameOf(XElement node) =>
        node.Ancestors().FirstOrDefault(parent => parent.Name == P + "sp" || parent.Name == P + "cxnSp" || parent.Name == P + "pic") is { } shape
        && shape.Elements().First().Element(P + "cNvPr")?.Get("name") is { Length: > 0 } name ? $"\"{name}\" in " : "";

    private string Listed()
    {
        var found = new Dictionary<string, List<string>>();
        foreach (var (node, place) in Fixed())
        {
            Remember(found, node.Get("val")!.ToUpperInvariant(), place);
        }

        return List(found);
    }

    private void ReportFixed()
    {
        if (Listed() is { Length: > 0 } list)
        {
            editor.Notes.Add($"These fixed colors do not follow the design: {list}. If they no longer fit, change them with design.replace_colors, for example to accent1. Do not replace colors of a logo, of its text or of the area behind it. A logo keeps its look in every design.");
        }
    }

    private static void Remember(Dictionary<string, List<string>> found, string name, string place)
    {
        if (!found.TryGetValue(name, out var places))
        {
            found[name] = places = [];
        }

        places.Add(place);
    }

    private static string List(Dictionary<string, List<string>> found) => string.Join("; ", found.OrderByDescending(entry => entry.Value.Count).Take(MaxListed).Select(entry =>
    {
        var places = entry.Value.Distinct().ToList();
        return $"{entry.Key} ({string.Join(", ", places.Take(4))}{(places.Count > 4 ? $" and {places.Count - 4} more" : "")})";
    })) + (found.Count > MaxListed ? $"; and {found.Count - MaxListed} more" : "");

    /// <summary>Alles, was auf Folien zu sehen ist: Master, Layouts, Folien und ihre Diagramme.</summary>
    private IEnumerable<(string Part, string Place)> Parts()
    {
        var own = Masters.Select(part => (Part: part, Place: "master"))
            .Concat(_deck.Layouts.Select(layout => (layout.Part, Place: $"layout \"{layout.Name}\"")))
            .Concat(_deck.Slides.Select((part, index) => (Part: part, Place: $"slide {index + 1}")));
        foreach (var (part, place) in own.ToList())
        {
            yield return (part, place);
            foreach (var relation in Package.Relations(part).Where(relation => !relation.IsExternal && relation.Kind is "chart" or "diagramData" or "diagramDrawing" && Package.Contains(relation.Target)))
            {
                yield return (relation.Target, $"{(relation.Kind == "chart" ? "chart" : "SmartArt")} on {place}");
            }
        }
    }

    // Beschreibung

    /// <summary>Farben und Schriften des Designs für inspect_document.</summary>
    public static string? Describe(Presentation deck)
    {
        if (deck.Layouts.Count == 0)
        {
            return null;
        }

        var theme = ThemeOf(deck, deck.Layouts[0].Master);
        return $"Design: {string.Join(", ", DeckColor.DesignNames.Where(name => name != "visited_link").Select(name => $"{name} {DeckColor.Hex(theme.Named(DeckColor.Slot(name)!))}"))}; "
            + $"heading font {theme.Font("+mj-lt") ?? "?"}, body font {theme.Font("+mn-lt") ?? "?"}";
    }
}

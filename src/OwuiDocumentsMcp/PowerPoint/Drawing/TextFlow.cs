using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>Woher Text sein Aussehen bezieht.</summary>
/// <param name="Theme">Design mit Farben und Schriften.</param>
/// <param name="Lists">Vorgaben je Ebene (lvl1pPr …), die wichtigste zuerst: Form, Layout, Master, Präsentation.</param>
/// <param name="Slide">Nummer der Folie für Felder.</param>
internal sealed record TextStyle(Theme Theme, IReadOnlyList<XElement> Lists, int Slide)
{
    /// <summary>Eine Textvorgabe für alle Ebenen, in der Form von a:lstStyle.</summary>
    /// <param name="holder">Element mit einer Farbe, dazu Angaben wie b="on" oder idx="major".</param>
    public static XElement? Defaults(XElement? holder)
    {
        if (holder is null)
        {
            return null;
        }

        var color = holder.Elements().FirstOrDefault(node => node.Name.LocalName.EndsWith("Clr", StringComparison.Ordinal));
        var font = (holder.Element(Ns.A + "fontRef") ?? holder).Get("idx");
        var properties = new XElement(
            Ns.A + "defRPr",
            holder.Flag("b") ? new XAttribute("b", 1) : null,
            holder.Flag("i") ? new XAttribute("i", 1) : null,
            color is null ? null : new XElement(Ns.A + "solidFill", color),
            font is "major" ? new XElement(Ns.A + "latin", new XAttribute("typeface", "+mj-lt")) : null);
        return new XElement(Ns.A + "lstStyle", Enumerable.Range(1, 9).Select(level => new XElement(Ns.A + $"lvl{level}pPr", properties)));
    }
}

/// <summary>
/// Bricht den Text einer Form in Zeilen um und zeichnet ihn. Dabei zeigt sich auch, wie viel Platz er braucht.
/// </summary>
internal sealed partial class TextFlow
{
    private const float EmuPerPoint = 12_700;
    private const float DefaultSize = 18;
    private const float DefaultTab = 72;
    private const int MaxLetters = 100_000;

    private readonly FontBook _fonts;
    private readonly TextStyle _style;
    private readonly float _width;
    private readonly float _fontScale;
    private readonly float _lineCut;
    private readonly List<Line> _lines = [];

    /// <param name="fonts">Schriften des Servers.</param>
    /// <param name="body">Element mit den Absätzen (a:p).</param>
    /// <param name="style">Woher das Aussehen kommt.</param>
    /// <param name="width">Breite für den Umbruch in Punkt, unendlich ohne Umbruch.</param>
    /// <param name="fit">a:normAutofit, wenn PowerPoint den Text verkleinert hat.</param>
    public TextFlow(FontBook fonts, XElement body, TextStyle style, float width, XElement? fit = null)
    {
        (_fonts, _style, _width) = (fonts, style, Math.Max(width, 1));
        _fontScale = Math.Clamp(fit.Int("fontScale", 100_000) / 100_000f, 0.1f, 1);
        _lineCut = Math.Clamp(fit.Int("lnSpcReduction") / 100_000f, 0, 0.9f);
        var numbers = new int[9];
        var letters = 0;
        foreach (var paragraph in body.Elements(Ns.A + "p"))
        {
            Add(paragraph, numbers, ref letters);
            if (letters > MaxLetters)
            {
                break;
            }
        }

        // Abstände vor dem ersten und nach dem letzten Absatz lässt PowerPoint weg.
        if (_lines.Count > 0)
        {
            _lines[0].Before = 0;
            _lines[^1].After = 0;
        }

        Height = _lines.Sum(line => line.Before + line.Height + line.After);
        Width = _lines.Select(line => line.Left + line.Width).DefaultIfEmpty().Max();
    }

    public float Height { get; }

    public float Width { get; }

    /// <summary>Das Wort, das am weitesten über die Zeile hinausragt und deshalb mitten darin umbricht, und welcher Anteil davon passt.</summary>
    public (string Word, float Share)? Broken { get; private set; }

    /// <summary>Arabisch und Hebräisch. Die Reihenfolge der Zeichen stimmt dann nicht.</summary>
    public bool HasRightToLeft => _lines.Exists(line => line.Parts.Exists(part => part.Text.Any(letter => letter is >= '\u0590' and <= '\u08FF')));

    public bool IsEmpty => _lines.TrueForAll(line => line.Parts.Count == 0);

    /// <summary>Zeichnet ab der Oberkante der Fläche.</summary>
    /// <param name="canvas">Zeichenfläche.</param>
    /// <param name="area">Bezug für die Ausrichtung.</param>
    /// <param name="columns">Anzahl der Spalten.</param>
    /// <param name="gap">Abstand der Spalten.</param>
    public void Draw(SKCanvas canvas, SKRect area, int columns = 1, float gap = 0)
    {
        foreach (var (line, left, top, width) in Placed(area, columns, gap))
        {
            Draw(canvas, line, left, top, width);
        }
    }

    /// <summary>Wo die Zeilen mit welcher Farbe stehen, um sie mit dem Hintergrund zu vergleichen. Text mit eigener Markierung fehlt.</summary>
    public IEnumerable<(SKRect Area, SKColor Color, int Letters)> Colors(SKRect area, int columns, float gap) =>
        Parts(area, columns, gap).Where(entry => !entry.Part.IsSpace && entry.Part.Look.Back is null).Select(entry => (entry.Area, entry.Part.Look.Color, entry.Part.Text.Length));

    private IEnumerable<(SKRect Area, Part Part)> Parts(SKRect area, int columns, float gap)
    {
        foreach (var (line, left, top, width) in Placed(area, columns, gap))
        {
            var free = width - line.Left - line.Width;
            var x = left + line.Left + (line.Align switch { "ctr" => free / 2, "r" => free, _ => 0 });
            foreach (var part in line.Parts)
            {
                yield return (new SKRect(x, top, x + part.Width, top + line.Height), part);
                x += part.Width;
            }
        }
    }

    /// <summary>Wo Text mit einem Link steht, mit der Nummer des Verweises.</summary>
    public IEnumerable<(SKRect Area, string Id)> Links(SKRect area, int columns, float gap) =>
        Parts(area, columns, gap).Where(entry => entry.Part.Look.Link is not null).Select(entry => (entry.Area, entry.Part.Look.Link!));

    /// <summary>
    /// Die Fläche, die der Text bedeckt, wenn er ab der Oberkante der Fläche steht. Mit den Schriften auf dem Rechner der
    /// Person kann er breiter laufen als hier: Der Zuschlag rechnet das ein.
    /// </summary>
    /// <param name="area">Bezug für die Ausrichtung.</param>
    /// <param name="columns">Anzahl der Spalten.</param>
    /// <param name="gap">Abstand der Spalten.</param>
    /// <param name="extra">Zuschlag auf die Breite jeder Zeile als Anteil, z. B. 0,1.</param>
    /// <param name="taller">So viel höher wird der Text, wenn Absätze mit dem Zuschlag eine Zeile mehr brauchen.</param>
    public SKRect? Bounds(SKRect area, int columns, float gap, float extra, out float taller)
    {
        SKRect? all = null;
        taller = 0;
        var (length, count) = (0f, 0);
        foreach (var (line, left, top, width) in Placed(area, columns, gap))
        {
            if (line.Parts.Count > 0)
            {
                // Mit Umbruch läuft eine Zeile nicht über den Rand, sie bricht dann früher um.
                var wide = Math.Min(line.Width * (1 + extra), float.IsFinite(_width) ? Math.Max(width - line.Left, line.Width) : float.MaxValue);
                var free = width - line.Left - wide;
                var start = left + line.Left + (line.Align switch { "ctr" => free / 2, "r" => free, _ => 0 });
                var end = line.Align == "just" && !line.IsLast ? Math.Max(left + width, start + wide) : start + wide;
                var covered = new SKRect(line.Bullet is null ? start : Math.Min(start, left + line.BulletLeft), top, end, top + line.Height);
                all = all is { } known ? SKRect.Union(known, covered) : covered;
            }

            (length, count) = (length + line.Width, count + 1);
            if (line.IsLast)
            {
                var room = _width - line.Left;
                taller += room > 1 ? Math.Max((float)Math.Ceiling(length * (1 + extra) / room) - count, 0) * line.Height : 0;
                (length, count) = (0, 0);
            }
        }

        return all;
    }

    /// <summary>Wo jede Zeile steht. Reicht die Höhe nicht, geht es in der nächsten Spalte weiter.</summary>
    private IEnumerable<(Line Line, float Left, float Top, float Width)> Placed(SKRect area, int columns, float gap)
    {
        var width = (area.Width - (gap * (columns - 1))) / columns;
        var (left, top, column) = (area.Left, area.Top, 1);
        foreach (var line in _lines)
        {
            if (column < columns && top + line.Before + line.Height > area.Bottom + 1 && top > area.Top)
            {
                (left, top) = (left + width + gap, area.Top);
                column++;
            }

            top += line.Before;
            yield return (line, left, top, width);
            top += line.Height + line.After;
        }
    }

    private static void Draw(SKCanvas canvas, Line line, float left, float top, float width)
    {
        var baseline = top + line.Baseline;
        using var paint = new SKPaint { IsAntialias = true };
        if (line.Bullet is { } bullet)
        {
            paint.Color = bullet.Look.Color;
            canvas.DrawText(bullet.Text, left + line.BulletLeft, baseline, SKTextAlign.Left, bullet.Look.Font, paint);
        }

        var free = width - line.Left - line.Width;
        var spaces = line.Align == "just" && !line.IsLast ? line.Parts.Count(part => part.IsSpace) : 0;
        var x = left + line.Left + (line.Align switch { "ctr" => free / 2, "r" => free, _ => 0 });
        foreach (var part in line.Parts)
        {
            var (look, span) = (part.Look, part.Width + (part.IsSpace && spaces > 0 ? Math.Max(free, 0) / spaces : 0));
            if (look.Back is { } back)
            {
                paint.Color = back;
                canvas.DrawRect(new SKRect(x, baseline + look.Font.Metrics.Ascent, x + span, baseline + look.Font.Metrics.Descent), paint);
            }

            paint.Color = look.Color;
            var y = baseline - look.Raise;
            if (look.Spacing == 0)
            {
                canvas.DrawText(part.Text, x, y, SKTextAlign.Left, look.Font, paint);
            }
            else
            {
                var place = x;
                foreach (var letter in Letters(part.Text))
                {
                    canvas.DrawText(letter, place, y, SKTextAlign.Left, look.Font, paint);
                    place += look.Font.MeasureText(letter) + look.Spacing;
                }
            }

            var stroke = Math.Max(look.Font.Size / 18, 0.5f);
            if (look.Underline)
            {
                canvas.DrawRect(x, y + (look.Font.Size * 0.12f), span, stroke, paint);
            }

            if (look.Strike)
            {
                canvas.DrawRect(x, y - (look.Font.Size * 0.28f), span, stroke, paint);
            }

            x += span;
        }
    }

    // Absätze

    private void Add(XElement paragraph, int[] numbers, ref int letters)
    {
        var own = paragraph.Element(Ns.A + "pPr");
        var level = Math.Clamp(own.Int("lvl"), 0, 8);
        IReadOnlyList<XElement> sources = [.. new[] { own }.Concat(_style.Lists.Select(list => list.Element(Ns.A + $"lvl{level + 1}pPr"))).OfType<XElement>()];
        IReadOnlyList<XElement> defaults = [.. sources.Where(source => source != own).Select(source => source.Element(Ns.A + "defRPr")).OfType<XElement>()];

        var (margin, indent) = (Points(sources, "marL"), Points(sources, "indent"));
        var parts = new List<Part>();
        var first = _lines.Count;
        var end = LookOf(paragraph.Element(Ns.A + "endParaRPr") ?? paragraph.Elements(Ns.A + "r").LastOrDefault()?.Element(Ns.A + "rPr"), defaults);
        foreach (var node in paragraph.Elements())
        {
            var text = node.Name.LocalName switch
            {
                "r" => node.Element(Ns.A + "t")?.Value,
                "fld" => node.Get("type") == "slidenum" ? _style.Slide.ToString(CultureInfo.InvariantCulture) : node.Element(Ns.A + "t")?.Value,
                "br" => "\n",
                _ => null,
            };
            if (text is not null)
            {
                letters += text.Length;
                parts.AddRange(Parts(text.Replace('\v', '\n').Replace("_x000B_", "\n", StringComparison.Ordinal), node.Element(Ns.A + "rPr"), defaults));
            }

            if (letters > MaxLetters)
            {
                break;
            }
        }

        var bullet = parts.Count > 0 ? Bullet(sources, level, parts[0].Look, numbers) : null;
        var start = Math.Max(margin + indent, 0);
        var textLeft = bullet is null ? start : Math.Max(margin, start + bullet.Width);
        Break(parts, textLeft, Math.Max(margin, 0));

        var align = sources.Select(source => source.Get("algn")).FirstOrDefault(value => value is not null)
            ?? (sources.Select(source => source.Get("rtl")).FirstOrDefault(value => value is not null) is "1" ? "r" : "l");
        for (var index = first; index < _lines.Count; index++)
        {
            Space(_lines[index], sources, end);
            _lines[index].Align = align;
        }

        var top = _lines[first];
        (top.Bullet, top.BulletLeft) = (bullet, start);
        top.Before = Gap(sources, "spcBef", top);
        _lines[^1].After = Gap(sources, "spcAft", _lines[^1]);
        _lines[^1].IsLast = true;
    }

    private static float Points(IReadOnlyList<XElement> sources, string name) =>
        Math.Clamp((sources.FirstOrDefault(source => source.Get(name) is not null)?.Long(name) ?? 0) / EmuPerPoint, -5000, 5000);

    private void Space(Line line, IReadOnlyList<XElement> sources, Look end)
    {
        var looks = line.Parts.Select(part => part.Look).DefaultIfEmpty(end).ToList();
        var (ascent, descent) = (looks.Max(look => -look.Font.Metrics.Ascent), looks.Max(look => look.Font.Metrics.Descent + look.Font.Metrics.Leading));
        var natural = ascent + descent;
        var spacing = sources.Select(source => source.Element(Ns.A + "lnSpc")).FirstOrDefault(node => node is not null);
        line.Height = spacing?.Element(Ns.A + "spcPts") is { } points
            ? Math.Clamp(points.Int("val") / 100f, 0, 2000)
            : natural * Math.Clamp((spacing?.Element(Ns.A + "spcPct").Int("val", 100_000) ?? 100_000) / 100_000f - _lineCut, 0.1f, 20);
        line.Baseline = line.Height - descent;
        line.Size = looks.Max(look => look.Font.Size);
    }

    private static float Gap(IReadOnlyList<XElement> sources, string name, Line line)
    {
        var node = sources.Select(source => source.Element(Ns.A + name)).FirstOrDefault(found => found is not null);
        return Math.Clamp(node?.Element(Ns.A + "spcPts")?.Int("val") / 100f ?? (node?.Element(Ns.A + "spcPct").Int("val") / 100_000f * line.Size * 1.2f) ?? 0, 0, 2000);
    }

    // Aufzählungen

    private Part? Bullet(IReadOnlyList<XElement> sources, int level, Look text, int[] numbers)
    {
        XElement? First(params string[] names) =>
            sources.Select(source => source.Elements().FirstOrDefault(node => names.Contains(node.Name.LocalName))).FirstOrDefault(node => node is not null);

        Array.Clear(numbers, level + 1, numbers.Length - level - 1);
        var kind = First("buNone", "buChar", "buAutoNum", "buBlip");
        if (kind?.Name.LocalName is null or "buNone")
        {
            numbers[level] = 0;
            return null;
        }

        var font = First("buFont", "buFontTx")?.Get("typeface");
        string sign;
        if (kind.Name.LocalName == "buAutoNum")
        {
            numbers[level] = numbers[level] == 0 ? Math.Max(kind.Int("startAt", 1), 1) : numbers[level] + 1;
            sign = Number(numbers[level], kind.Get("type") ?? "");
        }
        else
        {
            numbers[level] = 0;
            (sign, font) = _fonts.Symbol(kind.Get("char") ?? "•", _style.Theme.Font(font) ?? "Arial");
        }

        var scale = First("buSzPct", "buSzPts", "buSzTx") switch
        {
            { Name.LocalName: "buSzPct" } share => Math.Clamp(share.Int("val", 100_000) / 100_000f, 0.25f, 4),
            { Name.LocalName: "buSzPts" } size => Math.Clamp(size.Int("val") / 100f / text.Font.Size, 0.1f, 10),
            _ => 1,
        };
        var color = First("buClr", "buClrTx") is { Name.LocalName: "buClr" } holder ? _style.Theme.Color(holder) : null;
        var face = _style.Theme.Font(font) is { } name ? _fonts.Face(name, text.Font.Typeface.IsBold, italic: false) : text.Font.Typeface;
        face = _fonts.Split(sign, face, bold: false).Select(part => part.Face).FirstOrDefault(face);
        var look = text with { Font = _fonts.Font(face, text.Font.Size * scale), Color = color ?? text.Color, Raise = 0, Spacing = 0 };
        return new Part(sign, look, look.Font.MeasureText(sign + " "));
    }

    private static string Number(int number, string type)
    {
        var sign = type switch
        {
            _ when type.StartsWith("alphaLc", StringComparison.Ordinal) => Alphabet(number).ToLowerInvariant(),
            _ when type.StartsWith("alphaUc", StringComparison.Ordinal) => Alphabet(number),
            _ when type.StartsWith("romanLc", StringComparison.Ordinal) => Roman(number).ToLowerInvariant(),
            _ when type.StartsWith("romanUc", StringComparison.Ordinal) => Roman(number),
            _ => number.ToString(CultureInfo.InvariantCulture),
        };
        return type switch
        {
            _ when type.EndsWith("ParenBoth", StringComparison.Ordinal) => $"({sign})",
            _ when type.EndsWith("ParenR", StringComparison.Ordinal) => $"{sign})",
            _ when type.EndsWith("Period", StringComparison.Ordinal) => $"{sign}.",
            _ => sign,
        };
    }

    private static string Alphabet(int number) => new((char)('A' + ((number - 1) % 26)), Math.Min(((number - 1) / 26) + 1, 10));

    private static string Roman(int number)
    {
        var text = "";
        foreach (var (value, sign) in new[] { (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
        {
            for (; number >= value && text.Length < 20; number -= value)
            {
                text += sign;
            }
        }

        return text;
    }

    // Zeichen

    private Look LookOf(XElement? own, IReadOnlyList<XElement> defaults)
    {
        IReadOnlyList<XElement> sources = own is null ? defaults : [own, .. defaults];
        string? First(string name) => sources.Select(source => source.Get(name)).FirstOrDefault(value => value is not null);
        XElement? Child(string name) => sources.Select(source => source.Element(Ns.A + name)).FirstOrDefault(node => node is not null);

        static float Number(string? text, float fallback) =>
            float.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && float.IsFinite(number) ? number : fallback;

        var size = Math.Clamp(Number(First("sz"), DefaultSize * 100) / 100, 1, 400) * _fontScale;
        var raise = Math.Clamp(Number(First("baseline"), 0) / 100_000, -1, 1);
        var (bold, italic) = (First("b") is "1" or "true", First("i") is "1" or "true");
        var face = _fonts.Face(_style.Theme.Font(Child("latin")?.Get("typeface")) ?? _style.Theme.Font("+mn-lt") ?? "Arial", bold, italic);
        var link = own?.Element(Ns.A + "hlinkClick")?.Get(Ns.R + "id") is { Length: > 0 } id ? id : null;
        var fill = sources.Select(Brush.FillIn).FirstOrDefault(node => node is not null);
        return new Look(
            _fonts.Font(face, raise == 0 ? size : size * 0.66f),
            link is not null ? _style.Theme.Named("hlink") : Brush.Color(fill, _style.Theme) ?? _style.Theme.Named("tx1"))
        {
            IsBold = bold,
            Link = link,
            Underline = link is not null || First("u") is not (null or "none"),
            Strike = First("strike") is not (null or "noStrike"),
            Capitals = First("cap"),
            Raise = size * raise,
            Spacing = Math.Clamp(Number(First("spc"), 0) / 100, -20, 200),
            Back = own?.Element(Ns.A + "highlight") is { } mark ? _style.Theme.Color(mark) : null,
        };
    }

    /// <summary>Teilt den Text eines Laufs an den Stellen, an denen eine Zeile enden darf.</summary>
    private IEnumerable<Part> Parts(string text, XElement? properties, IReadOnlyList<XElement> defaults)
    {
        var look = LookOf(properties, defaults);
        if (look.Capitals is "all" or "small")
        {
            text = text.ToUpper(CultureInfo.InvariantCulture);
        }

        foreach (var piece in Pieces().Matches(text).Select(match => match.Value))
        {
            if (piece[0] is '\n' or '\t')
            {
                yield return new Part(piece, look, 0);
                continue;
            }

            foreach (var (part, face) in _fonts.Split(piece, look.Font.Typeface, look.IsBold))
            {
                var used = face == look.Font.Typeface ? look : look with { Font = _fonts.Font(face, look.Font.Size) };
                yield return new Part(part, used, Measure(part, used));
            }
        }
    }

    private static float Measure(string text, Look look) =>
        look.Font.MeasureText(text) + (look.Spacing == 0 ? 0 : look.Spacing * Letters(text).Count());

    private static IEnumerable<string> Letters(string text)
    {
        for (var index = 0; index < text.Length; index++)
        {
            yield return char.IsSurrogatePair(text, index) ? text.Substring(index++, 2) : text[index].ToString();
        }
    }

    // Umbruch

    private void Break(List<Part> parts, float firstLeft, float left)
    {
        var line = new Line { Left = firstLeft };
        _lines.Add(line);
        for (var index = 0; index < parts.Count;)
        {
            var part = parts[index];
            if (part.Text == "\n")
            {
                line.IsLast = true;
                _lines.Add(line = new Line { Left = left });
                index++;
                continue;
            }

            if (part.Text == "\t")
            {
                var at = line.Left + line.Width;
                part = part with { Text = " ", Width = ((MathF.Floor((at + 1) / DefaultTab) + 1) * DefaultTab) - at };
                line.Add(part);
                index++;
                continue;
            }

            // Ein Wort kann aus mehreren Läufen bestehen, z. B. wenn nur ein Teil davon fett ist.
            var count = 1;
            while (!part.IsSpace && index + count < parts.Count && !EndsWord(parts[index + count - 1].Text) && !StartsWord(parts[index + count].Text))
            {
                count++;
            }

            var word = parts.GetRange(index, count);
            var width = word.Sum(piece => piece.Width);
            var limit = _width - line.Left;
            if (!part.IsSpace && line.Width + width > limit + 0.01f)
            {
                if (line.Parts.Count > 0)
                {
                    line.Trim();
                    _lines.Add(line = new Line { Left = left });
                    limit = _width - line.Left;
                }

                if (width > limit)
                {
                    if (limit / width < (Broken?.Share ?? 1))
                    {
                        Broken = (string.Concat(word.Select(piece => piece.Text)).Trim(), Math.Max(limit / width, 0.01f));
                    }

                    line = BreakWord(word, line, left);
                    index += count;
                    continue;
                }
            }

            word.ForEach(line.Add);
            index += count;
        }

        line.Trim();
    }

    /// <summary>Ein Wort, das breiter ist als die Zeile, endet mitten im Wort.</summary>
    private Line BreakWord(List<Part> word, Line line, float left)
    {
        foreach (var part in word)
        {
            var start = 0;
            var width = 0f;
            var position = 0;
            foreach (var letter in Letters(part.Text))
            {
                var next = Measure(letter, part.Look);
                if (line.Width + width + next > _width - line.Left && (line.Parts.Count > 0 || position > start))
                {
                    if (position > start)
                    {
                        line.Add(new Part(part.Text[start..position], part.Look, width));
                    }

                    _lines.Add(line = new Line { Left = left });
                    (start, width) = (position, 0);
                }

                width += next;
                position += letter.Length;
            }

            line.Add(new Part(part.Text[start..], part.Look, width));
        }

        return line;
    }

    private static bool EndsWord(string text) => text[^1] is ' ' or '-' or '–' or '\n' or '\t' or '\u3000' || IsIdeograph(text[^1]);

    private static bool StartsWord(string text) => text[0] is ' ' or '\n' or '\t' or '\u3000' || IsIdeograph(text[0]);

    private static bool IsIdeograph(char letter) => letter is (>= '\u3040' and <= '\u30FF') or (>= '\u3400' and <= '\u9FFF') or (>= '\uAC00' and <= '\uD7AF');

    [GeneratedRegex(@"\n|\t|[ \u3000]+|[\u3040-\u30FF\u3400-\u9FFF\uAC00-\uD7AF]|[^\s\-–\u3000\u3040-\u30FF\u3400-\u9FFF\uAC00-\uD7AF]*[\-–]+|[^ \n\t\-–\u3000\u3040-\u30FF\u3400-\u9FFF\uAC00-\uD7AF]+")]
    private static partial Regex Pieces();

    /// <summary>Aussehen eines Textstücks.</summary>
    private sealed record Look(SKFont Font, SKColor Color)
    {
        public bool IsBold { get; init; }

        public bool Underline { get; init; }

        public bool Strike { get; init; }

        public string? Capitals { get; init; }

        /// <summary>Höher oder tiefer gestellt, in Punkt.</summary>
        public float Raise { get; init; }

        /// <summary>Zusätzlicher Abstand der Zeichen in Punkt.</summary>
        public float Spacing { get; init; }

        public SKColor? Back { get; init; }

        /// <summary>Nummer des Verweises, auf den ein Klick führt.</summary>
        public string? Link { get; init; }
    }

    private sealed record Part(string Text, Look Look, float Width)
    {
        public bool IsSpace => Text[0] is ' ' or '\u3000';
    }

    private sealed class Line
    {
        public List<Part> Parts { get; } = [];

        public float Left { get; init; }

        public float Width { get; private set; }

        public float Height { get; set; }

        /// <summary>Abstand der Grundlinie von der Oberkante.</summary>
        public float Baseline { get; set; }

        public float Before { get; set; }

        public float After { get; set; }

        public float Size { get; set; }

        public string Align { get; set; } = "l";

        public bool IsLast { get; set; }

        public Part? Bullet { get; set; }

        public float BulletLeft { get; set; }

        public void Add(Part part)
        {
            Parts.Add(part);
            Width += part.Width;
        }

        /// <summary>Leerzeichen am Zeilenende zählen bei der Ausrichtung nicht mit.</summary>
        public void Trim()
        {
            while (Parts.Count > 0 && Parts[^1].IsSpace)
            {
                Width -= Parts[^1].Width;
                Parts.RemoveAt(Parts.Count - 1);
            }
        }
    }
}

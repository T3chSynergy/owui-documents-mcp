using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Word;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>
/// Schreibt neuen Text in eine vorhandene Form. Absätze behalten Einzug und Aufzählung, Wörter ihre Schrift und Farbe.
/// </summary>
internal sealed class ShapeText(PresentationEditor editor, PresentationEditor.SlideState slide)
{
    private static readonly XNamespace A = Ns.A;

    private readonly DrawingText _text = new(editor.Deck.Package, slide.Part, editor.Language);

    /// <summary>Löst Links, die nach allen Änderungen niemand mehr verwendet.</summary>
    public void DropUnusedLinks() => _text.DropUnusedLinks();

    public void Write(Shape shape, string text)
    {
        var body = shape.Text!;
        var old = body.Elements(A + "p").ToList();
        var filled = old.Where(paragraph => DrawingText.HasText(paragraph)).ToList();
        var lines = Lines(text, filled.ConvertAll(paragraph => paragraph.Descendants(A + "t").TextOf().Trim()));
        if (filled.Count == 0)
        {
            editor.Write(slide, shape, lines.ConvertAll(entry => entry.Line));
            return;
        }

        var before = editor.HeightOf(slide, shape, ShapeChanges.LinesOf(body));
        if (lines.Count == 0)
        {
            DrawingText.Clear(old[0]);
            old.Skip(1).ToList().ForEach(paragraph => paragraph.Remove());
            return;
        }

        var (oldWords, newWords) = (filled.ConvertAll(paragraph => Count(paragraph.Descendants(A + "t").TextOf())), lines.ConvertAll(entry => Count(entry.Line.Text)));
        var pairs = Alignment.Find(filled.Count, lines.Count, (i, j) => Alignment.Likeness(oldWords[i], newWords[j]) + 0.01).ToDictionary(pair => pair.New, pair => filled[pair.Old]);
        // Ohne Einrückung und Zeichen hat das Modell die Ebenen wohl nur weggelassen.
        var keepsLevels = lines.TrueForAll(entry => entry is { Margin: 0, Line.Kind: LineKind.Plain });
        var (top, edge) = (filled.Min(LevelOf), filled.Min(ShownMargin));
        var result = new List<XElement>();
        for (var index = 0; index < lines.Count; index++)
        {
            var (line, margin) = lines[index];
            line = line with { Level = line.Level + (line.Kind == LineKind.Plain ? top : 0) };
            var isInPlace = keepsLevels;
            if (pairs.TryGetValue(index, out var paragraph))
            {
                // Auch Leerzeichen am Anfang des alten Textes sehen für das Modell wie eine Ebene aus.
                isInPlace |= line.Kind == LineKind.Plain && margin == ShownMargin(paragraph) - edge;
                _text.Rewrite(paragraph, line.Text);
                // Den Abstand einer vorhandenen Zeile zeigt read_pptx nicht, er bleibt deshalb auch ohne Leerzeile.
                // Steht schon ein leerer Absatz davor, ist das der Abstand.
                if (line.StartsGroup && (old.IndexOf(paragraph) is not (> 0 and var place) || filled.Contains(old[place - 1])))
                {
                    PresentationEditor.SetGap(paragraph, startsGroup: true);
                }
            }
            else
            {
                // Eine neue Zeile sieht aus wie die nächste Zeile derselben Ebene davor oder, wenn es keine gibt, dahinter.
                var model = (keepsLevels ? null : result.LastOrDefault(node => LevelOf(node) == line.Level) ?? filled.Find(node => LevelOf(node) == line.Level)) ?? result.LastOrDefault() ?? filled[0];
                paragraph = new XElement(model);
                _text.Rewrite(paragraph, line.Text);
                PresentationEditor.SetGap(paragraph, line.StartsGroup);
            }

            if (!isInPlace)
            {
                SetLevel(paragraph, line.Level);
            }

            Mark(shape, paragraph, line);
            result.Add(paragraph);
        }

        // Leere Absätze zeigt read_pptx nicht. Sie dienen als Abstand und bleiben hinter der Zeile, auf die sie folgten.
        foreach (var spacer in old.Except(filled))
        {
            var above = old.Take(old.IndexOf(spacer)).LastOrDefault(result.Contains);
            if (above is not null || spacer == old[0])
            {
                result.Insert(above is null ? 0 : result.IndexOf(above) + 1, spacer);
            }
        }

        old.ForEach(paragraph => paragraph.Remove());
        body.Add(result);
        Settle(shape, body, before);
    }

    /// <summary>Zerlegt den neuen Text. Anders als bei neuen Folien zählt auch die Einrückung ohne Aufzählungszeichen.</summary>
    private static List<(SlideLine Line, int Margin)> Lines(string text, List<string> old)
    {
        var rows = Xml.Clean(text).Split('\n').Where(row => !string.IsNullOrWhiteSpace(row)).ToList();
        var margin = rows.Select(MarginOf).DefaultIfEmpty().Min();
        // Welche Zeilen nach einer Leerzeile eine neue Gruppe beginnen, zeigt nur der ganze Text.
        var groups = SlideLine.Split(text).ConvertAll(line => line.StartsGroup);
        return
        [
            .. rows.Select((row, index) =>
            {
                var (level, line) = (Math.Min((MarginOf(row) - margin) / 2, 8), SlideLine.Split(row)[0] with { StartsGroup = groups[index] });
                // "1. Januar" oder "- 5 %" stand vielleicht schon so im Text und ist dann keine Liste.
                var start = string.Join(' ', row.Replace("*", "", StringComparison.Ordinal).Split((char[]?)null, 3, StringSplitOptions.RemoveEmptyEntries).Take(2));
                line = line.Kind != LineKind.Plain && old.Exists(text => text.Replace("*", "", StringComparison.Ordinal).Trim().StartsWith(start, StringComparison.Ordinal))
                    ? new SlideLine(row.Trim(), level, LineKind.Plain) { StartsGroup = line.StartsGroup }
                    : line with { Level = level };
                return (line, MarginOf(row) - margin);
            }),
        ];
    }

    private static int MarginOf(string row) => row.TakeWhile(char.IsWhiteSpace).Sum(sign => sign == '\t' ? 2 : 1);

    /// <summary>Einrückung, mit der read_pptx einen Absatz zeigt.</summary>
    private static int ShownMargin(XElement paragraph) => (2 * LevelOf(paragraph)) + MarginOf(paragraph.Descendants(A + "t").TextOf());

    private static int LevelOf(XElement paragraph) => paragraph.Element(A + "pPr").Int("lvl");

    private static void SetLevel(XElement paragraph, int level)
    {
        if (LevelOf(paragraph) != level)
        {
            PresentationEditor.Properties(paragraph).Set("lvl", level == 0 ? null : level);
        }
    }

    /// <summary>Gibt der Zeile ein Zeichen, wenn das Modell eine Aufzählung schreibt und der Absatz noch keine ist.</summary>
    private static void Mark(Shape shape, XElement paragraph, SlideLine line)
    {
        var properties = paragraph.Element(A + "pPr");
        var isOff = properties?.Element(A + "buNone") is not null;
        var isNumber = properties?.Element(A + "buAutoNum") is not null;
        var isBullet = properties?.Elements().Any(node => node.Name.LocalName is "buChar" or "buBlip") == true || (!isOff && !isNumber && shape.Type is "body" or "obj");
        if ((line.Kind == LineKind.Bullet && !isBullet && !isNumber) || (line.Kind == LineKind.Number && !isNumber))
        {
            PresentationEditor.AddBullet(PresentationEditor.Properties(paragraph), line, needsIndent: shape.Type is not ("body" or "obj") || isOff);
        }
    }

    private static Dictionary<string, int> Count(string text) =>
        TextChanges.Split(text).Where(word => word.Any(char.IsLetterOrDigit)).GroupBy(word => word).ToDictionary(group => group.Key, group => group.Count());

    // Größe

    /// <summary>Passt die Schrift an, wenn der neue Text mehr Platz braucht als der alte.</summary>
    private void Settle(Shape shape, XElement body, double before)
    {
        var lines = ShapeChanges.LinesOf(body);
        var after = editor.HeightOf(slide, shape, lines);
        var properties = body.Element(A + "bodyPr")!;
        if (properties.Element(A + "spAutoFit") is not null)
        {
            // Die Form wächst mit ihrem Text. PowerPoint rechnet das erst nach, wenn jemand den Text bearbeitet.
            var size = shape.Format?.Element(A + "xfrm")?.Element(A + "ext");
            if (size is not null && after > before && before > 0 && properties.Get("vert") is null or "horz")
            {
                size!.Set("cy", (long)(size.Long("cy") * after / before));
            }
        }
        else if (properties.Element(A + "normAutofit") is { } fit && fit.Get("fontScale") is not null)
        {
            // Wie stark PowerPoint den alten Text verkleinert hat, sagt mehr als eine Schätzung.
            var scale = fit.Long("fontScale", 100_000) * Math.Sqrt(before / Math.Max(after, 1));
            fit.Set("fontScale", after == before ? fit.Get("fontScale") : scale > 97_000 ? null : Math.Max((long)scale, 25_000) / 1000 * 1000);
            if (scale < 50_000 && after > before)
            {
                editor.Warnings.Add($"Slide {slide.Number}: the text of \"{shape.Name}\" is too long for its box. Shorten or split it.");
            }
        }
        else if (!shape.IsTitle && after > before)
        {
            editor.Fit(slide, shape, body, lines);
        }
    }
}

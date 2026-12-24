using System.Xml.Linq;

namespace OwuiDocumentsMcp.Office;

/// <summary>Die fertige Zeichnung eines SmartArt mit ihren Formen.</summary>
internal sealed class SmartArtDrawing(Package package, string part, SmartArtData data)
{
    private static readonly XNamespace A = Ns.A;

    /// <summary>Eine Form und zu jedem Feld die Absätze, die sie davon zeigt.</summary>
    internal sealed class DrawnShape(XElement node, List<(string Box, List<XElement> Paragraphs)> texts)
    {
        private const double EmuPerPoint = 12_700;

        private readonly XElement _body = node.Element(node.Name.Namespace + "txBody")!;
        private (double Width, double Height) _before;
        private bool _isChanged;

        public void Write(string box, Action<List<XElement>> replace)
        {
            foreach (var (_, paragraphs) in texts.Where(entry => entry.Box == box))
            {
                if (!_isChanged)
                {
                    (_before, _isChanged) = (Need(1), true);
                }

                replace(paragraphs);
            }
        }

        /// <summary>
        /// Verkleinert die Schrift, wenn der neue Text sonst nicht passt. SmartArt gibt gleichartigen Feldern dieselbe
        /// Größe, deshalb gilt die neue Größe für alle.
        /// </summary>
        public void Fit(List<DrawnShape> all)
        {
            if (!_isChanged || Box() is not { } box)
            {
                return;
            }

            // Die Schätzung ist grob. Was schon der alte Text brauchte, hat auch gepasst. Nur bei der Breite ist wenig
            // Spielraum, sonst bricht das längste Wort in der Mitte um.
            var (width, height) = (Math.Clamp(_before.Width, box.Width, box.Width * 1.05), Math.Max(box.Height, _before.Height));
            var factor = 1.0;
            while (factor > 0.2 && Need(factor) is var need && (need.Width > width || need.Height > height))
            {
                factor -= 0.04;
            }

            if (factor < 1)
            {
                var sizes = Sizes().ToHashSet();
                foreach (var look in all.SelectMany(shape => shape.Looks()).Where(look => sizes.Contains(look.Int("sz"))).ToList())
                {
                    look.Set("sz", Math.Max((int)(look.Int("sz") * factor / 100), 5) * 100);
                }
            }
        }

        private IEnumerable<XElement> Looks() => _body.Descendants().Where(node => node.Name.LocalName is "rPr" or "endParaRPr" && node.Attribute("sz") is not null);

        private IEnumerable<int> Sizes() => Looks().Select(look => look.Int("sz"));

        private (double Width, double Height)? Box()
        {
            var size = node.Element(node.Name.Namespace + "txXfrm")?.Element(A + "ext")
                ?? node.Element(node.Name.Namespace + "spPr")?.Element(A + "xfrm")?.Element(A + "ext");
            var margins = _body.Element(A + "bodyPr");
            return size is null ? null : (
                Math.Max((size.Long("cx") - margins.Long("lIns", 91_440) - margins.Long("rIns", 91_440)) / EmuPerPoint, 1),
                Math.Max((size.Long("cy") - margins.Long("tIns", 45_720) - margins.Long("bIns", 45_720)) / EmuPerPoint, 1));
        }

        /// <summary>Geschätzte Höhe des Textes in Punkt und die Breite seines längsten Wortes.</summary>
        private (double Width, double Height) Need(double factor)
        {
            if (Box() is not { } box)
            {
                return default;
            }

            var (height, widest) = (0.0, 0.0);
            foreach (var paragraph in _body.Elements(A + "p"))
            {
                var size = paragraph.Descendants().Where(node => node.Name.LocalName is "rPr" or "endParaRPr").Select(look => look.Int("sz")).DefaultIfEmpty().Max();
                size = size > 0 ? size : Sizes().DefaultIfEmpty(1800).Max();
                var perSign = size / 100.0 * factor;
                var indent = Math.Max(paragraph.Element(A + "pPr").Long("marL") / EmuPerPoint, 0);
                var (rows, used) = (1, 0.0);
                foreach (var word in paragraph.Descendants(A + "t").TextOf().Split(' ', StringSplitOptions.RemoveEmptyEntries))
                {
                    var width = word.Sum(Width) * perSign;
                    widest = Math.Max(widest, indent + width);
                    if (used > 0 && indent + used + (Width(' ') * perSign) + width > box.Width)
                    {
                        (rows, used) = (rows + 1, 0);
                    }

                    used += (used > 0 ? Width(' ') * perSign : 0) + width;
                }

                height += rows * size / 100.0 * factor * 1.1;
            }

            return (widest, height);
        }

        /// <summary>Ungefähre Breite eines Zeichens im Verhältnis zur Schriftgröße, wie in Calibri.</summary>
        private static double Width(char sign) => sign switch
        {
            ' ' or 'i' or 'j' or 'l' or 'I' or '.' or ',' or ':' or ';' or '!' or '|' => 0.25,
            'f' or 't' or 'r' or 's' or '-' or '(' or ')' or '/' => 0.36,
            'm' or 'w' or 'M' or 'W' or '%' or '@' => 0.82,
            _ => char.IsUpper(sign) ? 0.6 : 0.52,
        };
    }

    /// <summary>Die Formen mit Text. Ohne Ergebnis passen Zeichnung und Daten nicht zusammen.</summary>
    public List<DrawnShape>? Shapes()
    {
        var shapes = new List<DrawnShape>();
        foreach (var node in package.Tree(part).Descendants().Where(node => node.Name.LocalName == "sp"))
        {
            var paragraphs = node.Element(node.Name.Namespace + "txBody")?.Elements(A + "p").ToList() ?? [];
            var points = data.ShownIn(node.Get("modelId"));
            if (paragraphs.Count == 0 || (!paragraphs.Exists(DrawingText.HasText) && points.TrueForAll(point => point.Descendants(A + "p").Any(DrawingText.HasText))))
            {
                continue; // Zeigt von einem Feld nur den Umriss.
            }

            var texts = new List<(string Box, List<XElement> Paragraphs)>();
            var place = 0;
            foreach (var point in points)
            {
                var own = point.Element(Ns.Dgm + "t")?.Elements(A + "p").ToList() ?? [];
                if (place + own.Count > paragraphs.Count || own.Zip(paragraphs.Skip(place)).Any(pair => Plain(pair.First) != Plain(pair.Second)))
                {
                    return null;
                }

                texts.Add((point.Get("modelId") ?? "", paragraphs.GetRange(place, own.Count)));
                place += own.Count;
            }

            if (paragraphs.Skip(place).Any(DrawingText.HasText))
            {
                return null;
            }

            if (texts.Count > 0)
            {
                shapes.Add(new DrawnShape(node, texts));
            }
        }

        return shapes;
    }

    private static string Plain(XElement paragraph) => paragraph.Descendants(A + "t").TextOf();
}

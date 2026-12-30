using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Ändert das Aussehen einer Form: Füllung, Linie, Schrift, Schriftfarbe und Ausrichtung.</summary>
internal static class ShapeLook
{
    private const int EmuPerPoint = 12_700;

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private static readonly string[] Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

    private static readonly string[] FormatOrder =
        ["xfrm", "custGeom", "prstGeom", .. Fills, "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];

    private static readonly string[] LineOrder =
        [.. Fills, "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];

    private static readonly string[] TextOrder =
        ["ln", .. Fills, "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"];

    public static bool IsGiven(ShapeLookInput input) =>
        input.Fill is not null || input.Opacity is not null || input.LineColor is not null || input.LineWidth is not null || input.FontColor is not null
        || input.Font is not null || input.Align is not null || input.VerticalAlign is not null;

    /// <param name="shape">Die Form.</param>
    /// <param name="input">Was sich an ihr ändert.</param>
    /// <param name="place">Die Stelle im Aufruf.</param>
    public static void Apply(Shape shape, ShapeLookInput input, string place)
    {
        if (input.Fill is not null || input.Opacity is not null)
        {
            Fill(shape, input, place);
        }

        if (input.LineColor is not null || input.LineWidth is not null)
        {
            Line(shape, input, place);
        }

        if (input.FontColor is { } color)
        {
            var fill = new XElement(A + "solidFill", DeckColor.Element(color, $"{place}.font_color"));
            foreach (var look in Looks(shape, $"{place}.font_color"))
            {
                Replace(look, fill, TextOrder, Fills);
            }
        }

        if (!string.IsNullOrWhiteSpace(input.Font))
        {
            var font = new XElement(A + "latin", new XAttribute("typeface", DeckDesign.FontName(input.Font)));
            foreach (var look in Looks(shape, $"{place}.font"))
            {
                Replace(look, font, TextOrder, ["latin"]);
            }
        }

        if (input.Align is { } align)
        {
            foreach (var paragraph in Paragraphs(shape, $"{place}.align"))
            {
                PresentationEditor.Properties(paragraph).Set("algn", align switch { "center" => "ctr", "right" => "r", "justify" => "just", _ => "l" });
            }
        }

        if (input.VerticalAlign is { } anchor)
        {
            var body = shape.Text?.Element(A + "bodyPr") ?? throw new DocumentException($"{place}.vertical_align: '{shape.Name}' ({PresentationView.Kind(shape)}) has no text frame.");
            body.Set("anchor", anchor switch { "top" => "t", "bottom" => "b", _ => "ctr" });
        }
    }

    private static bool IsNone(string color) => color.Trim().Equals("none", StringComparison.OrdinalIgnoreCase);

    private static void Replace(XElement parent, XElement child, string[] order, string[] old)
    {
        parent.Elements().Where(node => node.Name.Namespace == A && old.Contains(node.Name.LocalName)).Remove();
        parent.Place(new XElement(child), order);
    }

    // Fläche und Linie

    private static XElement Format(Shape shape, string place, bool isLine)
    {
        var kind = PresentationView.Kind(shape);
        return shape.Node.Name == P + "sp" || (isLine && (shape.Node.Name == P + "cxnSp" || shape.Node.Name == P + "pic"))
            ? shape.Format!
            : throw new DocumentException($"{place}: '{shape.Name}' ({kind}) has no {(isLine ? "outline" : "fill")} that can be changed. " + kind switch
            {
                "group" => "Name one of the shapes in the group, read_pptx lists them.",
                "table" or "chart" => "Its colors come from the design, see `design`. For its text use font_color or font_size.",
                "line" => "Use line_color.",
                _ => "Only text boxes, placeholders and drawn shapes have one.",
            });
    }

    private static void Fill(Shape shape, ShapeLookInput input, string place)
    {
        var format = Format(shape, $"{place}.fill", isLine: false);
        if (input.Opacity is { } share && (double.IsNaN(share) || share < 0 || share > 100))
        {
            throw new DocumentException($"{place}.opacity must be between 0 and 100 percent.");
        }

        if (input.Fill is { } color)
        {
            Replace(format, IsNone(color) ? new XElement(A + "noFill") : new XElement(A + "solidFill", DeckColor.Element(color, $"{place}.fill")), FormatOrder, Fills);
        }

        if (input.Opacity is not { } opacity)
        {
            return;
        }

        if (format.Element(A + "solidFill")?.Elements().FirstOrDefault() is not { } solid)
        {
            throw new DocumentException($"{place}.opacity goes with a fill color. Pass `fill` too.");
        }

        solid.Elements().Where(node => node.Name.LocalName.StartsWith("alpha", StringComparison.Ordinal)).Remove();
        if (opacity < 100)
        {
            solid.Add(new XElement(A + "alpha", new XAttribute("val", (int)Math.Round(opacity * 1000))));
        }
    }

    private static void Line(Shape shape, ShapeLookInput input, string place)
    {
        var format = Format(shape, $"{place}.line_color", isLine: true);
        if (input.LineWidth is { } points && (double.IsNaN(points) || points < 0 || points > 100))
        {
            throw new DocumentException($"{place}.line_width must be between 0 and 100 points.");
        }

        var line = format.Ensure(A + "ln", FormatOrder);
        if (input.LineWidth is { } width)
        {
            line.Set("w", (int)Math.Round(width * EmuPerPoint));
        }

        if (input.LineColor is { } color)
        {
            Replace(line, IsNone(color) ? new XElement(A + "noFill") : new XElement(A + "solidFill", DeckColor.Element(color, $"{place}.line_color")), LineOrder, Fills);
        }
    }

    // Text

    private static List<XElement> Paragraphs(Shape shape, string place) =>
        shape.Node.Descendants(A + "p").ToList() is { Count: > 0 } found
            ? found
            : throw new DocumentException($"{place}: '{shape.Name}' ({PresentationView.Kind(shape)}) has no text of its own.");

    /// <summary>Die Angaben zum Aussehen aller Textabschnitte. Fehlende legt der Server an.</summary>
    private static IEnumerable<XElement> Looks(Shape shape, string place)
    {
        foreach (var paragraph in Paragraphs(shape, place))
        {
            foreach (var run in paragraph.Elements().Where(node => node.Name.LocalName is "r" or "fld" or "br"))
            {
                if (run.Element(A + "rPr") is not { } look)
                {
                    look = new XElement(A + "rPr");
                    run.AddFirst(look);
                }

                yield return look;
            }

            // Gilt für Text, den jemand später am Ende des Absatzes schreibt.
            if (paragraph.Element(A + "endParaRPr") is not { } end)
            {
                end = new XElement(A + "endParaRPr");
                paragraph.Add(end);
            }

            yield return end;
        }
    }
}

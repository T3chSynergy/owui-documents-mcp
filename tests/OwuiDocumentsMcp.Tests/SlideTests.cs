using System.Diagnostics;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using OwuiDocumentsMcp.Tools;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Folien als Bild. Geprüft werden Farben an Stellen, an denen etwas Bestimmtes stehen muss.</summary>
public sealed class SlideTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly SKColor Accent = new(0x2F, 0x6D, 0xB5); // Akzentfarbe 1 im mitgelieferten Design

    /// <summary>Eine Präsentation, deren Folien aus rohem XML bestehen. Maße in cm lassen sich als {x|y|breite|höhe} schreiben.</summary>
    internal static Presentation Deck(params string[] slides)
    {
        var editor = new PresentationEditor(null, new Dictionary<string, byte[]>());
        foreach (var _ in slides)
        {
            editor.Add(new SlideInput { Title = "x", Content = "y" }, editor.SlideCount + 1);
        }

        var deck = new Presentation(Package.Load(editor.Save("Test")));
        foreach (var (part, content) in deck.Slides.Zip(slides))
        {
            var text = System.Text.RegularExpressions.Regex.Replace(content, @"\{(-?[\d.]+)\|(-?[\d.]+)\|([\d.]+)\|([\d.]+)\}", match =>
            {
                var emu = match.Groups.Values.Skip(1).Select(group => (long)(double.Parse(group.Value, System.Globalization.CultureInfo.InvariantCulture) * 360_000)).ToList();
                return $"<a:off x=\"{emu[0]}\" y=\"{emu[1]}\"/><a:ext cx=\"{emu[2]}\" cy=\"{emu[3]}\"/>";
            });
            var tree = Presentation.Tree(deck.Package.Tree(part))!;
            tree.Elements().Skip(2).Remove();
            tree.Add(XElement.Parse($"<x xmlns:a=\"{Ns.A}\" xmlns:p=\"{Ns.P}\" xmlns:r=\"{Ns.R}\" xmlns:mc=\"{Ns.Mc}\">{text}</x>").Elements());
        }

        return deck;
    }

    internal static string Form(string place, string look = "", string geometry = "rect", string text = "", string turn = "", string attributes = "") =>
        $"""
        <p:sp {attributes}><p:nvSpPr><p:cNvPr id="9" name="Form"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm {turn}>{place}</a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>{look}</p:spPr>{(text.Length > 0 ? $"<p:txBody>{text}</p:txBody>" : "")}</p:sp>
        """;

    private static string Solid(string color) => $"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>";

    private sealed record Drawn(SKBitmap Bitmap, IReadOnlyList<string> Hints)
    {
        public SKColor At(double left, double top) => Bitmap.GetPixel((int)(left * Bitmap.Width / 33.867), (int)(top * Bitmap.Height / 19.05));

        /// <summary>Ob in einem Bereich etwas anderes als Weiß steht.</summary>
        public bool HasInk(double left, double top, double width, double height)
        {
            for (var x = left; x < left + width; x += 0.05)
            {
                for (var y = top; y < top + height; y += 0.05)
                {
                    if (At(x, y) != SKColors.White)
                    {
                        return true;
                    }
                }
            }

            return false;
        }
    }

    private static Drawn Draw(Presentation deck, int number = 1)
    {
        using var painter = new SlidePainter(deck);
        var (picture, hints) = painter.Draw(number);
        return new Drawn(SKBitmap.Decode(picture.Data), hints);
    }

    private static void Same(SKColor expected, SKColor actual) =>
        Assert.True(
            Math.Abs(expected.Red - actual.Red) <= 3 && Math.Abs(expected.Green - actual.Green) <= 3 && Math.Abs(expected.Blue - actual.Blue) <= 3,
            $"{expected} erwartet, {actual} gezeichnet");

    [Fact]
    public async Task Model_sees_slides_and_hears_about_problems()
    {
        var (answer, _) = await server.CreateAsync("create_pptx", JsonNode.Parse($$"""
            {
              "filename": "Deck",
              "slides": [
                {"title": "Start", "subtitle": "Anlass"},
                {"title": "{{string.Join(' ', Enumerable.Repeat("Viel zu lange Überschrift", 12))}}", "content": "- a"},
                {"title": "3"}, {"title": "4"}, {"title": "5"}, {"title": "6"}, {"title": "7"}, {"title": "8"}
              ]
            }
            """)!);
        var file = (string)answer["file_id"]!;
        Assert.Contains($"view_slides(file='{file}')", (string)answer["next_step"]!, StringComparison.Ordinal);

        var result = await server.InvokeAsync("view_slides", new { file });
        var text = result.Content.OfType<TextContentBlock>().Single().Text;
        Assert.Contains("6 of 8 slides", text, StringComparison.Ordinal);
        Assert.Contains("Slide 1\n", text, StringComparison.Ordinal);
        Assert.Matches(@"Slide 2: the text of ""Title 1"" needs [\d.]+ cm height, but there is room for 2\.\d cm\n", text);
        Assert.Contains("slides='7-8'", text, StringComparison.Ordinal);
        var pictures = result.Content.OfType<EmbeddedResourceBlock>().Select(block => (BlobResourceContents)block.Resource).ToList();
        Assert.Equal(6, pictures.Count);
        Assert.EndsWith("/slide1", pictures[0].Uri, StringComparison.Ordinal);
        using var first = SKBitmap.Decode(pictures[0].DecodedData.ToArray());
        Assert.Equal((1600, 900), (first.Width, first.Height));
        Assert.NotEqual(SKColors.White, first.GetPixel(5, 5)); // Hintergrund der Titelfolie aus dem Layout

        Assert.Contains("9 is out of range", (await server.CallAsync("view_slides", new { file, slides = "9" })).Text, StringComparison.Ordinal);
        Assert.Contains("is a Word", (await server.CallAsync("view_slides", new { file = "geschaeftsbrief" })).Text, StringComparison.Ordinal);
        Assert.Contains("view_slides", (await server.InvokeAsync("list_templates", new { })).IsError is true ? "" : DocumentTools.Instructions, StringComparison.Ordinal);
    }

    [Fact]
    public void Shapes_have_their_place_color_and_form()
    {
        var drawn = Draw(Deck(
            Form("{1|1|4|2}", Solid("FF0000"))
            + Form("{6|1|4|2}", "<a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill>", "ellipse")
            + Form("{11|1|4|2}", "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"000000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"FF0000\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>")
            + Form("{16|1|4|2}", Solid("00FF00"), "rtTriangle", turn: "flipH=\"1\"")
            + Form("{21|1|4|2}", Solid("0000FF"), turn: "rot=\"5400000\"")
            // Eine Gruppe, die ihre Formen halb so groß zeigt
            + $"<p:grpSp><p:nvGrpSpPr/><p:grpSpPr><a:xfrm><a:off x=\"360000\" y=\"3600000\"/><a:ext cx=\"1800000\" cy=\"1800000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"3600000\" cy=\"3600000\"/></a:xfrm></p:grpSpPr>{Form("{5|5|5|5}", Solid("FF00FF"))}</p:grpSp>"
            // Zu neueren Formen legt PowerPoint einen Ersatz bei.
            + $"<mc:AlternateContent><mc:Choice Requires=\"p99\">{Form("{8|10|2|2}", Solid("FF0000"))}</mc:Choice><mc:Fallback>{Form("{8|10|2|2}", Solid("00FFFF"))}</mc:Fallback></mc:AlternateContent>"
            + Form("{12|10|2|2}", Solid("123456"), attributes: "useBgFill=\"1\"")));
        Same(new SKColor(255, 0, 0), drawn.At(3, 2));
        Same(Accent, drawn.At(8, 2));
        Same(SKColors.White, drawn.At(6.2, 1.1)); // Ecke neben der Ellipse
        Same(new SKColor(0x80, 0, 0), drawn.At(13, 2));
        Same(new SKColor(0, 255, 0), drawn.At(19.5, 2.5)); // gespiegelt: rechter Winkel rechts unten
        Same(SKColors.White, drawn.At(16.5, 1.5));
        Same(new SKColor(0, 0, 255), drawn.At(23, 0.3)); // gedreht: hoch statt breit
        Same(SKColors.White, drawn.At(21.5, 2));
        Same(new SKColor(255, 0, 255), drawn.At(4.8, 13.8));
        Same(SKColors.White, drawn.At(2, 11));
        Same(new SKColor(0, 255, 255), drawn.At(9, 11));
        Same(SKColors.White, drawn.At(13, 11));
        Assert.Empty(drawn.Hints);
    }

    [Fact]
    public void Every_shape_of_Office_can_be_drawn()
    {
        var names = Xml.Parse(Office.Resource.Read("shapes.xml")).Elements().Select(shape => shape.Get("name")!).ToList();
        Assert.Equal(187, names.Count);
        foreach (var name in names)
        {
            var geometry = new Geometry(new XElement(Ns.A + "prstGeom", new XAttribute("prst", name)), 200, 100);
            Assert.NotEmpty(geometry.Outlines);
            var bounds = geometry.Outlines.Select(outline => outline.Path.Bounds).Aggregate(SKRect.Union);
            // Sprechblasen und Winkel ragen etwas aus ihrem Rahmen.
            Assert.True(bounds is { Width: > 20, Left: > -120, Top: > -120, Right: < 320, Bottom: < 220 }, $"{name}: {bounds}");
            Assert.True(geometry.TextArea.Width is >= 0 and <= 400, name);
        }
    }

    [Fact]
    public void Text_wraps_and_reports_when_it_does_not_fit()
    {
        static string Text(string content, string settings = "<a:normAutofit/>") =>
            $"<a:bodyPr>{settings}</a:bodyPr><a:p><a:r><a:rPr lang=\"de-DE\" sz=\"1800\"/><a:t>{content}</a:t></a:r></a:p>";
        var words = string.Join(' ', Enumerable.Repeat("Wörter", 40));
        var deck = Deck(
            Form("{1|1|8|2}", text: Text("Kurz")),
            Form("{1|1|8|2}", text: Text(words)),
            Form("{1|1|8|2}", text: Text(words, "<a:spAutoFit/>")),
            Form("{1|1|8|2}", text: Text("אבג")) + Form("{1|5|8|2}", text: $"<a:bodyPr><a:prstTxWarp prst=\"textWave1\"/></a:bodyPr><a:p><a:r><a:t>Welle</a:t></a:r></a:p>"),
            "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Inhalt\"/><p:cNvSpPr/><p:nvPr><p:ph idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>");
        var fits = Draw(deck);
        Assert.Empty(fits.Hints);
        Assert.True(fits.HasInk(1, 1, 3, 1));
        Assert.False(fits.HasInk(1, 3, 8, 5));

        var tooLong = Draw(deck, 2);
        Assert.Contains("the text of \"Form\" needs", Assert.Single(tooLong.Hints), StringComparison.Ordinal);
        Assert.True(tooLong.HasInk(1, 3, 8, 1)); // läuft unten aus dem Rahmen …
        Assert.False(tooLong.HasInk(9.1, 1, 5, 5)); // … aber nicht zur Seite
        Assert.Empty(Draw(deck, 3).Hints);
        Assert.Equal(2, Draw(deck, 4).Hints.Count);
        Assert.Equal("the placeholder \"Inhalt\" is empty", Assert.Single(Draw(deck, 5).Hints));
    }

    [Fact]
    public void Font_names_can_carry_the_cut()
    {
        Assert.Equal(("Calibri", 300, null), FontBook.Split("Calibri Light"));
        Assert.Equal(("Segoe UI", 600, null), FontBook.Split("Segoe UI SEMIBOLD"));
        Assert.Equal(("Arial", null, 3), FontBook.Split("Arial Narrow"));
        Assert.Equal(("Bahnschrift", 350, 3), FontBook.Split("Bahnschrift SemiLight Condensed"));
        Assert.Equal(("Franklin Gothic", 500, 3), FontBook.Split("Franklin Gothic Medium Cond"));
        Assert.Equal(("Calibri", null, null), FontBook.Split("Calibri"));
        Assert.Equal(("Arial", 900, null), FontBook.Split("Arial Black"));
        Assert.Equal(("Light", null, null), FontBook.Split("Light"));

        // Windows führt „Segoe UI Semibold“ als Schnitt von Segoe UI. Andere Systeme haben die Schrift nicht.
        if (SKFontManager.Default.MatchFamily("Segoe UI") is null)
        {
            return;
        }

        using var fonts = new FontBook();
        Assert.Equal(600, fonts.Face("Segoe UI Semibold", bold: false, italic: false).FontWeight);
        Assert.Equal(700, fonts.Face("Segoe UI Light", bold: true, italic: false).FontWeight);
        Assert.Equal(900, fonts.Face("Segoe UI Black", bold: true, italic: false).FontWeight);
        Assert.Empty(fonts.Missing);

        // Einen Schnitt, den die Familie nicht hat, meldet der Server weiter als fehlend.
        fonts.Face("Segoe UI Condensed", bold: false, italic: false);
        Assert.Equal(["Segoe UI Condensed"], fonts.Missing);

        // Vorläufig, für einen Lauf der CI: Was Windows selbst unter diesen Namen findet und was der Server daraus macht.
        if (OperatingSystem.IsWindows())
        {
            using var others = new FontBook();
            var facts = new[] { "Segoe UI Semibold", "Calibri", "Calibri Light", "Arial Black", "Arial Narrow" }.Select(name =>
            {
                var face = others.Face(name, bold: false, italic: false);
                return $"{name}: {SKFontManager.Default.MatchFamily(name)?.FamilyName ?? "-"} / {face.FamilyName} {face.FontWeight} {face.FontWidth}";
            });
            Assert.Equal(
                "Segoe UI Semibold: - / Segoe UI 600 5; Calibri: Calibri / Calibri 400 5; Calibri Light: - / Calibri 300 5; Arial Black: - / Arial 900 5; Arial Narrow: - / Segoe UI 400 5; fehlt: Arial Narrow",
                $"{string.Join("; ", facts)}; fehlt: {string.Join(", ", others.Missing)}");
        }
    }

    [Fact]
    public async Task Tables_and_charts_are_drawn_from_the_stored_values()
    {
        var (_, data) = await server.CreateAsync("create_pptx", JsonNode.Parse("""
            {
              "filename": "Deck",
              "slides": [
                {"title": "T", "table": [["A", "B"], ["x", 1.5], ["y", 2]]},
                {"title": "Säulen", "chart": {"type": "column", "categories": ["a", "b"], "series": {"s": [10, -10]}}},
                {"title": "Kreis", "chart": {"type": "pie", "categories": ["a", "b"], "series": {"s": [75, 25]}}},
                {"title": "x", "chart": {"type": "bar", "categories": ["a", "b"], "series": {"s": [1, 2], "t": [2, 3]}}},
                {"title": "x", "chart": {"type": "stacked_column", "categories": ["a", "b"], "series": {"s": [1, 2], "t": [2, 3]}}},
                {"title": "x", "chart": {"type": "line", "categories": ["a", "b"], "series": {"s": [1, null], "t": [2, 3]}}},
                {"title": "x", "chart": {"type": "area", "categories": ["a", "b"], "series": {"s": [1, 2]}}},
                {"title": "x", "chart": {"type": "doughnut", "categories": ["a", "b"], "series": {"s": [1, 2]}}}
              ]
            }
            """)!);
        var deck = new Presentation(Package.Load(data));
        var frame = deck.Shapes(deck.Slides[0]).Single(shape => shape.Node.Name.LocalName == "graphicFrame").OwnBox!.Value;
        var (left, top) = (frame.Left / 360_000.0, frame.Top / 360_000.0);
        var table = Draw(deck);
        Same(Accent, table.At(left + 0.05, top + 0.3)); // Kopfzeile
        Assert.NotEqual(table.At(left + 0.05, top + 1.4), table.At(left + 0.05, top + 2.5)); // Bänder

        // Eine Säule nach oben, eine nach unten
        var columns = Draw(deck, 2);
        var bars = Enumerable.Range(0, 1600).SelectMany(x => Enumerable.Range(0, 900).Where(y => columns.Bitmap.GetPixel(x, y) == Accent).Select(y => (X: x, Y: y))).ToList();
        var (up, down) = (bars.Where(point => point.X < 800).ToList(), bars.Where(point => point.X > 800).ToList());
        Assert.InRange(up.Max(point => point.Y) - down.Min(point => point.Y), -3, 3);
        Assert.InRange((up.Max(point => point.Y) - up.Min(point => point.Y)) / (double)(down.Max(point => point.Y) - down.Min(point => point.Y)), 0.97, 1.03);

        // Drei Viertel des Kreises
        var pie = Draw(deck, 3).Bitmap.Pixels.CountBy(color => color).ToDictionary();
        var others = pie.Where(entry => entry.Key != SKColors.White && entry.Key != Accent).Max(entry => entry.Value);
        Assert.InRange(pie[Accent] / (double)others, 2.7, 3.3);

        for (var number = 4; number <= 8; number++)
        {
            var drawn = Draw(deck, number);
            Assert.Empty(drawn.Hints);
            Assert.Contains(Accent, drawn.Bitmap.Pixels);
        }
    }

    [Fact]
    public void Colors_follow_the_theme()
    {
        var theme = new Theme("t", null, null);
        SKColor? Color(string xml) => theme.Color(XElement.Parse($"<x xmlns:a=\"{Ns.A}\">{xml}</x>"), new SKColor(0x4F, 0x81, 0xBD));
        // Werte, die PowerPoint selbst anzeigt
        Same(new SKColor(0x89, 0x89, 0x89), Color("<a:srgbClr val=\"000000\"><a:tint val=\"75000\"/></a:srgbClr>")!.Value);
        Same(new SKColor(0x38, 0x5D, 0x8A), Color("<a:schemeClr val=\"phClr\"><a:shade val=\"50000\"/></a:schemeClr>")!.Value);
        Same(new SKColor(0xDC, 0xE6, 0xF2), Color("<a:schemeClr val=\"phClr\"><a:lumMod val=\"20000\"/><a:lumOff val=\"80000\"/></a:schemeClr>")!.Value);
        Assert.Equal(0x80, Color("<a:prstClr val=\"dkBlue\"><a:alpha val=\"50000\"/></a:prstClr>")!.Value.Alpha);
        Assert.Null(Color("<a:foo/>"));
    }

    [Fact]
    public void Odd_files_do_no_harm()
    {
        var clock = Stopwatch.StartNew();
        var deck = Deck(
            Form("{1|1|4|2}", geometry: "gibtesnicht") + Form("<a:off x=\"-99999999999999\" y=\"0\"/><a:ext cx=\"99999999999999\" cy=\"1\"/>", Solid("zz"))
            + Form("{1|1|0|0}", "<a:ln w=\"99999999999\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:prstDash val=\"dot\"/></a:ln>", "line")
            + Form("{1|1|4|2}", "<a:solidFill><a:schemeClr val=\"-1\"/></a:solidFill>", text: "<a:p><a:r><a:t>x</a:t></a:r></a:p>")
            + "<p:sp/><p:pic><p:blipFill><a:blip r:embed=\"rId99\"/></p:blipFill><p:spPr/></p:pic><p:graphicFrame/>"
            + $"<p:sp><p:spPr><a:xfrm>{{1|1|4|4}}</a:xfrm><a:custGeom><a:gdLst><a:gd name=\"x\" fmla=\"*/ 1 1 0\"/><a:gd/></a:gdLst><a:pathLst><a:path w=\"1\"><a:arcTo wR=\"9999999999\" hR=\"1\" stAng=\"x\" swAng=\"99999999999\"/><a:lnTo/><a:close/></a:path></a:pathLst></a:custGeom>{Solid("00FF00")}</p:spPr></p:sp>",
            string.Concat(Enumerable.Repeat("<p:grpSp>", 60)) + Form("{1|1|4|2}") + string.Concat(Enumerable.Repeat("</p:grpSp>", 60)),
            Form("{1|1|0.01|2}", text: $"<a:bodyPr numCol=\"99\" lIns=\"9999999\"><a:normAutofit fontScale=\"0\"/></a:bodyPr><a:p><a:pPr marL=\"99999999999\" indent=\"-99999999999\"/><a:r><a:rPr sz=\"0\" spc=\"99999\"/><a:t>{new string('W', 5000)}</a:t></a:r></a:p>"));
        for (var number = 1; number <= 3; number++)
        {
            Assert.Equal(1600, Draw(deck, number).Bitmap.Width);
        }

        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(20));
    }
}

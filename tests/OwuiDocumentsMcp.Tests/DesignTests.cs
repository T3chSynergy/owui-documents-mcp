using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Farben, Schriften und Hintergrund einer Präsentation, gezeichnete Formen und das Folienformat.</summary>
public sealed class DesignTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private const string Slides = """
        [
          {"title": "Neuer Dienst", "subtitle": "Ein Beispiel"},
          {"title": "Ablauf", "content": "- planen\n- bauen"},
          {"title": "Dauer", "content": "Weniger Minuten", "chart": {"type": "column", "categories": ["alt", "neu"], "series": {"Minuten": [15, 8]}}},
          {"title": "Aufgaben", "table": [["Wer", "Was"], ["A", "planen"], ["B", "bauen"]]}
        ]
        """;

    private const string Dark = """{"background": "12142B", "text": "F4F1EA", "accent1": "C8324B", "accent2": "E9B44C"}""";

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private async Task<(Presentation Deck, JsonNode Answer)> CreateAsync(string call)
    {
        var arguments = JsonNode.Parse(call)!;
        arguments["filename"] = "x";
        var (answer, data) = await server.CreateAsync("create_pptx", arguments);
        return (new Presentation(Package.Load(data)), answer);
    }

    private async Task<string> DeckAsync(string slides = Slides) => (string)(await CreateAsync($$"""{"slides": {{slides}}}""")).Answer["file_id"]!;

    private static List<string> Texts(JsonNode answer, string key) => [.. (answer[key]?.AsArray() ?? []).Select(entry => (string)entry!)];

    private static IEnumerable<Shape> Shapes(Presentation deck, int slide) => deck.Shapes(deck.Slides[slide - 1]);

    private static SKBitmap Draw(Presentation deck, int number)
    {
        using var painter = new SlidePainter(deck);
        return SKBitmap.Decode(painter.Draw(number).Picture.Data);
    }

    private static int Count(SKBitmap bitmap, string color) => bitmap.Pixels.Count(pixel => pixel == SKColor.Parse(color));

    private string Upload(int width, int height, SKColor left, SKColor right)
    {
        using var bitmap = new SKBitmap(width, height);
        bitmap.Erase(right);
        bitmap.Erase(left, new SKRectI(0, 0, width / 2, height));
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return server.OpenWebUi.Put("a", "bild.png", data.ToArray());
    }

    [Fact]
    public async Task A_new_design_reaches_titles_charts_and_tables()
    {
        var template = await DeckAsync();
        var (deck, answer) = await CreateAsync($$"""{"template": "{{template}}", "design": {"colors": {{Dark}}, "heading_font": "Georgia", "body_font": "Verdana"} }""");

        // Alle Folien behalten ihre Elemente. Es gibt kein Bild und keinen Text, der nicht mehr zu bearbeiten ist.
        Assert.Equal(["Neuer Dienst", "Ablauf", "Dauer", "Aufgaben"], Enumerable.Range(1, 4).Select(slide => Shape.PlainText(Shapes(deck, slide).Single(shape => shape.IsTitle).Text)));
        Assert.DoesNotContain(deck.Package.Names, name => name.StartsWith("ppt/media/", StringComparison.Ordinal));
        using var start = Draw(deck, 1);
        Assert.True(DeckColor.Light(start.GetPixel(3, 3)) < 0.1);
        using var chart = Draw(deck, 3);
        Assert.Equal(SKColor.Parse("12142B"), chart.GetPixel(3, 3));
        Assert.True(Count(chart, "C8324B") > 20_000);
        Assert.Equal(0, Count(chart, "2F6DB5"));
        using var table = Draw(deck, 4);
        Assert.True(Count(table, "C8324B") > 10_000);

        // Das Dunkle bleibt die dunkle Farbe des Designs, sonst wäre Text in Tabellen hell auf hell.
        var master = deck.Package.Tree(deck.Layouts[0].Master);
        Assert.Equal(("dk1", "lt1", "dk2", "lt2"), (Map("bg1"), Map("tx1"), Map("bg2"), Map("tx2")));
        string? Map(string name) => master.Element(P + "clrMap")!.Get(name);
        Assert.Empty(Texts(answer, "warnings"));

        var overview = await server.ReadAsync("inspect_document", new { file = (string)answer["file_id"]! });
        Assert.Contains("Design: background 12142B, text F4F1EA", overview, StringComparison.Ordinal);
        Assert.Contains("accent1 C8324B", overview, StringComparison.Ordinal);
        Assert.Contains("heading font Georgia, body font Verdana", overview, StringComparison.Ordinal);

        // Und zurück: Ein helles Design tauscht die Zuordnung wieder.
        (deck, _) = await CreateAsync($$"""{"template": "{{(string)answer["file_id"]!}}", "design": {"colors": {"background": "FFFFFF", "text": "222222"} } }""");
        master = deck.Package.Tree(deck.Layouts[0].Master);
        Assert.Equal(("lt1", "dk1"), (Map("bg1"), Map("tx1")));
    }

    [Fact]
    public async Task Text_stays_readable_when_only_the_background_changes()
    {
        var (deck, answer) = await CreateAsync($$"""{"slides": {{Slides}}, "design": {"colors": {"background": "101820"} } }""");
        Assert.Contains(Texts(answer, "notes"), note => note.Contains("text color of the design became FFFFFF", StringComparison.Ordinal));
        using var slide = Draw(deck, 2);
        Assert.Equal(SKColor.Parse("101820"), slide.GetPixel(3, 3));
        Assert.True(Count(slide, "FFFFFF") > 100);
        // Die Titelfolie steht in der zweiten Hintergrundfarbe. Sie passt sich an, statt in der alten zu bleiben.
        using var start = Draw(deck, 1);
        Assert.Equal(SKColor.Parse("272F36"), start.GetPixel(3, 3));

        (_, answer) = await CreateAsync($$"""{"slides": {{Slides}}, "design": {"colors": {"background": "101820", "text": "303030"} } }""");
        Assert.Contains(Texts(answer, "warnings"), warning => warning.Contains("Text 303030 is hard to read on the background 101820", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Fixed_colors_and_fonts_are_named_and_can_be_replaced()
    {
        const string text = "<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr><a:latin typeface=\"Arial\"/></a:rPr><a:t>fest</a:t></a:r><a:r><a:rPr><a:latin typeface=\"Calibri Light\"/></a:rPr><a:t>alt</a:t></a:r></a:p>";
        var deck = SlideTests.Deck(SlideTests.Form("{2|2|10|5}", look: "<a:solidFill><a:srgbClr val=\"009b74\"><a:alpha val=\"50000\"/></a:srgbClr></a:solidFill>", text: text));
        var file = server.OpenWebUi.Put("a", "fest.pptx", deck.Package.Save());
        var (changed, answer) = await CreateAsync($$"""{"template": "{{file}}", "design": {"colors": {"accent1": "C8324B"}, "body_font": "Georgia"} }""");
        Assert.Contains(Texts(answer, "notes"), note => note.Contains("009B74 (\"Form\" in slide 1)", StringComparison.Ordinal));
        Assert.Contains(Texts(answer, "notes"), note => note.Contains("Arial (slide 1)", StringComparison.Ordinal));
        // Eine Schrift aus der Familie des Designs folgt ihm.
        Assert.Equal(["Arial", "+mn-lt"], changed.Package.Tree(changed.Slides[0]).Descendants(A + "latin").Select(node => node.Get("typeface")));

        (changed, answer) = await CreateAsync($$"""{"template": "{{file}}", "design": {"replace_colors": {"#009B74": "accent1"}, "replace_fonts": {"arial": "heading"} } }""");
        var slide = changed.Package.Tree(changed.Slides[0]);
        Assert.Empty(slide.Descendants(A + "srgbClr"));
        var fill = Shapes(changed, 1).Single().Format!.Element(A + "solidFill")!.Element(A + "schemeClr")!;
        Assert.Equal(("accent1", 50_000), (fill.Get("val"), fill.Element(A + "alpha").Int("val")));
        Assert.Equal("+mj-lt", slide.Descendants(A + "latin").First().Get("typeface"));

        // Zusammen mit neuen Farben oder Schriften für das Design ist eine unbekannte alte kein Fehler.
        (_, answer) = await CreateAsync($$"""{"template": "{{file}}", "design": {"colors": {"accent1": "C8324B"}, "replace_colors": {"123456": "accent1", "009B74": "accent1"}, "body_font": "Georgia", "replace_fonts": {"Verdana": "body", "Arial": "body"} } }""");
        Assert.Equal(["design.replace_colors: nothing sets 123456 directly", "design.replace_fonts: no text sets the font 'Verdana' directly"], Texts(answer, "notes").Select(note => note.Split('.')[0] + "." + note.Split('.')[1]).Order());

        await server.RefuseAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "template": "{{file}}", "design": {"replace_colors": {"123456": "accent1"} } }""")!, "nothing has the fixed color 123456. There are: 009B74 (\"Form\" in slide 1)");
        await server.RefuseAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "template": "{{file}}", "design": {"replace_fonts": {"Verdana": "body"} } }""")!, "There are: Arial, Calibri Light");
    }

    [Fact]
    public async Task Backgrounds_lie_behind_the_content()
    {
        var template = await DeckAsync();
        var image = Upload(400, 400, new SKColor(0x20, 0x08, 0x10), new SKColor(0x10, 0x08, 0x20));
        var (deck, answer) = await CreateAsync($$"""
            {
              "template": "{{template}}",
              "design": {"background": {"gradient": ["1B1030", "0A1020"]} },
              "change_backgrounds": [{"slides": "1", "image": "{{image}}", "hide_graphics": true}, {"slides": [2], "color": "F5F5F5"}],
              "slides": [{"title": "Danke", "background": {"diagram": "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 160 90'><rect width='160' height='90' fill='#300010'/><circle cx='120' cy='40' r='20' fill='#a02030'/></svg>"} }]
            }
            """);
        var title = deck.Package.Tree(deck.Slides[0]);
        Assert.Equal("0", title.Get("showMasterSp"));
        // Ein quadratisches Bild verliert oben und unten etwas, statt breit gezogen zu werden.
        var crop = title.Descendants(A + "srcRect").Single();
        Assert.Equal((21_875, 21_875, null), (crop.Int("t"), crop.Int("b"), crop.Get("l")));
        Assert.All(Enumerable.Range(1, 5), slide => Assert.DoesNotContain(Shapes(deck, slide), shape => shape.Node.Name == P + "pic"));

        using var first = Draw(deck, 1);
        Assert.Equal((new SKColor(0x20, 0x08, 0x10), new SKColor(0x10, 0x08, 0x20)), (first.GetPixel(5, 5), first.GetPixel(first.Width - 5, 5)));
        using var second = Draw(deck, 2);
        Assert.Equal(SKColor.Parse("F5F5F5"), second.GetPixel(5, 5));
        using var third = Draw(deck, 3);
        Assert.True(third.GetPixel(5, 5).Red > third.GetPixel(5, third.Height - 5).Red);
        using var last = Draw(deck, 5);
        Assert.Equal(SKColor.Parse("300010"), last.GetPixel(5, 5));

        // Text in den Farben des Designs ist überall lesbar, auch auf der hellen Folie zwischen den dunklen.
        static int Bright(SKBitmap bitmap) => bitmap.Pixels.Count(pixel => DeckColor.Light(pixel) > 0.8);
        Assert.True(Bright(first) > 100);
        Assert.True(second.Pixels.Count(pixel => DeckColor.Light(pixel) < 0.05) > 100);
        Assert.True(Bright(third) > 100);
        Assert.Contains(Texts(answer, "notes"), note => note.StartsWith("All slides: text in design colors became light", StringComparison.Ordinal));
        Assert.Contains(Texts(answer, "notes"), note => note.StartsWith("Slide 2: text in design colors became dark", StringComparison.Ordinal));
        Assert.Contains("(layout \"Title Slide\", own background)", await server.ReadAsync("read_pptx", new { file = (string)answer["file_id"]!, slides = "1" }), StringComparison.Ordinal);

        // Ohne eigenen Hintergrund gilt wieder der gemeinsame, und das Bild verschwindet aus der Datei.
        (deck, _) = await CreateAsync($$"""{"template": "{{(string)answer["file_id"]!}}", "change_backgrounds": [{"slides": "1", "color": "none", "hide_graphics": false}]}""");
        Assert.Null(deck.Package.Tree(deck.Slides[0]).Descendants(P + "bg").FirstOrDefault());
        Assert.Null(deck.Package.Tree(deck.Slides[0]).Get("showMasterSp"));
        Assert.Single(deck.Package.Names, name => name.StartsWith("ppt/media/", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Only_text_that_became_unreadable_changes()
    {
        var template = await DeckAsync();
        var image = Upload(160, 90, new SKColor(0x20, 0x08, 0x10), new SKColor(0x10, 0x08, 0x20));
        var (deck, answer) = await CreateAsync($$"""{"template": "{{template}}", "change_backgrounds": [{"slides": "1,2", "image": "{{image}}"}]}""");
        // Die Titelfolie schreibt schon hell, die andere dunkel.
        Assert.Equal(["masterClrMapping", "overrideClrMapping"], deck.Slides.Take(2).Select(part => deck.Package.Tree(part).Element(P + "clrMapOvr")!.Elements().Single().Name.LocalName));
        Assert.StartsWith("Slide 2: text in design colors became light", Assert.Single(Texts(answer, "notes")), StringComparison.Ordinal);
        Assert.Empty(Texts(answer, "warnings"));

        // Zwei dunkle Felder mit Text in der Hintergrundfarbe sind im dunklen Design kaum zu lesen. Das ist kein Grund, auf
        // der Folie "text" und "background" zu vertauschen, denn die Textfarbe passt zum Hintergrund.
        const string white = "<a:bodyPr/><a:p><a:r><a:rPr lang=\"de-DE\" sz=\"1800\"><a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill></a:rPr><a:t>Feld</a:t></a:r></a:p>";
        const string dark = "<a:solidFill><a:srgbClr val=\"321625\"/></a:solidFill>";
        var fields = SlideTests.Deck(SlideTests.Form("{2|2|10|5}", look: dark, text: white) + SlideTests.Form("{2|9|10|5}", look: dark, text: white));
        (deck, answer) = await CreateAsync($$"""
            {
              "template": "{{server.OpenWebUi.Put("a", "felder.pptx", fields.Package.Save())}}", "design": {"colors": {"background": "100C17", "text": "F2E8EE"} },
              "change_backgrounds": [{"slides": "1", "gradient": ["0A0812", "30131F"]}]
            }
            """);
        Assert.Empty(deck.Package.Tree(deck.Slides[0]).Descendants(A + "overrideClrMapping"));
        Assert.StartsWith("Slide 1: hard to read is now \"Form\" with text 100C17 on 321625", Assert.Single(Texts(answer, "warnings")), StringComparison.Ordinal);

        // Eine feste Farbe kann der Server nicht mitnehmen, aber nennen.
        (_, answer) = await CreateAsync($$"""
            {
              "template": "{{template}}", "change_shapes": [{"slide": 2, "shape": "Title 1", "font_color": "202020"}],
              "change_backgrounds": [{"slides": "2", "color": "101010"}]
            }
            """);
        Assert.StartsWith("Slide 2: hard to read is now \"Title 1\" with text 202020 on 101010.", Assert.Single(Texts(answer, "warnings")), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Text_drawn_into_pictures_and_lost_titles_are_reported()
    {
        const string code = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 160 90'><rect width='160' height='90' fill='#101020'/><text x='10' y='20' fill='#fff'>Der <tspan>Ablauf</tspan></text></svg>";
        var template = await DeckAsync();
        var (_, answer) = await CreateAsync($$"""
            {
              "template": "{{template}}", "change_shapes": [{"slide": 2, "shape": "Title 1", "delete": true}],
              "add_shapes": [{"slide": 2, "diagram": "{{code}}", "left": 0, "top": 0, "width": 33.867, "height": 19.05, "behind": true}],
              "change_backgrounds": [{"slides": "3", "diagram": "{{code}}"}]
            }
            """);
        var warnings = Texts(answer, "warnings");
        Assert.Contains(warnings, warning => warning.StartsWith("Slide 2: its title \"Ablauf\" is deleted", StringComparison.Ordinal));
        Assert.Contains(warnings, warning => warning.StartsWith("Slide 2: \"Picture 4\" covers the slide and contains text (\"Der Ablauf\")", StringComparison.Ordinal));
        Assert.Contains(warnings, warning => warning.StartsWith("change_backgrounds[0].diagram draws text into the picture", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Cards_lines_and_colors_use_the_design()
    {
        var template = await DeckAsync();
        var (deck, answer) = await CreateAsync($$"""
            {
              "template": "{{template}}",
              "add_shapes": [
                {"slide": 2, "shape": "rounded_rectangle", "left": 18, "top": 5, "width": 12, "height": 6, "fill": "background2", "line_color": "accent2", "line_width": 1.5, "behind": true},
                {"slide": 2, "text": "Auf der Karte", "left": 19, "top": 6, "width": 9, "font_color": "text2", "font": "heading"},
                {"slide": 2, "shape": "ellipse", "text": "**1**", "left": 18, "top": 12, "width": 3, "height": 3, "fill": "text2", "opacity": 80},
                {"slide": 2, "shape": "arrow", "left": 22, "top": 13.5, "width": 5, "height": 0, "line_color": "C00000", "line_width": 3}
              ],
              "change_shapes": [{"slide": 2, "shape": "Title 1", "font_color": "accent1", "font": "Georgia", "align": "center", "vertical_align": "bottom", "fill": "FFF0F0"}]
            }
            """);
        // Text auf einer Karte ist gewollt und keine Warnung wert.
        Assert.Empty(Texts(answer, "warnings"));
        var shapes = Shapes(deck, 2).ToList();
        Assert.Equal("Shape 4", shapes[0].Name);
        Assert.Equal("roundRect", shapes[0].Format!.Element(A + "prstGeom")!.Get("prst"));
        var title = shapes.Single(shape => shape.IsTitle);
        Assert.Equal("Ablauf", Shape.PlainText(title.Text));
        Assert.Equal(("ctr", "b", "Georgia", "accent1"), (
            title.Text!.Descendants(A + "pPr").Single().Get("algn"), title.Text!.Element(A + "bodyPr")!.Get("anchor"),
            title.Text!.Descendants(A + "r").Single().Descendants(A + "latin").Single().Get("typeface"), title.Text!.Descendants(A + "r").Single().Descendants(A + "schemeClr").Single().Get("val")));
        // Auf der dunklen Fläche ist der Text von selbst hell.
        Assert.Equal("bg1", shapes.Single(shape => Shape.PlainText(shape.Text) == "1").Text!.Descendants(A + "r").Single().Descendants(A + "schemeClr").Single().Get("val"));
        Assert.Equal(P + "cxnSp", shapes[^1].Node.Name);

        using var slide = Draw(deck, 2);
        SKColor At(double left, double top) => slide.GetPixel((int)(left * slide.Width / 33.867), (int)(top * slide.Height / 19.05));
        Assert.Equal((SKColor.Parse("F3F5F8"), SKColor.Parse("C00000")), (At(20, 10), At(24, 13.5)));
        Assert.Contains("(auto shape, at 18.0/5.0 cm, 12.0 × 6.0 cm, fill background2)", await server.ReadAsync("read_pptx", new { file = (string)answer["file_id"]!, slides = "2" }), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("""{"add_shapes": [{"slide": 1, "shape": "line", "left": 1, "top": 1, "width": 5}]}""", "A horizontal line has height 0")]
    [InlineData("""{"add_shapes": [{"slide": 1, "shape": "line", "text": "x", "left": 1, "top": 1, "width": 5, "height": 0}]}""", "a line takes no text")]
    [InlineData("""{"add_shapes": [{"slide": 1, "text": "x", "fill": "rot"}]}""", "'rot' is not a color. Use a color of the design (background, text")]
    [InlineData("""{"change_shapes": [{"slide": 4, "shape": "Table 3", "fill": "accent2"}]}""", "Its colors come from the design")]
    [InlineData("""{"change_shapes": [{"slide": 2, "shape": "Title 1", "opacity": 50}]}""", "opacity goes with a fill color")]
    [InlineData("""{"design": {"colors": {"primary": "C00000"}}}""", "there is no color 'primary'. Use: background, text")]
    [InlineData("""{"design": {"colors": {"accent1": "accent2"}}}""", "'accent2' is not a color. Use hex")]
    [InlineData("""{"design": {"background": {"color": "text", "gradient": ["000000", "111111"]}}}""", "design.background has color and gradient")]
    [InlineData("""{"change_backgrounds": [{"slides": "1"}]}""", "change_backgrounds[0] has nothing to show")]
    [InlineData("""{"change_backgrounds": [{"slides": "9", "color": "text"}]}""", "9")]
    [InlineData("""{"slide_size": "4:3", "replace": {"a": "b"}}""", "this tool cannot change the size of an existing presentation")]
    public async Task Mistakes_are_explained(string call, string hint)
    {
        var arguments = JsonNode.Parse(call)!;
        (arguments["filename"], arguments["template"]) = ("x", await DeckAsync());
        await server.RefuseAsync("create_pptx", arguments, hint);
    }

    [Fact]
    public async Task New_presentations_can_be_4_to_3()
    {
        var (deck, answer) = await CreateAsync($$"""{"slide_size": "4:3", "slides": {{Slides}} }""");
        Assert.Equal((9_144_000, 6_858_000), (deck.Width, deck.Height));
        Assert.Empty(Texts(answer, "warnings"));
        foreach (var (part, layout) in deck.Slides.Select(part => (part, deck.LayoutOf(part))))
        {
            Assert.All(deck.Shapes(part).Select(shape => deck.Position(shape, layout)), box => Assert.InRange(box.Left + box.Width, 1, deck.Width));
        }

        var (wide, _) = await CreateAsync($$"""{"slide_size": "16:9", "slides": {{Slides}} }""");
        Assert.Equal((12_192_000, 6_858_000), (wide.Width, wide.Height));
    }

    [Fact]
    public async Task Changing_a_prepared_template_is_mentioned()
    {
        var name = (await server.ReadAsync("list_templates", new { })).Split('\n').First(line => line.Contains(".pptx", StringComparison.Ordinal)).Split(' ')[1];
        var (deck, answer) = await CreateAsync($$"""{"template": "{{name}}", "slides": [{"title": "Neu", "content": "- x"}], "design": {"colors": {"accent1": "C8324B"} } }""");
        Assert.Contains(Texts(answer, "notes"), note => note.StartsWith($"The design of the prepared template \"{name}\" was changed.", StringComparison.Ordinal));
        Assert.Equal("Neu", Shape.PlainText(Shapes(deck, deck.Slides.Count).Single(shape => shape.IsTitle).Text));
    }
}

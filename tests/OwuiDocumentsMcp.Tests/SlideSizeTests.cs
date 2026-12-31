using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using OwuiDocumentsMcp.PowerPoint.Drawing;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Wechsel zwischen 16:9 und 4:3. Maße in cm, eine Folie ist 33,867 oder 25,4 breit und immer 19,05 hoch.</summary>
public sealed class SlideSizeTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private const string Pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private async Task<(Presentation Deck, JsonNode Answer)> ConvertAsync(Presentation deck, string size = "4:3", string more = "")
    {
        var file = server.OpenWebUi.Put("a", "alt.pptx", deck.Package.Save());
        var (answer, data) = await server.CreateAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "template": "{{file}}", "slide_size": "{{size}}"{{more}} }""")!);
        return (new Presentation(Package.Load(data)), answer);
    }

    private static string Texts(JsonNode answer, string key) => string.Join('\n', answer[key]?.AsArray().Select(entry => (string)entry!) ?? []);

    private static Shape Find(Presentation deck, string name, int slide = 1) =>
        new(Presentation.Tree(deck.Package.Tree(deck.Slides[slide - 1]))!.Descendants().Single(node => node.Name.LocalName == "cNvPr" && node.Get("name") == name).Parent!.Parent!);

    /// <summary>Prüft eine Lage in cm auf einen Millimeter genau.</summary>
    private static void At(Box? box, double left, double top, double width, double height)
    {
        var now = new[] { box!.Value.Left, box.Value.Top, box.Value.Width, box.Value.Height }.Select(value => value / 360_000.0).ToArray();
        Assert.True(now.Zip([left, top, width, height]).All(pair => Math.Abs(pair.First - pair.Second) < 0.1), $"{left}|{top}|{width}|{height} erwartet, {string.Join('|', now.Select(value => value.ToString("0.00")))} gefunden");
    }

    private static string Form(string name, string place, string geometry = "rect", string text = "", int id = 9, string turn = "", string look = "<a:solidFill><a:srgbClr val=\"336699\"/></a:solidFill>", string body = "") =>
        $"""
        <p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm {turn}>{place}</a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>{look}</p:spPr>
        {(text.Length > 0 ? $"<p:txBody><a:bodyPr>{body}</a:bodyPr><a:p><a:r><a:rPr lang=\"de-DE\" sz=\"1800\"/><a:t>{text}</a:t></a:r></a:p></p:txBody>" : "")}</p:sp>
        """;

    private static string Picture(string name, string place, string crop = "") =>
        $"""
        <p:pic><p:nvPicPr><p:cNvPr id="8" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPixel"/>{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm>{place}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>
        """;

    private static Presentation Deck(params string[] slides)
    {
        var deck = SlideTests.Deck([.. slides.Select(slide => slide.Replace("rIdPixel", "rId77", StringComparison.Ordinal))]);
        foreach (var part in deck.Slides)
        {
            var id = Pictures.Add(deck.Package, part, Convert.FromBase64String(Pixel), ImageInfo.Read(Convert.FromBase64String(Pixel))!);
            foreach (var blip in deck.Package.Tree(part).Descendants(A + "blip"))
            {
                blip.Set(Ns.R + "embed", id);
            }
        }

        return deck;
    }

    [Fact]
    public async Task Text_gets_narrower_and_pictures_keep_their_proportions()
    {
        var deck = Deck(
            Form("Karte", "{2|4|12|6}", "roundRect", "Kurz") + Form("Punkt", "{3|5|2|2}", "ellipse", id: 10) + Picture("Bild", "{18|4|12|8}") + Form("Marke", "{23|7|2|2}", text: "A", id: 11)
            + Form("Pfeil", "{2|14|8|2}", "rightArrow", id: 12));
        var (now, answer) = await ConvertAsync(deck);

        Assert.Equal((9_144_000, 6_858_000, "screen4x3"), (now.Width, now.Height, now.Root.Element(P + "sldSz")!.Get("type")));
        At(Find(now, "Karte").OwnBox, 1.5, 4, 9, 6);
        At(Find(now, "Pfeil").OwnBox, 1.5, 14, 6, 2);
        // Der Punkt bleibt rund und dort auf der Karte, wo er war.
        var point = Find(now, "Punkt").OwnBox!.Value;
        Assert.InRange(point.Width - point.Height, -2, 2);
        At(point, 2.25, 5.13, 1.5, 1.5);
        // Das Bild behält 3:2, die Marke darauf ihre Stelle im Bild.
        var picture = Find(now, "Bild").OwnBox!.Value;
        At(picture, 13.5, 4.72, 9, 6);
        var mark = Find(now, "Marke").OwnBox!.Value;
        Assert.Equal(6 / 12.0, (mark.Left + (mark.Width / 2.0) - picture.Left) / picture.Width, 2);
        Assert.Equal(4 / 8.0, (mark.Top + (mark.Height / 2.0) - picture.Top) / picture.Height, 2);
        Assert.Contains("The slides are now 25.4 × 19.1 cm, before 33.9 × 19.1 cm.", Texts(answer, "notes"), StringComparison.Ordinal);
        Assert.DoesNotContain("cropped", Texts(answer, "warnings"), StringComparison.Ordinal);
    }

    [Fact]
    public async Task On_wider_slides_pictures_keep_their_size()
    {
        var (narrow, _) = await ConvertAsync(Deck(Form("Text", "{2|4|12|6}", text: "Kurz") + Picture("Bild", "{25.867|4|6|8}")));
        var (wide, _) = await ConvertAsync(narrow, "16:9");
        Assert.Equal((12_192_000, 6_858_000, null), (wide.Width, wide.Height, wide.Root.Element(P + "sldSz")!.Get("type")));
        At(Find(wide, "Text").OwnBox, 2, 4, 12, 6);
        var (before, after) = (Find(narrow, "Bild").OwnBox!.Value, Find(wide, "Bild").OwnBox!.Value);
        Assert.Equal((before.Width, before.Height), (after.Width, after.Height));
        // Der Abstand zum rechten Rand wächst nicht so, dass das Bild in der Luft hängt.
        Assert.InRange((wide.Width - after.Left - after.Width) / 360_000.0, 1.4, 2.2);
    }

    [Fact]
    public async Task Pictures_up_to_the_edge_are_cropped()
    {
        var deck = Deck(Picture("Voll", "{0|0|33.867|19.05}", "<a:srcRect l=\"10000\" r=\"10000\"/>"), Picture("Halb", "{16.867|0|17|19.05}"));
        deck.Package.Tree(deck.Slides[1]).Element(P + "cSld")!.AddFirst(XElement.Parse(
            $"<p:bg xmlns:p=\"{P}\" xmlns:a=\"{A}\" xmlns:r=\"{Ns.R}\"><p:bgPr><a:blipFill><a:blip r:embed=\"{deck.Package.Tree(deck.Slides[1]).Descendants(A + "blip").Single().Get(Ns.R + "embed")}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>"));
        var (now, answer) = await ConvertAsync(deck);

        At(Find(now, "Voll").OwnBox, 0, 0, 25.4, 19.05);
        // Von den sichtbaren 80 % bleiben drei Viertel, also 60 %. Was schon abgeschnitten war, bleibt es.
        var crop = Find(now, "Voll").Node.Descendants(A + "srcRect").Single();
        Assert.Equal((20_000, 20_000, null), (crop.Int("l"), crop.Int("r"), crop.Get("t")));
        At(Find(now, "Halb", 2).OwnBox, 12.65, 0, 12.75, 19.05);
        Assert.Equal(12_500, now.Package.Tree(now.Slides[1]).Descendants(P + "bg").Descendants(A + "srcRect").Single().Int("l"), 1.0);
        Assert.Contains("were cropped, not stretched: Slide 1: \"Voll\"; Slide 2: the background, \"Halb\".", Texts(answer, "warnings"), StringComparison.Ordinal);

        // Auf breiteren Folien fällt oben und unten etwas weg.
        (now, _) = await ConvertAsync(now, "16:9");
        Assert.Equal(12_500, Find(now, "Voll").Node.Descendants(A + "srcRect").Single().Int("t"), 1.0);
    }

    [Fact]
    public async Task Groups_lines_tables_and_turned_shapes_follow()
    {
        const string group = """
            <p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Gruppe"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>{2|2|12|4}<a:chOff x="0" y="0"/><a:chExt cx="8640000" cy="2880000"/></a:xfrm></p:grpSpPr>
            """;
        const string line = """
            <p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="Linie"/><p:cNvCxnSpPr><a:stCxn id="31" idx="4"/><a:endCxn id="32" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>
            <p:spPr><a:xfrm>{20|6|0|4}</a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>
            """;
        const string table = """
            <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="Tabelle"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{2|10|12|2}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2880000"/><a:gridCol w="1440000"/></a:tblGrid><a:tr h="720000"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
            """;
        // In der Gruppe gilt ein eigener Maßstab: 24 cm innen sind 12 cm auf der Folie.
        var deck = Deck(
            group + Form("Innen", "{0|0|16|8}", text: "Text", id: 21) + Form("Kreis", "{18|2|4|4}", "ellipse", id: 22) + "</p:grpSp>"
            + Form("Oben", "{18|2|4|4}", "ellipse", id: 31) + Form("Unten", "{16|10|8|2}", id: 32) + line + table + Form("Gedreht", "{26|8|6|2}", text: "Hoch", id: 41, turn: "rot=\"5400000\""));
        var (now, _) = await ConvertAsync(deck);

        At(Find(now, "Gruppe").OwnBox, 1.5, 2, 9, 4);
        At(Find(now, "Innen").OwnBox, 0, 0, 12, 8);
        var circle = Find(now, "Kreis").OwnBox!.Value;
        Assert.InRange(circle.Width - circle.Height, -2, 2);
        Assert.Equal(18 * 360_000, Find(now, "Gruppe").Node.Descendants(A + "chExt").Single().Long("cx"), 10.0);
        var table2 = Find(now, "Tabelle").Node;
        Assert.Equal([2_160_000, 1_080_000], table2.Descendants(A + "gridCol").Select(column => column.Long("w")));
        // Um 90 Grad gedreht ist die Höhe die sichtbare Breite: Mitte bei 29|9, sichtbar 2 breit und 6 hoch.
        At(Find(now, "Gedreht").OwnBox, 21.75 - 3, 9 - 0.75, 6, 1.5);
        // Die Linie reicht wieder vom Kreis, der kleiner geworden ist, bis zur Fläche darunter.
        var (top, end) = (Find(now, "Oben").OwnBox!.Value, Find(now, "Linie").OwnBox!.Value);
        Assert.InRange(end.Top - top.Top - top.Height, -4, 4);
        Assert.InRange(end.Top + end.Height - (10 * 360_000), -4, 4);
        Assert.InRange(end.Left - (15 * 360_000), -4, 4);
    }

    [Fact]
    public async Task Problems_are_solved_or_named()
    {
        var text = string.Join(' ', Enumerable.Repeat("Ein Satz mit einigen Wörtern.", 9));
        var deck = Deck(
            Form("Voll", "{2|4|12|6}", text: text),
            // Wort und Wortpaare passen vorher mit jeder Ersatzschrift in eine Zeile und danach mit keiner.
            Form("Breit", "{2|4|8.7|2}", text: "Mitarbeiterversammlung"),
            Form("Wächst", "{2|4|9|2}", text: "Mitarbeiter Versammlung Mitarbeiter Versammlung", body: "<a:spAutoFit/>") + Form("Darunter", "{2|6.2|9|2}", id: 10),
            Form("Gelöscht", "{2|4|12|6}", text: text));
        var (now, answer) = await ConvertAsync(deck, more: """, "delete_slides": "4" """);

        var notes = Texts(answer, "notes");
        Assert.Matches("Text made smaller to fit: Slide 1: \"Voll\" \\d\\d %; Slide 2: \"Breit\" \\d\\d %", notes);
        using var painter = new SlidePainter(now);
        painter.Measure(1);
        Assert.DoesNotContain(painter.Texts, entry => entry.Need > entry.Room + SlidePainter.Tolerance);
        painter.Measure(2);
        Assert.DoesNotContain(painter.Texts, entry => entry.Broken is not null);
        var warnings = Texts(answer, "warnings");
        Assert.Contains("Slide 3: \"Wächst\" and \"Darunter\" now overlap.", warnings, StringComparison.Ordinal);
        Assert.True(Find(now, "Wächst", 3).OwnBox!.Value.Height > 2 * 360_000);
        Assert.DoesNotContain("Gelöscht", notes + warnings, StringComparison.Ordinal);

        // Mehr als 30 % kleiner macht der Server Text nicht. Dann erfährt das Modell, was nicht passt.
        const string table = """
            <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="Tabelle"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{2|10|6|2}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2016000"/></a:tblGrid><a:tr h="720000"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1800"/><a:t>Zusammenfassung</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
            """;
        (_, answer) = await ConvertAsync(Deck(Form("Zahlen", "{2|2|1.52|1}", text: "12.345", body: "", id: 10).Replace("sz=\"1800\"", "sz=\"1000\"", StringComparison.Ordinal) + table));
        warnings = Texts(answer, "warnings");
        Assert.Contains("the word \"12.345\" in \"Zahlen\" is wider than its box and breaks in the middle", warnings, StringComparison.Ordinal);
        Assert.Contains("the word \"Zusammenfassung\" in \"Tabelle\" is wider than its box", warnings, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Master_layouts_and_notes_follow()
    {
        var (_, data) = await server.CreateAsync("create_pptx", JsonNode.Parse("""
            {"filename": "x", "slides": [{"title": "Start", "subtitle": "x"}, {"title": "Inhalt", "content": "- eins", "content_right": "- zwei", "notes": "Sagen"}]}
            """)!);
        var deck = new Presentation(Package.Load(data));
        var master = Presentation.Tree(deck.Package.Tree(deck.Layouts[0].Master))!;
        master.Add(XElement.Parse($"<x xmlns:a=\"{A}\" xmlns:p=\"{P}\">{Logo("Logofeld", 28, 0, 5.867, 2, "")}{Logo("Logotext", 28.2, 0.4, 3.8, 1.2, "Musterwerke")}</x>").Elements());
        static string Logo(string name, double left, double top, double width, double height, string text) =>
            Form(name, FormattableString.Invariant($"<a:off x=\"{left * 360_000:0}\" y=\"{top * 360_000:0}\"/><a:ext cx=\"{width * 360_000:0}\" cy=\"{height * 360_000:0}\"/>"), text: text, id: name.Length + 90);

        var before = deck.Layouts.ToDictionary(layout => layout.Name, layout => layout.Placeholders.Where(shape => shape.Type != "pic").Select(shape => shape.OwnBox).ToList());
        var (now, answer) = await ConvertAsync(deck);

        foreach (var layout in now.Layouts)
        {
            Assert.All(before[layout.Name].Zip(layout.Placeholders.Where(shape => shape.Type != "pic").Select(shape => shape.OwnBox)).Where(pair => pair.First is not null), pair =>
            {
                Assert.Equal(pair.First!.Value.Left * 0.75, pair.Second!.Value.Left, 2.0);
                Assert.Equal((pair.First.Value.Top, pair.First.Value.Height), (pair.Second.Value.Top, pair.Second.Value.Height));
            });
        }

        // Ein Platzhalter für Bilder behält seine Proportionen, damit er zum Bild darin passt.
        var frames = now.Layouts.SelectMany(layout => layout.Placeholders).Where(shape => shape.Type == "pic").Select(shape => shape.OwnBox!.Value).ToList();
        var old = new Presentation(Package.Load(data)).Layouts.SelectMany(layout => layout.Placeholders).Where(shape => shape.Type == "pic").Select(shape => shape.OwnBox!.Value).ToList();
        Assert.All(old.Zip(frames), pair => Assert.Equal(pair.First.Width / (double)pair.First.Height, pair.Second.Width / (double)pair.Second.Height, 0.01));

        // Platzhalter erben ihre Lage weiter, statt eigene Maße zu bekommen.
        Assert.All(now.Slides.SelectMany(now.Shapes).Where(shape => shape.Placeholder is not null), shape => Assert.Null(shape.OwnBox));
        // Das Logo bleibt in der Ecke, wird als Ganzes kleiner, und sein Text bricht nicht um.
        var logo = now.Shapes(now.Layouts[0].Master).Single(shape => shape.Name == "Logofeld").OwnBox!.Value;
        At(logo, 21, 0, 4.4, 1.5);
        Assert.Contains("Master and layouts: \"Logotext\"", Texts(answer, "notes"), StringComparison.Ordinal);
        Assert.Equal("", Texts(answer, "warnings"));

        var image = now.Shapes(now.NotesOf(now.Slides[1])!).Concat(now.Package.Related(now.Main, "notesMaster").SelectMany(now.Shapes)).Where(shape => shape.Type == "sldImg").Select(shape => shape.OwnBox).OfType<Box>().ToList();
        Assert.NotEmpty(image);
        Assert.All(image, box => Assert.Equal(4 / 3.0, box.Width / (double)box.Height, 0.02));
    }

    [Fact]
    public async Task The_same_size_changes_nothing_and_other_changes_use_the_new_size()
    {
        var deck = Deck(Form("Feld", "{2|4|12|6}", text: "Kurz"));
        var (same, answer) = await ConvertAsync(deck, "16:9");
        At(Find(same, "Feld").OwnBox, 2, 4, 12, 6);
        Assert.Contains("The slides already are 16:9", Texts(answer, "notes"), StringComparison.Ordinal);

        var (now, _) = await ConvertAsync(deck, "4:3", """, "change_shapes": [{"slide": 1, "shape": "Feld", "left": 1, "width": 23}], "slides": [{"title": "Neu", "content": "- x"}]""");
        At(Find(now, "Feld").OwnBox, 1, 4, 23, 6);
        var added = now.Shapes(now.Slides[1]).Single(shape => shape.IsTitle);
        Assert.InRange(now.Position(added, now.LayoutOf(now.Slides[1])).Width, 1, now.Width);

        var name = (await server.ReadAsync("list_templates", new { })).Split('\n').First(line => line.Contains(".pptx", StringComparison.Ordinal)).Split(' ')[1];
        var (other, _) = await server.CreateAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "template": "{{name}}", "slide_size": "4:3", "slides": [{"title": "Neu", "content": "- x"}]}""")!);
        Assert.Contains($"The prepared template \"{name}\" has another slide size.", Texts(other, "notes"), StringComparison.Ordinal);
    }
}

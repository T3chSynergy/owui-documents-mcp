using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Neue Textfelder, Tabellen, Diagramme und Bilder auf vorhandenen Folien.</summary>
public sealed class SlideAddTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private const long Cm = 360_000;

    private const string Chart = """{"type": "column", "title": "Umsatz", "categories": ["Q1", "Q2"], "series": {"2026": [1, 2]}}""";

    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private static string Placeholder(int id, string name, string kind, params string[] lines) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{name}\"/><p:cNvSpPr/><p:nvPr>{kind}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>"
        + (lines.Length == 0 ? "<a:p/>" : string.Concat(lines.Select(line => $"<a:p><a:r><a:t>{line}</a:t></a:r></a:p>"))) + "</p:txBody></p:sp>";

    private static string Title(string text) => Placeholder(2, "Titel", "<p:ph type=\"title\"/>", text);

    private static string Body(params string[] lines) => Placeholder(3, "Inhalt", "<p:ph idx=\"1\"/>", lines);

    /// <summary>Eine gefüllte Fläche, Maße in cm.</summary>
    private static string Block(string name, string place) =>
        SlideTests.Form(place, look: "<a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill>").Replace("name=\"Form\"", $"name=\"{name}\"", StringComparison.Ordinal);

    /// <summary>Ein Bild, das sich auch zeichnen lässt.</summary>
    private string Upload(int width, int height)
    {
        using var bitmap = new SKBitmap(width, height);
        bitmap.Erase(new SKColor(0x2F, 0x6E, 0xB5));
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return server.OpenWebUi.Put("a", "bild.png", data.ToArray());
    }

    private string Put(Presentation deck) => server.OpenWebUi.Put("a", "deck.pptx", deck.Package.Save());

    private async Task<(Presentation Deck, JsonNode Answer)> EditAsync(string template, string changes)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", template);
        var (answer, data) = await server.CreateAsync("create_pptx", call);
        return (new Presentation(Package.Load(data)), answer);
    }

    private static List<string> Added(JsonNode answer) => [.. answer["added_shapes"]!.AsArray().Select(entry => (string)entry!)];

    /// <summary>Der Name in einem Eintrag von added_shapes.</summary>
    private static string NameIn(string entry) => entry.Split('"')[1];

    private static Shape Find(Presentation deck, int slide, string name) =>
        Shape.In(Presentation.Tree(deck.Package.Tree(deck.Slides[slide - 1]))).Single(shape => shape.Name == name);

    private static Box BoxOf(Presentation deck, int slide, string name) => Find(deck, slide, name).OwnBox!.Value;

    private static bool Overlap(Box one, Box other) =>
        one.Left < other.Left + other.Width && other.Left < one.Left + one.Width && one.Top < other.Top + other.Height && other.Top < one.Top + one.Height;

    private static SKBitmap Draw(Presentation deck, int number)
    {
        using var painter = new SlidePainter(deck);
        return SKBitmap.Decode(painter.Draw(number).Picture.Data);
    }

    [Fact]
    public async Task New_elements_stand_where_the_call_says()
    {
        // Am Ende der Folie steht etwas, hinter dem laut Schema nichts mehr kommen darf, und ein Name ist schon vergeben.
        var deck = SlideTests.Deck(
            Title("Umsatz") + Block("TextBox 9", "{27|1|4|2}") + "<p:extLst><p:ext uri=\"{C183D7F6-B498-43B3-948B-1728B52AA6E4}\"><x:test xmlns:x=\"urn:test\"/></p:ext></p:extLst>");
        var template = Put(deck);
        var (result, answer) = await EditAsync(template, """
            {
              "add_shapes": [
                {"slide": 1, "text": "Stand: **Dezember**", "left": 2, "top": 5, "width": 10, "font_size": 12},
                {"slide": 1, "table": [["Quartal", "Wert"], ["Q1", 1], ["Q2", 2]], "left": 14, "top": 5, "width": 12},
                {"slide": 1, "chart": CHART, "left": 2, "top": 9, "width": 12, "height": 7},
                {"slide": 1, "image": "BILD", "left": 16, "top": 9, "width": 6},
                {"slide": 1, "diagram": "flowchart LR\n A[Start] --> B[Ende]", "left": 24, "top": 9}
              ]
            }
            """.Replace("CHART", Chart).Replace("BILD", Upload(400, 200)));

        var added = Added(answer);
        Assert.Equal(5, added.Count);
        Assert.Null(answer["warnings"]);
        var names = added.ConvertAll(NameIn);
        Assert.Equal(names.Count, names.Distinct().Count());
        Assert.DoesNotContain("TextBox 9", names);
        var tree = Presentation.Tree(result.Package.Tree(result.Slides[0]))!;
        Assert.Equal(P + "extLst", tree.Elements().Last().Name);

        // Jede Form steht so in der Antwort, wie read_pptx sie danach zeigt.
        var read = await server.ReadAsync("read_pptx", new { file = (string)answer["file_id"]! });
        Assert.All(added, entry => Assert.Contains("  - " + entry["Slide 1: ".Length..], read, StringComparison.Ordinal));

        var text = Find(result, 1, names[0]);
        Assert.Equal(new Box(2 * Cm, 5 * Cm, 10 * Cm, text.OwnBox!.Value.Height), text.OwnBox);
        Assert.InRange(text.OwnBox!.Value.Height, Cm / 2, 2 * Cm);
        Assert.Equal(["Stand: ", "Dezember"], text.Text!.Descendants(A + "t").Select(run => run.Value));
        Assert.All(text.Text!.Descendants(A + "rPr"), look => Assert.Equal("1200", look.Get("sz")));
        Assert.Equal("1", text.Text!.Descendants(A + "rPr").Last().Get("b"));

        var table = Find(result, 1, names[1]);
        Assert.Equal((14 * Cm, 5 * Cm), (table.OwnBox!.Value.Left, table.OwnBox!.Value.Top));
        Assert.InRange(table.OwnBox!.Value.Width, (12 * Cm) - 10, 12 * Cm);
        Assert.Equal([2, 2, 2], table.Node.Descendants(A + "tr").Select(row => row.Elements(A + "tc").Count()));
        Assert.Contains("| Q2 | 2 |", read, StringComparison.Ordinal);

        Assert.Equal(new Box(2 * Cm, 9 * Cm, 12 * Cm, 7 * Cm), BoxOf(result, 1, names[2]));
        Assert.Contains("column chart 'Umsatz'", read, StringComparison.Ordinal);

        // Ein Bild behält sein Seitenverhältnis. Ohne Angabe einer Größe kommt es in seiner eigenen Größe.
        Assert.Equal(new Box(16 * Cm, 9 * Cm, 6 * Cm, 3 * Cm), BoxOf(result, 1, names[3]));
        var diagram = BoxOf(result, 1, names[4]);
        Assert.Equal((24 * Cm, 9 * Cm), (diagram.Left, diagram.Top));
        Assert.InRange(diagram.Width, Cm, 9 * Cm);
        Assert.Equal(2, result.Package.Names.Count(name => name.StartsWith("ppt/media/", StringComparison.Ordinal)));
    }

    [Fact]
    public async Task Without_a_place_new_elements_take_free_room()
    {
        // Der Platzhalter reicht über die ganze Folie, zu sehen sind davon drei kurze Zeilen. Rechts steht ein Logo aus dem Layout.
        var deck = SlideTests.Deck(Title("Umsatz 2026") + Body("Der Umsatz stieg um 4 %", "Die Kosten blieben gleich", "Der Gewinn stieg"));
        var layout = deck.LayoutOf(deck.Slides[0])!;
        var parts = XElement.Parse($"<x xmlns:a=\"{A}\" xmlns:p=\"{P}\">{Block("Hintergrund", "{0|0|33.8|19}")}{Block("Logo", "{29|8|3|3}")}</x>").ToString()
            .Replace("{0|0|33.8|19}", "<a:off x=\"0\" y=\"0\"/><a:ext cx=\"12192000\" cy=\"6858000\"/>", StringComparison.Ordinal)
            .Replace("{29|8|3|3}", $"<a:off x=\"{29 * Cm}\" y=\"{8 * Cm}\"/><a:ext cx=\"{3 * Cm}\" cy=\"{3 * Cm}\"/>", StringComparison.Ordinal);
        Presentation.Tree(deck.Package.Tree(layout.Master))!.Add(XElement.Parse(parts).Elements().First());
        Presentation.Tree(layout.Root)!.Add(XElement.Parse(parts).Elements().Last());
        var before = Draw(deck, 1);

        var (result, answer) = await EditAsync(Put(deck), """
            {
              "add_shapes": [
                {"slide": 1, "image": "BILD"},
                {"slide": 1, "text": "Quelle: Jahresabschluss 2026", "font_size": 10},
                {"slide": 1, "table": [["Quartal", "Wert"], ["Q1", 1]]}
              ]
            }
            """.Replace("BILD", Upload(640, 400)));

        Assert.Null(answer["warnings"]);
        var boxes = Added(answer).ConvertAll(entry => BoxOf(result, 1, NameIn(entry)));
        Assert.Equal(3, boxes.Count);
        Assert.Equal(1.6, boxes[0].Width / (double)boxes[0].Height, 2);

        // Alles liegt unter dem Titel auf der Folie, nichts über dem Logo und nichts übereinander.
        var logo = new Box(29 * Cm, 8 * Cm, 3 * Cm, 3 * Cm);
        Assert.All(boxes, box =>
        {
            Assert.True(box.Top >= 3 * Cm && box.Left >= Cm && box.Left + box.Width <= result.Width - Cm && box.Top + box.Height <= result.Height - Cm, box.ToString());
            Assert.False(Overlap(box, logo), box.ToString());
            Assert.Equal(1, boxes.Count(other => Overlap(box, other)));
        });

        // Was vorher auf der Folie zu sehen war, ist es danach unverändert: Titel, Text, Logo und Foliennummer.
        var after = Draw(result, 1);
        var (ink, covered) = (0, 0);
        var paper = before.GetPixel(4, 4);
        for (var x = 0; x < before.Width; x++)
        {
            for (var y = 0; y < before.Height; y++)
            {
                if (before.GetPixel(x, y) != paper)
                {
                    ink++;
                    covered += after.GetPixel(x, y) == before.GetPixel(x, y) ? 0 : 1;
                }
            }
        }

        Assert.InRange(ink, 2000, before.Width * before.Height / 4);
        Assert.Equal(0, covered);
    }

    [Fact]
    public async Task What_comes_together_shares_the_room()
    {
        var deck = SlideTests.Deck(
            Title("Umsatz") + Body("Der Umsatz stieg um 4 %", "Der Gewinn stieg deutlich gegenüber dem Vorjahr, vor allem im vierten Quartal des Jahres"),
            Title("Vergleich"),
            Title("Tabelle") + Body());
        var (result, answer) = await EditAsync(Put(deck), """
            {
              "add_shapes": [
                {"slide": 1, "chart": CHART},
                {"slide": 1, "text": "Quelle: Jahresabschluss 2026", "font_size": 10},
                {"slide": 2, "chart": CHART},
                {"slide": 2, "chart": CHART},
                {"slide": 2, "image": "BILD"},
                {"slide": 3, "table": [["A", "B"], [1, 2]]},
                {"slide": 3, "text": "Stand: Dezember"}
              ]
            }
            """.Replace("CHART", Chart).Replace("BILD", Upload(300, 300)));
        Assert.Null(answer["warnings"]);
        var added = Added(answer);
        List<Box> Boxes(int slide) => [.. added.Where(entry => entry.StartsWith($"Slide {slide}:", StringComparison.Ordinal)).Select(entry => BoxOf(result, slide, NameIn(entry)))];

        // Das Diagramm lässt unter sich Platz für die Quellenangabe, statt die ganze freie Fläche zu nehmen.
        var (chart, note) = (Boxes(1)[0], Boxes(1)[1]);
        Assert.InRange(note.Top - (chart.Top + chart.Height), 0, 2 * Cm);
        Assert.InRange(chart.Height, 5 * Cm, 9 * Cm);
        Assert.Equal(chart.Left, note.Left);

        // Drei gleich große Teile nebeneinander, und das Bild steht auf der Höhe der Diagramme.
        var parts = Boxes(2);
        Assert.Equal(3, parts.Count);
        Assert.All(parts, box => Assert.Equal(parts[0].Top, box.Top));
        Assert.InRange(parts[1].Left - (parts[0].Left + parts[0].Width), Cm / 10, Cm);
        Assert.InRange(parts[2].Left - (parts[1].Left + parts[1].Width), Cm / 10, 4 * Cm);
        Assert.InRange(parts[1].Width, parts[0].Width - Cm, parts[0].Width + Cm);
        Assert.Equal(parts[2].Width, parts[2].Height);
        Assert.All(parts, box => Assert.Equal(1, parts.Count(other => Overlap(box, other))));

        // Auch im Platz eines leeren Platzhalters bleibt Raum für den Text, der folgt.
        var (table, text) = (Boxes(3)[0], Boxes(3)[1]);
        Assert.False(Overlap(table, text));
        Assert.True(text.Top + text.Height <= result.Height - Cm);
    }

    [Fact]
    public void Taken_is_what_shows_not_the_frame()
    {
        static string Words(string name, string place, string body = "", string paragraph = "") =>
            SlideTests.Form(place, text: $"<a:bodyPr {body}/><a:lstStyle/><a:p>{paragraph}<a:r><a:rPr lang=\"de-DE\" sz=\"1800\"/><a:t>Kurz</a:t></a:r></a:p>")
                .Replace("name=\"Form\"", $"name=\"{name}\"", StringComparison.Ordinal);
        var deck = SlideTests.Deck(
            Words("Oben links", "{2|2|20|6}")
            + Words("Unten rechts", "{2|9|20|6}", "anchor=\"b\"", "<a:pPr algn=\"r\"/>")
            + Block("Fläche", "{24|2|6|3}")
            + Block("Gedreht", "{24|8|6|2}").Replace("<a:xfrm >", "<a:xfrm rot=\"5400000\">", StringComparison.Ordinal)
            + Block("Versteckt", "{24|14|6|2}").Replace("name=\"Versteckt\"", "name=\"Versteckt\" hidden=\"1\"", StringComparison.Ordinal)
            + Body()
            + $"""
              <p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Gruppe"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm><a:off x="{2 * Cm}" y="{16 * Cm}"/><a:ext cx="{20 * Cm}" cy="{2 * Cm}"/><a:chOff x="{2 * Cm}" y="{16 * Cm}"/><a:chExt cx="{20 * Cm}" cy="{2 * Cm}"/></a:xfrm></p:grpSpPr>
              {Block("Links", "{2|16|2|2}")}{Block("Mitte", "{8|17|2|1}")}</p:grpSp>
              """);
        using var painter = new SlidePainter(deck);
        var seen = painter.Measure(1).ToDictionary(entry => entry.Shape.Name, entry => entry.Area);
        static void Near(double cm, long emu) => Assert.InRange(emu / (double)Cm, cm - 0.02, cm + 0.02);

        // Von einem Textfeld ohne Füllung zählt der Text, dort wo er steht. Das Feld selbst ist viel größer.
        var first = seen["Oben links"];
        Assert.InRange(first.Left, 2 * Cm, (long)(2.5 * Cm));
        Assert.InRange(first.Top, 2 * Cm, (long)(2.3 * Cm));
        Assert.InRange(first.Width, Cm / 2, 4 * Cm);
        Assert.InRange(first.Height, Cm / 2, (long)(1.5 * Cm));
        var second = seen["Unten rechts"];
        Assert.InRange(second.Left + second.Width, (long)(21.5 * Cm), 22 * Cm);
        Assert.InRange(second.Top + second.Height, (long)(14.5 * Cm), 15 * Cm);
        Assert.InRange(second.Width, Cm / 2, 4 * Cm);
        Assert.InRange(second.Height, Cm / 2, (long)(1.5 * Cm));

        // Eine gefüllte Form zählt ganz, eine gedrehte so, wie sie nach dem Drehen liegt, eine Gruppe mit dem, was ihre Teile bedecken.
        Assert.Equal(new Box(24 * Cm, 2 * Cm, 6 * Cm, 3 * Cm), seen["Fläche"]);
        var turned = seen["Gedreht"];
        Near(26, turned.Left);
        Near(6, turned.Top);
        Near(2, turned.Width);
        Near(6, turned.Height);
        Assert.Equal(new Box(2 * Cm, 16 * Cm, 8 * Cm, 2 * Cm), seen["Gruppe"]);

        // Was versteckt oder ein leerer Platzhalter ist, sieht niemand.
        Assert.Equal(["Fläche", "Gedreht", "Gruppe", "Oben links", "Unten rechts"], seen.Keys.Order(StringComparer.Ordinal));
    }

    [Fact]
    public async Task Empty_placeholders_take_the_new_element()
    {
        var deck = SlideTests.Deck(Title("Tabelle") + Body(), Title("Text") + Body(), Title("Bild") + Body(), Title("Diagramm") + Body());
        var place = deck.Position(Find(deck, 1, "Inhalt"), deck.LayoutOf(deck.Slides[0])!);
        var (result, answer) = await EditAsync(Put(deck), """
            {
              "add_shapes": [
                {"slide": 1, "table": [["A", "B"], [1, 2]]},
                {"slide": 2, "text": "- Erstens\n- Zweitens"},
                {"slide": 3, "image": "BILD", "left": 20, "top": 6},
                {"slide": 4, "chart": CHART}
              ]
            }
            """.Replace("CHART", Chart).Replace("BILD", Upload(200, 100)));

        var added = Added(answer);
        Assert.Null(answer["warnings"]);

        // Tabelle und Diagramm bekommen den Platz des Platzhalters, der Platzhalter selbst verschwindet.
        foreach (var slide in new[] { 1, 4 })
        {
            var box = BoxOf(result, slide, NameIn(added[slide - 1]));
            Assert.Equal((place.Left, place.Top), (box.Left, box.Top));
            Assert.InRange(box.Width, place.Width - 10, place.Width);
            Assert.DoesNotContain(Shape.In(Presentation.Tree(result.Package.Tree(result.Slides[slide - 1]))), shape => shape.Name == "Inhalt");
        }

        // Text kommt in den Platzhalter und sieht aus wie jeder Text der Vorlage.
        Assert.Equal("Slide 2: \"Inhalt\" (placeholder obj idx 1, at 1.8/4.1 cm, 30.3 × 12.7 cm)", added[1]);
        var body = Find(result, 2, "Inhalt");
        Assert.Null(body.OwnBox);
        Assert.Equal(["Erstens", "Zweitens"], body.Text!.Descendants(A + "t").Select(run => run.Value));

        // Mit einer Stelle bleibt der Platzhalter, wie er ist.
        Assert.True(Find(result, 3, "Inhalt").IsEmptyPlaceholder);
        Assert.Equal((20 * Cm, 6 * Cm), (BoxOf(result, 3, NameIn(added[2])).Left, BoxOf(result, 3, NameIn(added[2])).Top));
    }

    [Fact]
    public async Task A_full_slide_takes_more_only_at_a_given_place()
    {
        var deck = SlideTests.Deck(Title("Voll") + Block("Fläche", "{2|4|30|13}"));
        var template = Put(deck);
        var call = JsonNode.Parse("""{"filename": "x", "add_shapes": [{"slide": 1, "chart": CHART}]}""".Replace("CHART", Chart))!;
        call["template"] = template;
        await server.RefuseAsync("create_pptx", call, "add_shapes[0]: slide 1 has no free area of 8.5 × 4.8 cm for the chart. Pass left, top, width and height");

        // Das Modell darf etwas überdecken, erfährt es aber. Auch was über den Rand der Folie reicht. Liegt das Neue ganz auf
        // einer leeren Fläche, ist sie eine Karte dafür (DesignTests), hier ragt es links heraus.
        var (result, answer) = await EditAsync(template, """
            {
              "add_shapes": [
                {"slide": 1, "chart": CHART, "left": 0.5, "top": 6, "width": 10, "height": 6},
                {"slide": 1, "text": "Rand", "left": 30, "top": 1, "width": 8}
              ]
            }
            """.Replace("CHART", Chart));
        var added = Added(answer);
        var warnings = answer["warnings"]!.AsArray().Select(entry => (string)entry!).ToList();
        Assert.Equal(
            [
                $"Slide 1: \"{NameIn(added[0])}\" lies over \"Fläche\". If that is not intended, pass another left and top, or move it with change_shapes.",
                $"Slide 1: \"{NameIn(added[1])}\" reaches beyond the slide of 33.9 × 19.1 cm.",
            ],
            warnings);
        Assert.Equal(new Box(Cm / 2, 6 * Cm, 10 * Cm, 6 * Cm), BoxOf(result, 1, NameIn(added[0])));
    }

    [Fact]
    public async Task What_grows_over_its_frame_is_noticed()
    {
        // Der Rahmen der Tabelle endet über der Fläche. Ihr Text bricht in den schmalen Spalten aber um, und sie wächst hinein.
        var deck = SlideTests.Deck(Title("Eng") + Block("Unten", "{2|9|12|6}"));
        var (result, answer) = await EditAsync(Put(deck), """
            {
              "add_shapes": [
                {"slide": 1, "table": [["Spalte", "Wert"], ["Ein langer Text, der in der schmalen Spalte mehrfach umbricht", "Noch ein langer Text, der mehrfach umbricht"], ["Und ein dritter langer Text, der umbricht", "x"]],
                 "left": 2, "top": 5, "width": 6},
                {"slide": 1, "text": "Kurz", "left": 16, "top": 5, "width": 6}
              ]
            }
            """);
        var added = Added(answer);
        var table = BoxOf(result, 1, NameIn(added[0]));
        Assert.True(table.Top + table.Height < 9 * Cm);
        Assert.Equal(
            [$"Slide 1: \"{NameIn(added[0])}\" lies over \"Unten\". If that is not intended, pass another left and top, or move it with change_shapes."],
            answer["warnings"]!.AsArray().Select(entry => (string)entry!));
    }

    [Fact]
    public async Task A_note_after_a_chart_stands_below_it()
    {
        // Links stehen drei kurze Zeilen, das Diagramm kommt daneben. Die größte freie Fläche danach liegt unter dem Text,
        // die Quellenangabe gehört aber unter das Diagramm.
        var deck = SlideTests.Deck(Title("Zeitplan") + Body("Pilot im Februar", "Schulung im März", "Start im April"));
        var (result, answer) = await EditAsync(Put(deck), """
            {"add_shapes": [{"slide": 1, "chart": CHART}, {"slide": 1, "text": "Quelle: Projektplan", "font_size": 11}, {"slide": 1, "text": "Stand: Dezember", "font_size": 11}]}
            """.Replace("CHART", Chart));
        Assert.Null(answer["warnings"]);
        var boxes = Added(answer).ConvertAll(entry => BoxOf(result, 1, NameIn(entry)));
        var (chart, note, second) = (boxes[0], boxes[1], boxes[2]);
        Assert.True(chart.Left > 6 * Cm, chart.ToString());
        Assert.Equal(chart.Left, note.Left);
        Assert.InRange(note.Top - (chart.Top + chart.Height), 0, Cm);

        // Ein zweiter Text kommt darunter, und alles bleibt über dem unteren Rand.
        Assert.Equal(chart.Left, second.Left);
        Assert.InRange(second.Top - (note.Top + note.Height), 0, Cm);
        Assert.True(second.Top + second.Height <= result.Height - Cm, second.ToString());
    }

    [Fact]
    public async Task A_note_stands_below_a_chart_with_a_given_place()
    {
        // Das Modell nennt nur für das Diagramm eine Stelle. Die Quellenangabe danach gehört trotzdem darunter.
        var deck = SlideTests.Deck(Title("Zeitplan") + Body("Pilot im Februar", "Schulung im März", "Start im April"));
        const string Call = """
            {"add_shapes": [{"slide": 1, "chart": CHART, "left": 17, "top": 4.5, "width": 14, "height": HEIGHT}, {"slide": 1, "text": "Quelle: Projektplan", "font_size": 11}]}
            """;
        var (result, answer) = await EditAsync(Put(deck), Call.Replace("CHART", Chart).Replace("HEIGHT", "9", StringComparison.Ordinal));
        Assert.Null(answer["warnings"]);
        var boxes = Added(answer).ConvertAll(entry => BoxOf(result, 1, NameIn(entry)));
        var (chart, note) = (boxes[0], boxes[1]);
        Assert.Equal((17 * Cm, 9 * Cm), (chart.Left, chart.Height));
        Assert.Equal(chart.Left, note.Left);
        Assert.InRange(note.Top - (chart.Top + chart.Height), 0, Cm);

        // Reicht das Diagramm bis an den unteren Rand, ist darunter kein Platz. Der Text kommt dann auf die freie Fläche.
        (result, answer) = await EditAsync(Put(deck), Call.Replace("CHART", Chart).Replace("HEIGHT", "13.5", StringComparison.Ordinal));
        boxes = Added(answer).ConvertAll(entry => BoxOf(result, 1, NameIn(entry)));
        Assert.False(Overlap(boxes[0], boxes[1]), boxes[1].ToString());
        Assert.True(boxes[1].Left < boxes[0].Left, boxes[1].ToString());
        Assert.True(boxes[1].Top + boxes[1].Height <= result.Height, boxes[1].ToString());
    }

    [Fact]
    public async Task A_picture_alone_stands_in_the_middle()
    {
        // Unter dem Titel ist alles frei. Ein flaches Bild hängt dann nicht oben, sondern steht in der Mitte der Fläche.
        var deck = SlideTests.Deck(Title("Ablauf"));
        var title = deck.Position(Find(deck, 1, "Titel"), deck.LayoutOf(deck.Slides[0])!);
        var (result, answer) = await EditAsync(Put(deck), """{"add_shapes": [{"slide": 1, "image": "BILD"}]}""".Replace("BILD", Upload(1200, 200)));
        Assert.Null(answer["warnings"]);
        var box = BoxOf(result, 1, NameIn(Added(answer)[0]));
        var (above, below) = (box.Top - (title.Top + title.Height), result.Height - (box.Top + box.Height));
        Assert.True(above > 2 * Cm, box.ToString());
        Assert.InRange(below - above, 0, 3 * Cm);
        Assert.InRange((box.Left + (box.Width / 2.0)) / result.Width, 0.45, 0.55);
    }

    [Fact]
    public async Task A_table_says_how_much_height_it_needs()
    {
        // Die Zeilen sind mindestens so hoch wie ihr Text. Reicht die genannte Höhe nicht, nennt die Antwort die nötige.
        var template = Put(SlideTests.Deck(Title("Bewertung")));
        const string Call = """
            {"add_shapes": [{"slide": 1, "table": [["Risiko", "Bewertung"], ["Altdaten", "hoch"], ["Schulungen", "mittel"], ["Rechte", "mittel"]], "left": 2, "top": 6, "width": 14, "height": HEIGHT}]}
            """;
        var (_, answer) = await EditAsync(template, Call.Replace("HEIGHT", "2", StringComparison.Ordinal));
        Assert.Matches(
            """^Slide 1: "Table \d+" needs \d\.\d cm of height for its text at 14 pt\. Its frame is 2\.0 cm high, so it reaches \d\.\d cm lower\. Pass a smaller font_size or more height\.$""",
            Assert.Single(answer["warnings"]!.AsArray())!.ToString());

        // Mit mehr Höhe oder kleinerer Schrift passt sie.
        (_, answer) = await EditAsync(template, Call.Replace("HEIGHT", "4", StringComparison.Ordinal));
        Assert.Null(answer["warnings"]);
        (_, answer) = await EditAsync(template, Call.Replace("HEIGHT", "2, \"font_size\": 6", StringComparison.Ordinal));
        Assert.Null(answer["warnings"]);

        // Ein Text danach steht unter der Tabelle, so weit sie wirklich reicht, nicht unter ihrem zu kleinen Rahmen.
        var (result, both) = await EditAsync(template, Call.Replace("HEIGHT", "2", StringComparison.Ordinal).Replace("}]}", "}, {\"slide\": 1, \"text\": \"Stand: Dezember\", \"font_size\": 11}]}", StringComparison.Ordinal));
        Assert.DoesNotContain("lies over", both["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        var (table, note) = (BoxOf(result, 1, NameIn(Added(both)[0])), BoxOf(result, 1, NameIn(Added(both)[1])));
        Assert.Equal(table.Left, note.Left);
        Assert.InRange(note.Top - (table.Top + table.Height), Cm / 2, 3 * Cm);
    }

    [Fact]
    public async Task Text_that_no_longer_fits_is_named()
    {
        // In einem Feld steht schon in der Vorlage zu viel Text. Das meldet der Server nicht, denn der Aufruf hat es nicht verursacht.
        static string Box(string name, string place, string text) => SlideTests.Form(place, text: $"<a:bodyPr/><a:p><a:r><a:rPr lang=\"de-DE\" sz=\"1800\"/><a:t>{text}</a:t></a:r></a:p>")
            .Replace("name=\"Form\"", $"name=\"{name}\"", StringComparison.Ordinal);
        const string Long = "Dieser Satz ist viel zu lang für ein so kleines Feld und läuft deshalb weit über dessen unteren Rand hinaus.";
        var template = Put(SlideTests.Deck(Title("Stand") + Box("Voll", "{2|6|5|1}", Long) + Box("Passt", "{12|6|18|3}", Long)));
        var (_, answer) = await EditAsync(template, """{"change_shapes": [{"slide": 1, "shape": "Titel", "text": "Neuer Stand"}]}""");
        Assert.Null(answer["warnings"]);

        // Macht der Aufruf die Schrift so groß, dass der Text nicht mehr in sein Feld passt, steht das in der Antwort, auch ohne view_slides.
        (_, answer) = await EditAsync(template, """{"change_shapes": [{"slide": 1, "shape": "Passt", "font_size": 40}], "add_shapes": [{"slide": 1, "text": "Quelle", "left": 2, "top": 15, "width": 5}]}""");
        var warning = Assert.Single(answer["warnings"]!.AsArray())!.ToString();
        Assert.Matches("""^Slide 1: the text of "Passt" needs \d+\.\d cm height, but there is room for \d+\.\d cm\. Shorten the text, pass a smaller font_size or give the shape more room\.$""", warning);
    }

    [Fact]
    public async Task Slide_numbers_mean_the_template()
    {
        var deck = SlideTests.Deck(Title("A"), Title("B"), Title("C"));
        var template = Put(deck);
        var (result, answer) = await EditAsync(template, """
            {
              "delete_slides": "1", "slides": [{"title": "Neu", "after_slide": 0}, {"title": "Mitte", "after_slide": 2}],
              "add_shapes": [{"slide": 3, "text": "Auf C"}, {"slide": 2, "text": "Auf B", "left": 2, "top": 5}]
            }
            """);
        var added = Added(answer);
        Assert.StartsWith("Slide 4 (slide 3 of the template): \"TextBox", added[0], StringComparison.Ordinal);
        Assert.StartsWith("Slide 2: \"TextBox", added[1], StringComparison.Ordinal);
        var texts = result.Slides.Select(slide => string.Join("|", result.Package.Tree(slide).Descendants(A + "t").Select(text => text.Value))).ToList();
        Assert.Equal(["Neu", "B|Auf B", "Mitte", "C|Auf C"], texts);

        var call = JsonNode.Parse("""{"filename": "x", "delete_slides": "1", "add_shapes": [{"slide": 1, "text": "Auf A"}]}""")!;
        call["template"] = template;
        await server.RefuseAsync("create_pptx", call, "add_shapes[0].slide: this call deletes slide 1.");
    }

    [Fact]
    public async Task Warnings_name_the_slide_of_the_new_file_and_of_the_template()
    {
        static string Box(string name, string place, string text) => SlideTests.Form(place, text: $"<a:bodyPr/><a:p><a:r><a:rPr lang=\"de-DE\" sz=\"1800\"/><a:t>{text}</a:t></a:r></a:p>")
            .Replace("name=\"Form\"", $"name=\"{name}\"", StringComparison.Ordinal);
        const string Long = "Dieser Satz ist viel zu lang für ein so kleines Feld und läuft deshalb weit über dessen unteren Rand hinaus.";
        var template = Put(SlideTests.Deck(Title("A"), Title("B") + Box("Rand", "{2|6|5|3}", "kurz"), Title("C") + Box("Passt", "{12|6|18|3}", Long)));

        // Folie 1 fällt weg. Was der Aufruf Folie 2 und 3 nennt, ist in der neuen Datei Folie 1 und 2. Die Hinweise nennen beide Nummern, ob sie vom Ändern, vom Ergänzen oder vom Nachmessen kommen.
        var (_, answer) = await EditAsync(template, """
            {
              "delete_slides": "1",
              "change_shapes": [{"slide": 2, "shape": "Rand", "left": 32}, {"slide": 3, "shape": "Passt", "font_size": 40}],
              "add_shapes": [{"slide": 3, "text": "Quelle", "left": 30, "top": 15, "width": 8}]
            }
            """);
        var warnings = answer["warnings"]!.AsArray().Select(warning => (string)warning!).ToList();
        Assert.Equal(3, warnings.Count);
        Assert.Equal("Slide 1 (slide 2 of the template): \"Rand\" reaches beyond the slide of 33.9 × 19.1 cm.", warnings[0]);
        Assert.Matches("""^Slide 2 \(slide 3 of the template\): "TextBox \d+" reaches beyond the slide of 33\.9 × 19\.1 cm\.$""", warnings[1]);
        Assert.Matches("""^Slide 2 \(slide 3 of the template\): the text of "Passt" needs \d+\.\d cm height, but there is room for \d+\.\d cm\. Shorten the text""", warnings[2]);

        // Ohne Verschiebung bleibt es bei der einen Nummer.
        (_, answer) = await EditAsync(template, """{"change_shapes": [{"slide": 2, "shape": "Rand", "left": 32}]}""");
        Assert.Equal("Slide 2: \"Rand\" reaches beyond the slide of 33.9 × 19.1 cm.", Assert.Single(answer["warnings"]!.AsArray())!.ToString());
    }

    [Theory]
    [InlineData("""{"slide": 1}""", "add_shapes[0] adds nothing. Pass one of text, shape, table, chart, image or diagram.")]
    [InlineData("""{"slide": 1, "text": "a", "table": [["b"]]}""", "add_shapes[0] has text and table. Each entry adds one element")]
    [InlineData("""{"slide": 3, "text": "a"}""", "add_shapes[0].slide: 3 is out of range. There are 2 slides.")]
    [InlineData("""{"slide": 1, "table": [[]]}""", "add_shapes[0].table has no cells.")]
    [InlineData("""{"slide": 1, "image": "nix"}""", "'nix'")]
    [InlineData("""{"slide": 1, "text": "a", "left": 900, "top": 1}""", "add_shapes[0].left must be between -500 and 500 cm.")]
    [InlineData("""{"slide": 1, "text": "a", "width": 0}""", "add_shapes[0].width must be between 0.1 and 500 cm.")]
    [InlineData("""{"slide": 1, "text": "a", "font_size": 0}""", "add_shapes[0].font_size must be between 1 and 400 points.")]
    [InlineData("""{"slide": 1, "diagram": "flowchart LR\n A --> B", "font_size": 12}""", "add_shapes[0].font_size goes with text, shape and table, not with diagram.")]
    [InlineData("""{"slide": 1, "text": "```mermaid\nflowchart LR\n A --> B\n```"}""", "add_shapes[0]: pass the Mermaid or SVG code in `diagram`, not in text.")]
    [InlineData("""{"slide": 1, "diagram": "kein Schaubild"}""", "diagram")]
    public async Task Mistakes_are_explained(string shape, string hint)
    {
        var (template, _) = await server.CreateAsync("create_pptx", new { filename = "v", slides = new[] { new { title = "A" }, new { title = "B" } } });
        var call = JsonNode.Parse($$"""{"filename": "x", "add_shapes": [{{shape}}]}""")!;
        call["template"] = (string)template["file_id"]!;
        await server.RefuseAsync("create_pptx", call, hint);
    }

    [Fact]
    public async Task New_elements_need_a_file_to_edit()
    {
        await server.RefuseAsync(
            "create_pptx", JsonNode.Parse("""{"filename": "x", "slides": [{"title": "A"}], "add_shapes": [{"slide": 1, "text": "a"}]}""")!, "need a `template`, the file that is edited");
    }
}

using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Vorhandene Folien ordnen und löschen, Formen verschieben, beschriften und austauschen.</summary>
public sealed class SlideEditTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private static string Text(string id, string name, string place, string paragraphs) =>
        SlideTests.Form(place, text: $"<a:bodyPr/><a:lstStyle/>{paragraphs}").Replace("id=\"9\" name=\"Form\"", $"id=\"{id}\" name=\"{name}\"", StringComparison.Ordinal);

    private string Put(Presentation deck) => server.OpenWebUi.Put("a", "deck.pptx", deck.Package.Save());

    private async Task<(Presentation Deck, JsonNode Answer)> EditAsync(string template, string changes)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", template);
        var (answer, data) = await server.CreateAsync("create_pptx", call);
        return (new Presentation(Package.Load(data)), answer);
    }

    private static List<string> Titles(Presentation deck) => [.. deck.Slides.Select(slide => deck.Package.Tree(slide).Descendants(A + "t").First().Value)];

    private static Shape Find(Presentation deck, int slide, string name) =>
        deck.Package.Tree(deck.Slides[slide - 1]).Descendants().Where(node => node.Name.LocalName is "sp" or "pic" or "graphicFrame" or "cxnSp" or "grpSp")
            .Select(node => new Shape(node)).Single(shape => shape.Name == name);

    [Fact]
    public async Task Slides_are_deleted_moved_and_inserted()
    {
        var deck = SlideTests.Deck([.. "ABCDEF".Select(letter => Text("2", "Titel", "{1|1|10|2}", $"<a:p><a:r><a:t>{letter}</a:t></a:r></a:p>"))]);
        var ids = deck.SlideEntries().ConvertAll(entry => entry.Node.Get("id"));

        // Zwei Abschnitte, eine eigene Vorführung mit B, und A verlinkt auf B.
        XNamespace space = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        XElement Section(string name, params int[] slides) => new(
            space + "section", new XAttribute("name", name), new XAttribute("id", $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}"),
            new XElement(space + "sldIdLst", slides.Select(slide => new XElement(space + "sldId", new XAttribute("id", ids[slide]!)))));
        deck.Root.Elements(P + "extLst").Remove();
        deck.Root.Add(new XElement(
            P + "extLst",
            new XElement(P + "ext", new XAttribute("uri", "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"), new XElement(space + "sectionLst", Section("Eins", 0, 1, 2), Section("Zwei", 3, 4, 5)))));
        var relation = deck.SlideEntries()[1].Node.Attribute(Ns.R + "id")!.Value;
        deck.Root.Element(P + "notesSz")!.AddAfterSelf(XElement.Parse(
            $"<p:custShowLst xmlns:p=\"{P}\" xmlns:r=\"{Ns.R}\"><p:custShow name=\"Kurz\" id=\"0\"><p:sldLst><p:sld r:id=\"{relation}\"/></p:sldLst></p:custShow></p:custShowLst>"));
        var link = deck.Package.Relate(deck.Slides[0], "slide", deck.Slides[1]);
        deck.Package.Tree(deck.Slides[0]).Descendants(P + "cNvPr").Last().Add(new XElement(A + "hlinkClick", new XAttribute(Ns.R + "id", link), new XAttribute("action", "ppaction://hlinksldjump")));

        var (result, _) = await EditAsync(Put(deck), """
            {
              "delete_slides": "2,4", "slide_order": "1,5,3,6",
              "slides": [{"title": "Neu nach B", "after_slide": 2}, {"title": "Ende"}, {"title": "Anfang", "after_slide": 0}, {"title": "Nach E", "after_slide": 5}]
            }
            """);
        Assert.Equal(["Anfang", "A", "Neu nach B", "E", "Nach E", "C", "F", "Ende"], Titles(result));

        // Von B bleibt nichts zurück, weder der Inhalt noch ein Verweis.
        Assert.DoesNotContain(result.Package.Names, name => name.StartsWith("ppt/slides/", StringComparison.Ordinal) && name.EndsWith(".xml", StringComparison.Ordinal) && !result.Slides.Contains(name));
        Assert.Empty(result.Root.Elements(P + "custShowLst"));
        Assert.Empty(result.Package.Tree(result.Slides[1]).Descendants(A + "hlinkClick"));

        // Jeder Abschnitt umfasst wieder Folien, die hintereinander liegen.
        var sections = result.Root.Descendants(space + "section").Select(section => section.Descendants(space + "sldId").Select(node => node.Get("id")).ToList()).ToList();
        Assert.Equal(result.SlideEntries().Select(entry => entry.Node.Get("id")), sections.SelectMany(section => section));
        Assert.Equal([3, 5], sections.Select(section => section.Count));
    }

    [Theory]
    [InlineData(4, null, "2,1,4,3", "2 1 4 3")]
    [InlineData(4, "1", null, "2 3 4")]
    [InlineData(4, "3", "4,3,1,2", "4 1 2")]
    [InlineData(3, "1-3", null, "n0 n1", 2, null)]
    [InlineData(3, "2", "3,1", "3 1 n0", 2)]
    [InlineData(2, null, null, "n1 1 n0 2", 1, 0)]
    public void Order_is_planned(int total, string? deleted, string? order, string expected, params object?[] after)
    {
        var places = SlideOrder.Plan(total, deleted, order, [.. after.Select(entry => (int?)entry)]);
        Assert.Equal(expected, string.Join(' ', places.Select(place => place.Old is { } old ? $"{old}" : $"n{place.New}")));
    }

    [Fact]
    public async Task Shapes_move_and_lines_follow()
    {
        static string Line(int id, string start, string end, string turn, string place) =>
            $"""
            <p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{id}" name="Linie {id}"/><p:cNvCxnSpPr>{start}{end}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>
            <p:spPr><a:xfrm {turn}>{place}</a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>
            """;

        const string Table = """
            <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="Tabelle"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{1|12|8|2}</p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="720000"/><a:gridCol w="2160000"/></a:tblGrid>
            <a:tr h="720000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>a</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
            """;
        var deck = SlideTests.Deck(
            Text("2", "Kasten", "{2|2|4|2}", "<a:p><a:r><a:t>Kasten</a:t></a:r></a:p>") + Text("3", "Ziel", "{12|2|4|2}", "<a:p><a:r><a:t>Ziel</a:t></a:r></a:p>")
            + Line(4, "<a:stCxn id=\"2\" idx=\"3\"/>", "<a:endCxn id=\"3\" idx=\"1\"/>", "", "{6|3|6|0}")
            + Line(5, "", "<a:endCxn id=\"2\" idx=\"2\"/>", "flipV=\"1\"", "{0|4|4|3}")
            + Line(6, "", "<a:endCxn id=\"2\" idx=\"2\"/>", "rot=\"5400000\"", "{3|5|2|2}") + Table);
        var (result, answer) = await EditAsync(Put(deck), """
            {
              "change_shapes": [
                {"slide": 1, "shape": "Kasten", "left": 4, "top": 6, "width": 8},
                {"slide": 1, "shape": "7", "left": 30, "width": 4}
              ]
            }
            """);

        static string Place(Shape shape) => shape.OwnBox is { } box ? $"{Box.Cm(box.Left)} {Box.Cm(box.Top)} {Box.Cm(box.Width)} {Box.Cm(box.Height)}" : "";
        Assert.Equal("4.0 6.0 8.0 2.0", Place(Find(result, 1, "Kasten")));

        // Die Mitte der rechten Seite des Kastens liegt jetzt bei 12/7, die Mitte der unteren bei 8/8.
        var line = Find(result, 1, "Linie 4");
        Assert.Equal("12.0 3.0 0.0 4.0", Place(line));
        Assert.True(line.Format!.Element(A + "xfrm")!.Flag("flipV"));
        Assert.Equal("0.0 7.0 8.0 1.0", Place(Find(result, 1, "Linie 5")));
        Assert.False(Find(result, 1, "Linie 5").Format!.Element(A + "xfrm")!.Flag("flipH"));

        // Um 90 Grad gedreht läuft diese Linie von oben rechts nach unten links und endet am Kasten.
        var turned = Find(result, 1, "Linie 6");
        Assert.Equal("5400000", turned.Format!.Element(A + "xfrm")!.Get("rot"));

        var table = Find(result, 1, "Tabelle").Node;
        Assert.Equal([360_000, 1_080_000], table.Descendants(A + "gridCol").Select(column => column.Int("w")));
        Assert.Contains("\"Tabelle\" reaches beyond the slide", answer["warnings"]!.ToJsonString().Replace("\\u0022", "\"", StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Text_changes_but_keeps_its_look()
    {
        const string Body = """
            <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="de-DE" sz="2800" b="1"/><a:t>Der </a:t></a:r><a:r><a:rPr lang="de-DE" sz="2800" b="1"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:rPr><a:t>rote</a:t></a:r><a:r><a:rPr lang="de-DE" sz="2800" b="1"/><a:t> Plan</a:t></a:r></a:p>
            <a:p/>
            <a:p><a:pPr marL="285750" indent="-285750"><a:buChar char="–"/></a:pPr><a:r><a:rPr lang="de-DE"/><a:t>erster Punkt</a:t></a:r></a:p>
            <a:p><a:pPr marL="742950" lvl="1" indent="-285750"><a:buChar char="–"/></a:pPr><a:r><a:rPr lang="de-DE" i="1"/><a:t>2 * 3 = 6</a:t></a:r></a:p>
            <a:p><a:r><a:rPr lang="de-DE"/><a:t>Stand</a:t></a:r><a:br/><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="de-DE"/><a:t>1</a:t></a:fld></a:p>
            """;
        var file = Put(SlideTests.Deck(Text("2", "Text", "{2|2|20|10}", Body)));

        // Der eigene Text ändert nichts.
        var shown = await server.ReadAsync("read_pptx", new { file });
        var text = string.Join('\n', shown.Split('\n').SkipWhile(line => !line.Contains("\"Text\"", StringComparison.Ordinal)).Skip(1).Select(line => line[6..]));
        Assert.Equal("**Der rote Plan**\nerster Punkt\n  *2 * 3 = 6*\nStand / {slidenum: 1}", text);
        var (same, _) = await EditAsync(file, JsonSerializer.Serialize(new { change_shapes = new[] { new { slide = 1, shape = "Text", text } } }));
        static string Xml(Shape shape) => Regex.Replace(shape.Text!.ToString(SaveOptions.DisableFormatting), " xmlns:\\w+=\"[^\"]*\"", "");
        Assert.Equal(Xml(Find(SlideTests.Deck(Text("2", "Text", "{2|2|20|10}", Body)), 1, "Text")), Xml(Find(same, 1, "Text")));

        var (result, _) = await EditAsync(file, JsonSerializer.Serialize(new
        {
            change_shapes = new[] { new { slide = 1, shape = "Text", text = "Der rote [Ablauf](https://example.com)\n- erster Punkt\n- **zweiter** Punkt\n  - 2 * 3 = 7\nStand / {slidenum: 1}" } },
        }));
        var paragraphs = Find(result, 1, "Text").Text!.Elements(A + "p").ToList();
        Assert.Equal(["Der rote Ablauf", "", "erster Punkt", "zweiter Punkt", "2 * 3 = 7", "Stand1"], paragraphs.Select(paragraph => paragraph.Value));
        Assert.Equal("ctr", paragraphs[0].Element(A + "pPr")!.Get("algn"));
        Assert.All(paragraphs[0].Descendants(A + "rPr"), look => Assert.True(look.Flag("b") && look.Get("sz") == "2800"));
        Assert.Equal("rote", paragraphs[0].Descendants(A + "srgbClr").Select(color => color.Ancestors(A + "r").First().Value).Single());
        Assert.Equal("Ablauf", paragraphs[0].Descendants(A + "hlinkClick").Select(color => color.Ancestors(A + "r").First().Value).Single());
        Assert.Equal("–", paragraphs[3].Descendants(A + "buChar").Single().Get("char")); // Wie die Zeile darüber.
        Assert.Equal("zweiter", paragraphs[3].Elements(A + "r").Single(run => run.Element(A + "rPr").Flag("b")).Value);
        Assert.Equal("1", paragraphs[4].Element(A + "pPr")!.Get("lvl"));
        Assert.Single(paragraphs[5].Elements(A + "fld"));
        Assert.Single(paragraphs[5].Elements(A + "br"));
    }

    [Fact]
    public async Task Empty_lines_add_space_to_existing_text()
    {
        const string Body = """
            <a:p><a:r><a:rPr lang="de-DE"/><a:t>Heute</a:t></a:r></a:p>
            <a:p><a:r><a:rPr lang="de-DE"/><a:t>Morgen</a:t></a:r></a:p>
            <a:p/>
            <a:p><a:r><a:rPr lang="de-DE"/><a:t>Später</a:t></a:r></a:p>
            """;
        static IEnumerable<string> Spaced(Shape shape) => shape.Text!.Elements(A + "p").Where(paragraph => paragraph.Element(A + "pPr")?.Element(A + "spcBef") is not null).Select(paragraph => paragraph.Value);
        static IEnumerable<string> Lines(Shape shape) => shape.Text!.Elements(A + "p").Select(paragraph => paragraph.Value);
        async Task<(Presentation Deck, string File)> WriteAsync(string file, string text)
        {
            var (deck, answer) = await EditAsync(file, JsonSerializer.Serialize(new { change_shapes = new[] { new { slide = 1, shape = "Text", text } } }));
            return (deck, (string)answer["file_id"]!);
        }

        // "Morgen" bekommt Abstand. Vor "Später" steht schon ein leerer Absatz, der bleibt der Abstand.
        var (spaced, file) = await WriteAsync(Put(SlideTests.Deck(Text("2", "Text", "{2|2|20|10}", Body))), "Heute\nneu\n\nMorgen\n\nSpäter\nEnde");
        Assert.Equal(["Heute", "neu", "Morgen", "", "Später", "Ende"], Lines(Find(spaced, 1, "Text")));
        Assert.Equal(["Morgen"], Spaced(Find(spaced, 1, "Text")));

        // read_pptx zeigt den Abstand nicht. Der zurückgegebene Text ändert ihn deshalb auch nicht, und eine neue Zeile erbt ihn nicht.
        // Der leere Absatz bleibt hinter der Zeile, auf die er folgte.
        var shown = await server.ReadAsync("read_pptx", new { file });
        Assert.Contains("Heute\n      neu\n      Morgen\n      Später\n      Ende", shown, StringComparison.Ordinal);
        var (same, _) = await WriteAsync(file, "Heute\nneu\nMorgen\nÜbermorgen\nSpäter\nEnde");
        Assert.Equal(["Heute", "neu", "Morgen", "", "Übermorgen", "Später", "Ende"], Lines(Find(same, 1, "Text")));
        Assert.Equal(["Morgen"], Spaced(Find(same, 1, "Text")));
    }

    [Fact]
    public async Task Shapes_disappear_with_their_animations()
    {
        static string Effect(int id, int target) =>
            $"""
            <p:par><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{id + 1}" dur="1" fill="hold"/>
            <p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>
            """;

        Presentation Deck()
        {
            var deck = SlideTests.Deck(
                Text("2", "Kasten", "{2|2|4|2}", "<a:p><a:r><a:t>Bleibt</a:t></a:r></a:p>")
                + "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"3\" name=\"Gruppe\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" + Text("4", "Kasten", "{12|2|4|2}", "<a:p><a:r><a:t>Weg</a:t></a:r></a:p>") + "</p:grpSp>");
            deck.Package.Tree(deck.Slides[0]).Add(XElement.Parse($"""
                <p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
                <p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{Effect(3, 2)}{Effect(5, 4)}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>
                <p:bldLst><p:bldP spid="4" grpId="0"/></p:bldLst></p:timing>
                """));
            return deck;
        }

        var file = Put(Deck());
        await server.RefuseAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "template": "{{file}}", "change_shapes": [{"slide": 1, "shape": "Kasten", "delete": true}]}""")!, "2, 4");
        Assert.Contains("\"Kasten\" (id 4, text box", (await server.ReadAsync("read_pptx", new { file })).Replace("auto shape", "text box", StringComparison.Ordinal), StringComparison.Ordinal);
        var (result, _) = await EditAsync(file, """{"change_shapes": [{"slide": 1, "shape": "id 4", "delete": true}]}""");
        var slide = result.Package.Tree(result.Slides[0]);
        Assert.Equal("Bleibt", string.Concat(slide.Descendants(A + "t").Select(node => node.Value)));
        Assert.Empty(slide.Descendants(P + "grpSp"));
        Assert.Equal("2", Assert.Single(slide.Descendants(P + "spTgt")).Get("spid"));
        Assert.Empty(slide.Descendants(P + "bldLst"));

        (result, _) = await EditAsync(file, """{"change_shapes": [{"slide": 1, "shape": "id 4", "delete": true}, {"slide": 1, "shape": "Kasten", "delete": true}], "slides": [{"title": "x"}]}""");
        Assert.Empty(result.Package.Tree(result.Slides[0]).Descendants(P + "timing"));
    }

    [Fact]
    public async Task Pictures_are_exchanged_and_deleted()
    {
        var (old, other) = (server.OpenWebUi.Put("a", "a.png", ServerFixture.Picture(200, 100)), server.OpenWebUi.Put("a", "b.png", ServerFixture.Picture(100, 100)));
        var (_, original) = await server.CreateAsync("create_pptx", new { filename = "x", slides = new[] { new { title = "Bild", image = old } } });
        var file = server.OpenWebUi.Put("a", "x.pptx", original);
        var before = Find(new Presentation(Package.Load(original)), 1, "Picture 3").OwnBox!.Value;

        var (result, _) = await EditAsync(file, JsonSerializer.Serialize(new { replace_images = new Dictionary<string, string> { ["image1.png"] = other } }));
        var box = Find(result, 1, "Picture 3").OwnBox!.Value;
        Assert.Equal(box.Width, box.Height);
        Assert.Equal(before.Top + (before.Height / 2.0), box.Top + (box.Height / 2.0), 2.0);
        Assert.Single(result.Package.Names, name => name.StartsWith("ppt/media/", StringComparison.Ordinal));

        (result, _) = await EditAsync(file, """{"replace_images": {"image1.png": ""}}""");
        Assert.Empty(result.Package.Tree(result.Slides[0]).Descendants(P + "pic"));
        Assert.DoesNotContain(result.Package.Names, name => name.StartsWith("ppt/media/", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("""{"delete_slides": "3"}""", "There are 2 slides")]
    [InlineData("""{"delete_slides": "1-2"}""", "takes all slides")]
    [InlineData("""{"slide_order": "2"}""", "1 is missing")]
    [InlineData("""{"slide_order": "2,1,2"}""", "slide 2 appears twice")]
    [InlineData("""{"slides": [{"title": "x", "after_slide": 5}]}""", "slides[0].after_slide")]
    [InlineData("""{"change_shapes": [{"slide": 1, "shape": "Nix", "delete": true}]}""", "\"Title 1\" (id 2)")]
    [InlineData("""{"change_shapes": [{"slide": 1, "shape": "Title 1"}]}""", "changes nothing")]
    [InlineData("""{"change_shapes": [{"slide": 1, "shape": "Title 1", "width": 0}]}""", "width")]
    [InlineData("""{"replace_images": {"image9.png": ""}}""", "image9.png")]
    [InlineData("""{"delete_slides": "1", "keep_template_slides": false}""", "keep_template_slides")]
    public async Task Mistakes_are_explained(string changes, string hint)
    {
        var (template, _) = await server.CreateAsync("create_pptx", new { filename = "v", slides = new[] { new { title = "A" }, new { title = "B" } } });
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("x", (string)template["file_id"]!);
        await server.RefuseAsync("create_pptx", call, hint);
    }
}

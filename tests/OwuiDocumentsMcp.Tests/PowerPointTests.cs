using System.Text.Json.Nodes;
using System.Xml.Linq;
using ClosedXML.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

public sealed class PowerPointTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private async Task<string> SlidesAsync(JsonNode answer, string? slides = null) =>
        await server.ReadAsync("read_pptx", new { file = (string)answer["file_id"]!, slides });

    [Fact]
    public async Task Slides_use_layouts_and_native_objects()
    {
        var image = server.OpenWebUi.Put("a", "b.png", ServerFixture.Picture(3000, 1000));
        var (answer, data) = await server.CreateAsync("create_pptx", JsonNode.Parse($$"""
            {
              "filename": "Deck",
              "slides": [
                {"title": "Start", "subtitle": "Anlass"},
                {"title": "Punkte", "content": "Satz mit [Link](https://example.com)\n- a\n  - **b**\n1. eins", "notes": "Notiz\nzwei"},
                {
                  "title": "Beides", "table": [["A", "B"], ["x", 1.5]],
                  "chart": {"type": "bar", "categories": ["2025", "=Q2"], "series": {"2026": [1, null]}, "title": "T", "number_format": "0.0"}
                },
                {"title": "Bild", "content": "- links", "image": "{{image}}"}
              ]
            }
            """)!);
        Assert.Null(answer["warnings"]);
        var overview = await server.ReadAsync("inspect_document", new { file = (string)answer["file_id"]! });
        Assert.Contains("1. Start [layout \"Title Slide\"]", overview, StringComparison.Ordinal);
        Assert.Contains("2. Punkte [layout \"Title and Content\"] (notes)", overview, StringComparison.Ordinal);
        Assert.Contains("3. Beides [layout \"Two Content\"] (chart, table)", overview, StringComparison.Ordinal);

        var text = await SlidesAsync(answer);
        string[] expected =
        [
            "Satz mit [Link](https://example.com)\n      a\n        **b**\n      eins", "Notes:\n    Notiz\n    zwei", "| x | 1.5 |",
            "bar chart 'T'\n        categories: 2025, =Q2\n        2026: 1, -", "description: Bild",
        ];
        Assert.All(expected, part => Assert.Contains(part, text, StringComparison.Ordinal));

        var package = Package.Load(data);
        var properties = package.Tree("docProps/core.xml");
        Assert.Equal("Start", properties.Element(Ns.Dc + "title")?.Value);
        Assert.Null(properties.Element(Ns.Dc + "creator"));
        var third = package.Tree("ppt/slides/slide3.xml");
        Assert.Equal(["title", "sldNum"], third.Descendants(P + "ph").Select(node => node.Get("type"))); // Keine leeren Platzhalter
        var ids = third.Descendants(P + "cNvPr").Select(node => node.Get("id")).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
        var picture = package.Tree("ppt/slides/slide4.xml").Descendants(P + "pic").Single().Descendants(A + "ext").Single();
        Assert.Equal(3.0, picture.Long("cx") / (double)picture.Long("cy"), 2);

        // Hinter "Daten bearbeiten" steckt eine echte Arbeitsmappe.
        using var book = new XLWorkbook(new MemoryStream(package.Read(package.Names.Single(name => name.EndsWith(".xlsx", StringComparison.Ordinal)))));
        Assert.Equal(("2026", "=Q2", 1), (book.Worksheet(1).Cell("B1").GetText(), book.Worksheet(1).Cell("A3").GetText(), book.Worksheet(1).Cell("B2").GetDouble()));
    }

    [Fact]
    public async Task Prepared_slides_are_filled()
    {
        var (template, _) = await server.CreateAsync("create_pptx", JsonNode.Parse("""
            {
              "filename": "v",
              "slides": [{
                "title": "Projekt {{name}}", "content": "{{punkte}}", "table": [["a", "b"], ["{{t.a}}", "{{t.b}}"]], "layout": "Two Content",
                "notes": "Für {{name}}"
              }]
            }
            """)!);
        var file = (string)template["file_id"]!;
        Assert.Contains("{{name}} on slide 1", await server.ReadAsync("inspect_document", new { file }), StringComparison.Ordinal);
        var (answer, _) = await server.CreateAsync("create_pptx", JsonNode.Parse($$"""
            {
              "filename": "x", "template": "{{file}}",
              "values": {"name": "Mond", "punkte": "- eins\n  - zwei", "t": [{"a": 1, "b": "x\ny"}, {"a": 3, "b": 4}]},
              "replace": {"Projekt": "Vorhaben"},
              "slides": [{"title": "Neu", "content": "- x"}]
            }
            """)!);
        Assert.Null(answer["placeholders_without_value"]);
        var text = await SlidesAsync(answer);
        string[] expected = ["Vorhaben Mond", "      eins\n        zwei", "| 1 | x / y |\n      | 3 | 4 |", "Für Mond", "## Slide 2 of 2"];
        Assert.All(expected, part => Assert.Contains(part, text, StringComparison.Ordinal));
    }

    [Fact]
    public async Task Slides_of_uploads_stay_unless_asked()
    {
        var image = server.OpenWebUi.Put("a", "b.png", ServerFixture.Picture(10, 10));
        var (template, _) = await server.CreateAsync("create_pptx", new { filename = "v", slides = new[] { new { title = "Alt", image, notes = "n" } } });
        var slides = new[] { new { title = "Neu", content = "x" } };
        var (answer, _) = await server.CreateAsync("create_pptx", new { filename = "x", template = (string)template["file_id"]!, slides });
        var text = await SlidesAsync(answer);
        Assert.Contains("Alt", text, StringComparison.Ordinal);
        Assert.Contains("Neu", text, StringComparison.Ordinal);

        (answer, var data) = await server.CreateAsync("create_pptx", new { filename = "x", template = (string)template["file_id"]!, slides, keep_template_slides = false });
        Assert.DoesNotContain("Alt", await SlidesAsync(answer), StringComparison.Ordinal);
        var names = Package.Load(data).Names;
        Assert.DoesNotContain(names, name => name.StartsWith("ppt/media/", StringComparison.Ordinal) || name.StartsWith("ppt/notesSlides/", StringComparison.Ordinal));
        Assert.Contains("ppt/slides/slide1.xml", names);
    }

    [Fact]
    public async Task Empty_lines_between_groups_become_space()
    {
        var slides = new[]
        {
            new { title = "Gruppen", content = "Heute\n- a\n- b\n\nMorgen\n- c\n\n\nSpäter" },
            // Eine Leerzeile nach jeder Zeile ist nur die Gewohnheit aus Markdown.
            new { title = "Markdown", content = "eins\n\nzwei\n\ndrei" },
        };
        var (answer, data) = await server.CreateAsync("create_pptx", new { filename = "x", slides });
        var package = Package.Load(data);
        static List<XElement> Body(XElement slide) => [.. slide.Descendants(P + "sp").Single(shape => shape.Descendants(A + "t").Any(text => text.Value is "Heute" or "eins")).Descendants(A + "p")];
        static IEnumerable<string> Spaced(List<XElement> body) => body.Where(paragraph => paragraph.Element(A + "pPr")?.Element(A + "spcBef") is not null).Select(paragraph => paragraph.Value);

        var groups = Body(package.Tree("ppt/slides/slide1.xml"));
        Assert.Equal(["Heute", "a", "b", "Morgen", "c", "Später"], groups.Select(paragraph => paragraph.Value)); // Kein leerer Absatz
        Assert.Equal(["Morgen", "Später"], Spaced(groups));
        Assert.All(groups.Descendants(A + "spcPct"), space => Assert.Equal("100000", space.Get("val")));
        Assert.Empty(Spaced(Body(package.Tree("ppt/slides/slide2.xml"))));
        Assert.Null(answer["warnings"]);
    }

    [Fact]
    public async Task Long_text_shrinks_and_warns()
    {
        var content = string.Join('\n', Enumerable.Repeat("- viel Text viel Text viel Text", 60));
        var (answer, data) = await server.CreateAsync("create_pptx", new { filename = "x", slides = new[] { new { title = "T", content } } });
        Assert.Contains("too long", (string?)answer["warnings"]![0], StringComparison.Ordinal);
        Assert.NotNull(Package.Load(data).Tree("ppt/slides/slide1.xml").Descendants(A + "normAutofit").Single().Get("fontScale"));
    }

    [Theory]
    [InlineData("""{"title": "x", "content": "a", "content_right": "b", "table": [["c"]]}""", "at most two")]
    [InlineData("""{"title": "x", "layout": "Nope"}""", "\"Title Only\"")]
    [InlineData("""{"title": "x", "placeholders": {"99": "a"}}""", "has no placeholder")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": ["a"], "series": {"s": [1, 2]}}}""", "2 values for 1")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": ["a", "b"], "series": {}}}""", "chart.series is empty. Pass one list of numbers for each series under its name, with one number per category: {\"Name of the series\": [1, 2]}.")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": [], "series": {"s": []}}}""", "the chart has no categories. Pass the labels in chart.categories")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": ["a"], "series": [[1]]}}""", "chart.series: expected an object with the names as keys")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": ["a"], "series": [{"name": "s", "values": [1], "color": "red"}]}}""", "chart.series: expected an object with the names as keys")]
    [InlineData("""{"title": "x", "chart": {"type": "pie", "categories": ["a"], "series": [{"name": "s", "values": [1, "viel"]}]}}""", "chart.series.s[1]: expected a number")]
    public async Task Mistakes_are_explained(string slide, string hint) =>
        await server.RefuseAsync("create_pptx", JsonNode.Parse($$"""{"filename": "x", "slides": [{{slide}}] }""")!, hint);

    [Fact]
    public async Task Series_may_come_as_a_list_with_names()
    {
        // So schreiben es viele Diagrammbibliotheken, und kleine Modelle schicken es deshalb oft so.
        static JsonNode Deck(string series) => JsonNode.Parse(
            """{"filename": "x", "slides": [{"title": "T", "chart": {"type": "line", "categories": ["Q1", "Q2"], "series": SERIES}}]}""".Replace("SERIES", series, StringComparison.Ordinal))!;
        var (asMap, _) = await server.CreateAsync("create_pptx", Deck("""{"2025": [1, 2], "Plan": [3, null]}"""));
        var (asList, _) = await server.CreateAsync("create_pptx", Deck("""[{"values": [1, 2], "name": 2025}, {"label": "Plan", "data": [3, null]}]"""));
        var text = await SlidesAsync(asList);
        Assert.Contains("2025: 1, 2\n", text, StringComparison.Ordinal);
        Assert.Contains("Plan: 3, -", text, StringComparison.Ordinal);
        Assert.Equal(await SlidesAsync(asMap), text);

        // Oder je Reihe ein Objekt mit ihrem Namen als Feld.
        var (asMaps, _) = await server.CreateAsync("create_pptx", Deck("""[{"2025": [1, 2]}, {"Plan": [3, null]}]"""));
        Assert.Equal(text, await SlidesAsync(asMaps));
    }

    [Theory]
    [InlineData("- links\n- Text", "Title Only")]
    [InlineData("[Quelle]: https://example.com/x", "Title and Content")]
    public async Task Text_is_never_lost(string content, string layout)
    {
        var (answer, _) = await server.CreateAsync("create_pptx", new { filename = "x", slides = new[] { new { title = "T", content, layout } } });
        var text = await SlidesAsync(answer);
        Assert.All(content.Replace("- ", "", StringComparison.Ordinal).Split('\n', ' '), word => Assert.Contains(word, text, StringComparison.Ordinal));
    }
}

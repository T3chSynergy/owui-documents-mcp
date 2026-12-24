using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

public sealed class WordTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace W = Ns.W;

    private const string Report = """
        # Bericht

        [[TOC]]

        ## Teil eins

        Text mit **fett**, *kursiv*, ~~weg~~, `code` und [Link](https://example.com).

        - a
          - b
        - c

        1. eins
        2. zwei

        Dazwischen.

        1. wieder eins

        | Name | Zahl |
        |---|---:|
        | x | 1 |

        > Zitat

        ```
        Zeile 1
        ```

        [[PAGEBREAK]]

        ### Unterteil
        """;

    private static XElement Body(byte[] data) => Package.Load(data).Tree("word/document.xml").Element(W + "body")!;

    private static string[] Texts(byte[] data) => [.. Body(data).Elements(W + "p").Select(p => p.Descendants(W + "t").TextOf())];

    [Fact]
    public async Task Markdown_becomes_real_word_structure()
    {
        var (answer, data) = await server.CreateAsync("create_docx", new { filename = "Bericht", content = Report, title = "T" });
        var text = await server.ReadAsync("read_docx", new { file = (string)answer["file_id"]! });
        string[] expected =
        [
            "(Title) Bericht", "(Heading 1) # Teil eins", "**fett**, *kursiv*", "[Link](https://example.com)", "(Heading 2) ## Unterteil",
            "(List Bullet, bullet level 1) a", "(List Bullet 2, bullet level 1) b", "| x | 1 |", "(Quote) Zitat",
        ];
        Assert.All(expected, part => Assert.Contains(part, text, StringComparison.Ordinal));

        var body = Body(data);
        Assert.Contains("TOC \\o \"1-3\"", body.Descendants(W + "instrText").TextOf(), StringComparison.Ordinal);
        Assert.Contains(body.Descendants(W + "br"), node => node.Get(W + "type") == "page");
        Assert.NotNull(body.Descendants(W + "tblHeader").FirstOrDefault());
        var numbers = body.Elements(W + "p").Where(p => p.Descendants(W + "t").TextOf() is "eins" or "zwei" or "wieder eins")
            .Select(p => p.Descendants(W + "numId").Single().Get(W + "val")).ToList();
        Assert.Equal(numbers[0], numbers[1]);
        Assert.NotEqual(numbers[1], numbers[2]); // Die zweite Liste beginnt wieder bei 1.
        Assert.Equal("T", Package.Load(data).Tree("docProps/core.xml").Element(Ns.Dc + "title")?.Value);
    }

    [Fact]
    public async Task Images_fit_the_page()
    {
        var image = server.OpenWebUi.Put("a", "b.png", ServerFixture.Picture(3000, 1000));
        var (_, data) = await server.CreateAsync("create_docx", new { filename = "x", content = $"![Logo]({image})" });
        var size = Body(data).Descendants(Ns.Wp + "extent").Single();
        Assert.Equal(16.0, size.Long("cx") / 360_000.0, 1);
        Assert.Equal(3.0, size.Long("cx") / (double)size.Long("cy"), 2);
        Assert.Equal("Logo", Body(data).Descendants(Ns.Wp + "docPr").Single().Get("descr"));
        await server.RefuseAsync("create_docx", new { filename = "x", content = "![x](http://169.254.169.254/latest)" }, "web cannot be loaded");
    }

    private static byte[] Template() => ServerFixture.Word("""
        <w:sdt><w:sdtPr><w:alias w:val="Betreff"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Klicken Sie hier</w:t></w:r></w:p></w:sdtContent></w:sdt>
        <w:p><w:r><w:t>Hallo {{ku</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>nde.na</w:t></w:r><w:r><w:t>me}}, willkommen.</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr><w:r><w:t>{{content}}</w:t></w:r></w:p>
        <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
          <w:tr><w:tc><w:p><w:r><w:t>Pos</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:p><w:r><w:t>{{items.#}}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>{{items.name}}</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p><w:r><w:t>{{adresse}} Ende</w:t></w:r></w:p>
        """, package =>
        {
            package.Add(
                "word/header1.xml",
                Xml.Parse($$$"""<w:hdr xmlns:w="{{{Ns.W}}}"><w:p><w:r><w:t>Kopf {{nr}}</w:t></w:r></w:p></w:hdr>"""),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
            package.Tree("word/document.xml").Descendants(W + "sectPr").Last().AddFirst(new XElement(
                W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(Ns.R + "id", package.Relate("word/document.xml", "header", "word/header1.xml"))));
        });

    [Fact]
    public async Task Template_is_filled()
    {
        var file = server.OpenWebUi.Put("a", "v.docx", Template());
        var overview = await server.ReadAsync("inspect_document", new { file });
        Assert.Contains("{{kunde.name}}", overview, StringComparison.Ordinal);
        Assert.Contains("Content controls (fill them through `values`): Betreff", overview, StringComparison.Ordinal);

        var (answer, data) = await server.CreateAsync("create_docx", JsonNode.Parse($$"""
            {
              "filename": "x", "template": "{{file}}", "content": "Erster Absatz\n\n- Punkt",
              "values": {
                "kunde": {"name": "Müller"}, "nr": 7, "betreff": "Angebot", "adresse": "Weg 1\nOrt",
                "items": [{"name": "A"}, {"name": "B"}]
              },
              "replace": {"willkommen": "guten Tag", "gibt es nicht": "x"}
            }
            """)!);
        Assert.Equal("gibt es nicht", (string?)Assert.Single(answer["text_not_found"]!.AsArray()));
        Assert.Null(answer["placeholders_without_value"]);
        Assert.Null(answer["values_without_placeholder"]);
        var text = await server.ReadAsync("read_docx", new { file = (string)answer["file_id"]! });
        string[] expected =
        [
            "(content control Betreff)\n[1] (Normal) Angebot", "Hallo Müller, guten Tag.",
            "(Body Text) Erster Absatz", // Übernimmt die Formatvorlage des Absatzes mit {{content}}.
            "(List Bullet, bullet level 1) Punkt", "| Pos | Name |\n| 1 | A |\n| 2 | B |", "Weg 1\nOrt Ende",
        ];
        Assert.All(expected, part => Assert.Contains(part, text, StringComparison.Ordinal));
        Assert.Equal("Kopf 7", Package.Load(data).Tree("word/header1.xml").Value);
    }

    [Fact]
    public async Task Uploaded_file_is_extended_and_can_be_emptied()
    {
        var template = server.OpenWebUi.Put("a", "alt.docx", ServerFixture.Word("<w:p><w:r><w:t>Bestand</w:t></w:r></w:p>"));
        var (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", template, content = "Neu" });
        Assert.Equal(["Bestand", "Neu"], Texts(data));
        Assert.Contains("follows after", (string?)answer["notes"]![0], StringComparison.Ordinal);
        (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template, content = "Neu", keep_template_content = false });
        Assert.Equal(["Neu"], Texts(data));
    }

    [Fact]
    public async Task Text_goes_between_existing_blocks_and_leaves_them_alone()
    {
        var original = ServerFixture.Word("""
            <w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent>
              <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Betrieb</w:t></w:r></w:p>
              <w:p><w:r><w:t>Anhang</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            </w:sdtContent></w:sdt>
            <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Betrieb</w:t></w:r></w:p>
            <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:bookmarkStart w:id="1" w:name="Stelle"/><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr><w:t>Die Sicherungen liegen getrennt vom System und werden getestet.</w:t></w:r></w:p>
            <w:bookmarkEnd w:id="1"/>
            <w:p><w:r><w:t xml:space="preserve">Wartung </w:t></w:r><w:ins w:id="2" w:author="Eva"><w:r><w:t>neu</w:t></w:r></w:ins><w:del w:id="3" w:author="Eva"><w:r><w:delText>alt</w:delText></w:r></w:del></w:p>
            <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Zelle</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/><w:cols w:num="2" w:space="706"/></w:sectPr></w:pPr><w:r><w:t>Ende des Abschnitts</w:t></w:r></w:p>
            <w:p><w:r><w:t>Anhang</w:t></w:r></w:p>
            """);
        var template = server.OpenWebUi.Put("a", "konzept.docx", original);
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template,
            insert = new object[]
            {
                new { after_block = 7, content = "| A | B |\n|---|---|\n| 1 | 2 |" },
                new { after_block = 1, content = "Vor dem Text" },
                new { after_block = 4, content = "## Wiederherstellung\n\nIn **vier** Stunden" },
                new { after_block = 6, content = "| C |\n|---|\n| 3 |" },
                new { after_block = 0, content = "Ganz oben" },
            },
        });

        // Ohne die neuen Teile ist alles wie vorher, auch die Reihenfolge.
        string[] added = ["p:Ganz oben", "p:Vor dem Text", "p:Wiederherstellung", "p:In vier Stunden", "tbl:C3", "tbl:AB12", "p:"];
        IEnumerable<string> Rest(byte[] file) => Body(file).Elements().Select(node => $"{node.Name.LocalName}:{node.Value}").Where(line => !added.Contains(line));
        Assert.Equal(Rest(original), Rest(data));
        var nodes = Body(data).Elements().ToList();
        XElement After(string text) => nodes[nodes.FindIndex(node => node.Value.Contains(text, StringComparison.Ordinal)) + 1];

        Assert.Equal("Ganz oben", nodes[0].Value);
        Assert.Equal("Vor dem Text", After("TOC").Value); // Im Verzeichnis selbst ginge der Text beim Aktualisieren verloren.
        Assert.Equal("bookmarkEnd", After("Sicherungen").Name.LocalName);
        var text = After("Wiederherstellung");
        Assert.Equal("both", text.Element(W + "pPr")?.Element(W + "jc")?.Get(W + "val"));
        Assert.All(text.Elements(W + "r"), run => Assert.Equal("Georgia", run.Element(W + "rPr")?.Element(W + "rFonts")?.Get(W + "ascii")));
        Assert.Equal("p", After("Zelle").Name.LocalName); // Sonst würden beide Tabellen zu einer.

        var section = nodes.Single(node => node.Descendants(W + "sectPr").Any() && node.Name == W + "p");
        Assert.Equal("AB12", nodes[nodes.IndexOf(section) - 1].Value);
        Assert.Equal(4600, nodes[nodes.IndexOf(section) - 1].Descendants(W + "gridCol").Sum(column => column.Int(W + "w")), 3.0); // Eine der beiden Spalten.

        Assert.Equal("true", Package.Load(data).Tree("word/settings.xml").Element(W + "updateFields")?.Get(W + "val"));
        Assert.Contains("update the fields", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
    }

    /// <summary>Lehnt alle eigenen Änderungen ab, wie es Word tut.</summary>
    private static void Reject(XElement body, string author)
    {
        List<XElement> Own(params string[] names) => [.. body.Descendants().Where(node => names.Contains(node.Name.LocalName) && node.Get(W + "author") == author)];

        Own("ins").Where(mark => mark.Parent!.Name == W + "trPr").ToList().ForEach(mark => mark.Parent!.Parent!.Remove());
        body.Descendants(W + "tbl").Where(table => !table.Elements(W + "tr").Any()).ToList().ForEach(table => table.Remove());
        foreach (var change in Own("pPrChange"))
        {
            var properties = change.Parent!;
            var section = properties.Element(W + "sectPr");
            properties.ReplaceNodes(change.Element(W + "pPr")!.Elements(), section);
        }

        Own("ins").Where(mark => mark.Parent!.Name != W + "rPr").ToList().ForEach(mark => mark.Remove());
        foreach (var mark in Own("del"))
        {
            mark.Descendants(W + "delText").ToList().ForEach(node => node.Name = W + "t");
            mark.ReplaceWith(mark.Elements());
        }

        // Fällt eine Absatzmarke weg, gehört der Text zum folgenden Absatz und übernimmt dessen Format.
        foreach (var paragraph in Own("ins").Select(mark => mark.Ancestors(W + "p").First()).Reverse())
        {
            var next = paragraph.ElementsAfterSelf().FirstOrDefault(node => node.Name == W + "p");
            var content = paragraph.Elements().Where(node => node.Name != W + "pPr").ToList();
            if (content.Count > 0 && next!.Element(W + "pPr") is { } properties)
            {
                properties.AddAfterSelf(content);
            }
            else if (content.Count > 0)
            {
                next!.AddFirst(content);
            }

            paragraph.Remove();
        }
    }

    [Fact]
    public async Task Changes_can_be_tracked_and_rejected()
    {
        var original = ServerFixture.Word("""
            <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Die Sicherung läuft </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>jede Nacht um zwei</w:t></w:r><w:r><w:t xml:space="preserve"> Uhr.</w:t></w:r></w:p>
            <w:p><w:ins w:id="7" w:author="Eva"><w:r><w:t>Eva schreibt drei Wörter dazu.</w:t></w:r></w:ins></w:p>
            <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>Ende des Abschnitts</w:t></w:r></w:p>
            <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Schluss</w:t></w:r></w:p>
            """);
        var template = server.OpenWebUi.Put("a", "konzept.docx", original);
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template,
            track_changes = true,
            replace = new Dictionary<string, string>
            {
                ["Die Sicherung läuft jede Nacht um zwei Uhr."] = "Die Sicherung läuft jeden Abend um zehn Uhr.",
                ["drei"] = "vier",
                ["vier Wörter"] = "Wörter",
            },
            insert = new object[]
            {
                new { after_block = 1, content = "Neu mit [Link](https://example.com)\n\n| A |\n|---|\n| 1 |" },
                new { after_block = 3, content = "Noch im Abschnitt" },
            },
            content = "Ganz am Ende",
        });
        Assert.Contains("tracked under the name", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);

        // Nur die geänderten Wörter sind markiert, und der neue Text gilt nicht als Evas Text.
        var body = Body(data);
        var first = body.Elements(W + "p").First();
        Assert.Equal(["jede Nacht", "zwei"], first.Elements(W + "del").Select(node => node.Value));
        Assert.Equal(["jeden Abend", "zehn"], first.Elements(W + "ins").Select(node => node.Value));
        Assert.All(first.Elements(W + "ins"), node => Assert.NotNull(node.Element(W + "r")!.Element(W + "rPr")!.Element(W + "b")));
        var file = server.OpenWebUi.Put("a", "neu.docx", data);
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.All(
            ["[+Eva schreibt [-drei-]+][+[- -]Wörter dazu.+]", "[+Neu mit +][[+Link+]](https://example.com)", "[+Ganz am Ende+]"],
            part => Assert.Contains(part, text, StringComparison.Ordinal));
        Assert.Contains("by KI-Assistent, Eva", await server.ReadAsync("inspect_document", new { file }), StringComparison.Ordinal);

        // Der Abschnittswechsel steht hinter dem neuen Text.
        Assert.Equal("Noch im Abschnitt", body.Descendants(W + "sectPr").First().Ancestors(W + "p").First().Value);

        static IEnumerable<string> Shape(XElement body) => body.Elements().Select(node =>
            $"{node.Name.LocalName} {node.Element(W + "pPr")?.Elements().Where(property => property.Name != W + "rPr").Aggregate("", (all, property) => all + property.ToString(SaveOptions.DisableFormatting))} {node.Value}");
        Reject(body, "KI-Assistent");
        Assert.Equal(Shape(Body(original)), Shape(body));
    }

    [Fact]
    public async Task Tracking_follows_the_document_unless_told_otherwise()
    {
        static byte[] File(string setting) => ServerFixture.Word(
            "<w:p><w:r><w:t>alt</w:t></w:r></w:p>", package => package.Tree("word/settings.xml").AddFirst(Xml.Parse(setting.Replace("/>", $" xmlns:w=\"{Ns.W}\"/>", StringComparison.Ordinal))));
        var replace = new { alt = "neu" };
        var tracked = server.OpenWebUi.Put("a", "an.docx", File("<w:trackRevisions/>"));
        Assert.Contains("Track Changes is switched on", await server.ReadAsync("inspect_document", new { file = tracked }), StringComparison.Ordinal);
        var (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", template = tracked, replace });
        Assert.Single(Body(data).Descendants(W + "ins"));
        Assert.Contains("how the document is set up", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
        (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template = tracked, replace, track_changes = false });
        Assert.Empty(Body(data).Descendants(W + "ins"));

        var plain = server.OpenWebUi.Put("a", "aus.docx", File("<w:trackRevisions w:val=\"0\"/>"));
        (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", template = plain, replace });
        Assert.Empty(Body(data).Descendants(W + "ins"));
        Assert.Contains("offer a version with track_changes=true", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
        (answer, _) = await server.CreateAsync("create_docx", new { filename = "x", content = "Neu", track_changes = true });
        Assert.Contains("had no effect", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Comments_are_added_and_answered()
    {
        var template = server.OpenWebUi.Put("a", "konzept.docx", ServerFixture.Word("""
            <w:p><w:r><w:t xml:space="preserve">Die Sicherung läuft </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>jede Nacht</w:t></w:r><w:r><w:t>.</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Zelle</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:r><w:t>Zelle</w:t></w:r></w:p>
            """));
        var (_, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template,
            insert = new[] { new { after_block = 1, content = "Ganz neuer Satz" } },
            comments = new object[]
            {
                new { block = 1, quote = "läuft **jede Nacht**", text = "Reicht das?\nBitte prüfen." },
                new { block = 2, text = "Tabelle fehlt" },
                new { quote = "neuer", text = "Warum neu" },
            },
        });
        var file = server.OpenWebUi.Put("a", "mit.docx", data);
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.All(
            [
                "Die Sicherung ⟦comment 0: läuft **jede Nacht**⟧.\n    ⟦comment 0 by KI-Assistent, 20", ": Reicht das? Bitte prüfen.⟧",
                "| ⟦comment 1: Zelle⟧ |", "Ganz ⟦comment 2: neuer⟧ Satz",
            ],
            part => Assert.Contains(part, text, StringComparison.Ordinal));

        // Antworten hängen am ersten Kommentar, auch die Antwort auf eine Antwort.
        (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template = file, comments = new[] { new { reply_to = 0, text = "Ja" } } });
        file = server.OpenWebUi.Put("a", "antwort.docx", data);
        (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template = file, comments = new[] { new { reply_to = 3, text = "Danke" } } });
        Package.Load(data).Tree("word/commentsExtended.xml").Elements().First().Attributes().Single(attribute => attribute.Name.LocalName == "done").Value = "1";
        file = server.OpenWebUi.Put("a", "danke.docx", data);
        var overview = await server.ReadAsync("inspect_document", new { file });
        Assert.Matches("3 by KI-Assistent, [0-9-]+, on block 1, answers 0: Ja", overview);
        Assert.Matches("4 by KI-Assistent, [0-9-]+, on block 1, answers 0: Danke", overview);

        await server.RefuseAsync("create_docx", new { filename = "x", template, comments = new[] { new { text = "x", quote = "Zelle" } } }, "occurs in 2 paragraphs");
        await server.RefuseAsync("create_docx", new { filename = "x", template, comments = new[] { new { text = "x", block = 1, quote = "fehlt" } } }, "was not found in this block");
        await server.RefuseAsync("create_docx", new { filename = "x", template, comments = new[] { new { text = "x", block = 4 } } }, "between 1 and 3");
        await server.RefuseAsync("create_docx", new { filename = "x", template, comments = new[] { new { text = "x", reply_to = 4 } } }, "has no comments");
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, comments = new[] { new { text = "x", reply_to = 9 } } }, "Known are 0, 1, 2, 3, 4");
        await server.RefuseAsync("create_docx", new { filename = "x", template, comments = new[] { new { text = "x" } } }, "needs a place");
        await server.RefuseAsync("create_docx", new { filename = "x", content = "x", comments = new[] { new { text = "x", block = 1 } } }, "need a `template`");
    }

    [Theory]
    [InlineData("Frist 10 Tage", "Frist 14 Tage", "10>14")]
    [InlineData("rot, grün", "blau, gelb", "rot, grün>blau, gelb")]
    [InlineData("Ende", "Das Ende naht", ">Das |> naht")]
    [InlineData("eins zwei drei", "eins drei", "zwei >")]
    [InlineData("Alles ganz anders hier", "Neu geschrieben, hier", "Alles ganz anders hier>Neu geschrieben, hier")]
    public void Only_changed_words_are_marked(string before, string after, string expected) =>
        Assert.Equal(expected, string.Join('|', Word.TextChanges.Between(before, after).Select(change => $"{before[change.Start..change.End]}>{change.Text}")));

    [Fact]
    public async Task Reading_marks_what_is_not_plain_text()
    {
        var file = server.OpenWebUi.Put("a", "x.docx", ServerFixture.Word("""
            <w:p><w:r><w:t xml:space="preserve">Alt </w:t></w:r><w:ins w:id="1" w:author="x"><w:r><w:t>neu</w:t></w:r></w:ins><w:del w:id="2" w:author="x"><w:r><w:delText>weg</w:delText></w:r></w:del></w:p>
            <w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Kommentiert</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Kapitel</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1"/><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>breit</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            """, package =>
            {
                package.Add(
                    "word/comments.xml",
                    Xml.Parse($"""<w:comments xmlns:w="{Ns.W}"><w:comment w:id="0" w:author="Eva"><w:p><w:r><w:t>Stimmt das?</w:t></w:r></w:p></w:comment></w:comments>"""),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
                package.Relate("word/document.xml", "comments", "word/comments.xml");
            }));
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.All(["Alt [+neu+][-weg-]", "⟦comment 0: Kommentiert⟧", "| breit | < |"], part => Assert.Contains(part, text, StringComparison.Ordinal));
        var overview = await server.ReadAsync("inspect_document", new { file });
        Assert.All(["0 by Eva, on block 2: Stimmt das?", "[3] Kapitel", "1 insertions"], part => Assert.Contains(part, overview, StringComparison.Ordinal));
        Assert.Contains("[3] (Heading 1) # Kapitel", await server.ReadAsync("read_docx", new { file, start_block = 3, block_count = 1 }), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Reading_finds_text_in_unusual_places()
    {
        var file = server.OpenWebUi.Put("a", "x.docx", ServerFixture.Word($"""
            <w:p><w:r><w:t xml:space="preserve">vor </w:t></w:r><w:dir w:val="rtl"><w:r><w:t>مرحبا</w:t></w:r><w:bdo w:val="ltr"><w:r><w:t>123</w:t></w:r></w:bdo></w:dir></w:p>
            <w:p><w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>東京</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>
            <w:p><w:r><w:drawing><a:p xmlns:a="{Ns.A}"><a:r><a:t>Form</a:t></a:r></a:p></w:drawing></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Seltsam"/></w:pPr><w:r><w:t>Gliederung</w:t></w:r></w:p>
            """, package => package.Tree("word/styles.xml").Add(Xml.Parse(
                $"""<w:style xmlns:w="{Ns.W}" w:type="paragraph" w:customStyle="1" w:styleId="Seltsam"><w:name w:val="Seltsam"/><w:pPr><w:outlineLvl w:val="-3"/></w:pPr></w:style>"""))));
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.All(["vor مرحبا123", "東京(とうきょう)", "[text box: Form]", "(Seltsam) Gliederung"], part => Assert.Contains(part, text, StringComparison.Ordinal));
        Assert.DoesNotContain("Outline", await server.ReadAsync("inspect_document", new { file }), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Mistakes_are_explained()
    {
        await server.RefuseAsync("create_docx", new { filename = "x", values = new { a = 1 } }, "need a `template`");
        var file = server.OpenWebUi.Put("a", "x.docx", ServerFixture.Word("<w:p><w:r><w:t>{{a}}</w:t></w:r></w:p>"));
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, values = new { a = new { b = 1 } } }, "Address its fields");
        await server.RefuseAsync("read_xlsx", new { file }, "Use read_docx");
        var insert = new[] { new { after_block = 2, content = "x" } };
        await server.RefuseAsync("create_docx", new { filename = "x", insert }, "`insert` needs a `template`");
        await server.RefuseAsync("create_docx", new { filename = "x", insert, template = file }, "between 0 and 1");
        await server.RefuseAsync("create_docx", new { filename = "x", insert, template = file, keep_template_content = false }, "build on the existing text");
        await server.RefuseAsync("create_pptx", new { filename = "x", template = file, values = new { a = 1 } }, "Use create_docx");
    }

    [Fact]
    public async Task Broken_characters_do_no_harm()
    {
        var (answer, _) = await server.CreateAsync("create_docx", new { filename = "x", content = "Steuer\u0001zeichen & <Klammern> 😀\n\n<b>fett</b> A<br>B" });
        var text = await server.ReadAsync("read_docx", new { file = (string)answer["file_id"]! });
        Assert.Contains("Steuerzeichen & <Klammern> 😀", text, StringComparison.Ordinal);
    }
}

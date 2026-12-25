using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Überarbeitungen annehmen und ablehnen, die eine andere Person in Word hinterlassen hat.</summary>
public sealed class WordReviewTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace W = Ns.W;

    /// <summary>
    /// Ein Dokument, wie Word es nach einer Überarbeitung speichert: ersetztes Wort (1), zwei verbundene Absätze (2, 3),
    /// ein neuer Absatz (4, 5), ein verschobener Satz (6 nach 8), geändertes Format (7) und eine Tabelle mit einer
    /// gelöschten und einer neuen Zeile (9).
    /// </summary>
    private static readonly string Reviewed = """
        <w:p><w:r><w:t xml:space="preserve">Die Wartung findet </w:t></w:r><w:del w:id="1" EVA><w:r><w:delText>monatlich</w:delText></w:r></w:del><w:ins w:id="2" EVA><w:r><w:t>wöchentlich</w:t></w:r></w:ins><w:r><w:t xml:space="preserve"> statt.</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:del w:id="3" EVA/></w:rPr></w:pPr><w:r><w:t>Erster Teil</w:t></w:r></w:p>
        <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve"> und zweiter Teil.</w:t></w:r></w:p>
        <w:p><w:pPr><w:rPr><w:ins w:id="4" EVA/></w:rPr></w:pPr><w:r><w:t>Alt.</w:t></w:r></w:p>
        <w:p><w:ins w:id="5" EVA><w:r><w:t>Neu eingefügt.</w:t></w:r></w:ins></w:p>
        <w:moveFromRangeStart w:id="6" EVA w:name="move1"/>
        <w:p><w:pPr><w:rPr><w:moveFrom w:id="7" EVA/></w:rPr></w:pPr><w:moveFrom w:id="8" EVA><w:r><w:t>Verschobener Satz.</w:t></w:r></w:moveFrom></w:p>
        <w:moveFromRangeEnd w:id="6"/>
        <w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="9" EVA><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:b/><w:rPrChange w:id="10" EVA><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Format</w:t></w:r></w:p>
        <w:moveToRangeStart w:id="11" EVA w:name="move1"/>
        <w:p><w:pPr><w:rPr><w:moveTo w:id="12" EVA/></w:rPr></w:pPr><w:moveTo w:id="13" EVA><w:r><w:t>Verschobener Satz.</w:t></w:r></w:moveTo></w:p>
        <w:moveToRangeEnd w:id="11"/>
        <w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
          <w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Dienst</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Preis</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:trPr><w:del w:id="14" EVA/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:del w:id="15" EVA/></w:rPr></w:pPr><w:del w:id="16" EVA><w:r><w:delText>Mail</w:delText></w:r></w:del></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:del w:id="17" EVA/></w:rPr></w:pPr><w:del w:id="18" EVA><w:r><w:delText>10</w:delText></w:r></w:del></w:p></w:tc></w:tr>
          <w:tr><w:trPr><w:ins w:id="19" EVA/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:ins w:id="20" EVA/></w:rPr></w:pPr><w:ins w:id="21" EVA><w:r><w:t>Web</w:t></w:r></w:ins></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:ins w:id="22" EVA/></w:rPr></w:pPr><w:ins w:id="23" EVA><w:r><w:t>20</w:t></w:r></w:ins></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p><w:r><w:t>Schluss</w:t></w:r></w:p>
        """.Replace("EVA", "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"", StringComparison.Ordinal);

    private static readonly string[] Accepted =
        ["Die Wartung findet wöchentlich statt.", "Erster Teil und zweiter Teil.", "Alt.", "Neu eingefügt.", "Format", "Verschobener Satz.", "DienstPreisWeb20", "Schluss"];

    private static readonly string[] Rejected =
        ["Die Wartung findet monatlich statt.", "Erster Teil", " und zweiter Teil.", "Alt.", "Verschobener Satz.", "Format", "DienstPreisMail10", "Schluss"];

    private static XElement Body(byte[] data) => Package.Load(data).Tree("word/document.xml").Element(W + "body")!;

    private static IEnumerable<string> Texts(XElement body) => body.Elements().Where(node => node.Name != W + "sectPr").Select(node => node.Descendants(W + "t").TextOf());

    /// <summary>Alles, was in Word noch als Überarbeitung erschiene.</summary>
    private static IEnumerable<XElement> Marks(XElement body) => body.Descendants().Where(node =>
        node.Name.LocalName is "ins" or "del" or "delText" or "moveFrom" or "moveTo" || node.Name.LocalName.EndsWith("Change", StringComparison.Ordinal)
        || node.Name.LocalName.StartsWith("move", StringComparison.Ordinal));

    private async Task<(XElement Body, JsonNode Answer)> ReviewAsync(string changes, string? body = null)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("fertig", server.OpenWebUi.Put("a", "entwurf.docx", ServerFixture.Word(body ?? Reviewed)));
        var (answer, data) = await server.CreateAsync("create_docx", call);
        return (Body(data), answer);
    }

    [Fact]
    public async Task All_tracked_changes_are_accepted()
    {
        var (body, answer) = await ReviewAsync("""{"accept_changes": "all"}""");
        Assert.Equal(Accepted, Texts(body));
        Assert.Empty(Marks(body));
        Assert.Equal("Tracked changes were accepted in the whole document. None remain in the document.", (string)answer["notes"]![0]!);

        // Der verbundene Absatz gehört zur zweiten Absatzmarke und sieht aus wie sie, das neue Format bleibt.
        var joined = body.Elements(W + "p").ElementAt(1);
        Assert.Equal("both", joined.Element(W + "pPr")!.Element(W + "jc")!.Get(W + "val"));
        Assert.Null(joined.Element(W + "pPr")!.Element(W + "pStyle"));
        var format = body.Elements(W + "p").ElementAt(4);
        Assert.Equal("center", format.Element(W + "pPr")!.Element(W + "jc")!.Get(W + "val"));
        Assert.NotNull(format.Element(W + "r")!.Element(W + "rPr")!.Element(W + "b"));
        Assert.Equal(2, body.Element(W + "tbl")!.Elements(W + "tr").Count());
    }

    [Fact]
    public async Task All_tracked_changes_are_rejected()
    {
        // Auch als Liste, wie manche Modelle eine Auswahl schicken.
        var (body, answer) = await ReviewAsync("""{"reject_changes": ["all"]}""");
        Assert.Equal(Rejected, Texts(body));
        Assert.Empty(Marks(body));
        Assert.Equal("Tracked changes were rejected in the whole document. None remain in the document.", (string)answer["notes"]![0]!);

        Assert.Equal("Heading1", body.Elements(W + "p").ElementAt(1).Element(W + "pPr")!.Element(W + "pStyle")!.Get(W + "val"));
        var format = body.Elements(W + "p").ElementAt(5);
        Assert.Equal("left", format.Element(W + "pPr")!.Element(W + "jc")!.Get(W + "val"));
        var look = format.Element(W + "r")!.Element(W + "rPr")!;
        Assert.Equal(["i"], look.Elements().Select(node => node.Name.LocalName));
    }

    [Fact]
    public async Task Changes_are_decided_block_by_block()
    {
        // "all" gilt für alles, was die andere Angabe nicht nennt.
        var (body, mixed) = await ReviewAsync("""{"accept_changes": "all", "reject_changes": "1"}""");
        Assert.Equal(["Die Wartung findet monatlich statt.", .. Accepted[1..]], Texts(body));
        Assert.Empty(Marks(body));
        Assert.Equal("Tracked changes were accepted in all other blocks and rejected in block 1. None remain in the document.", (string)mixed["notes"]![0]!);

        // Eine Verschiebung hat zwei Hälften. Wer eine nennt, entscheidet über beide, der Rest bleibt offen.
        var (moved, answer) = await ReviewAsync("""{"reject_changes": [6]}""");
        Assert.Equal(1, Texts(moved).Count(text => text == "Verschobener Satz."));
        Assert.DoesNotContain(moved.Descendants(), node => node.Name.LocalName.StartsWith("move", StringComparison.Ordinal));
        Assert.Equal("Verschobener Satz.", moved.Elements(W + "p").ElementAt(5).Descendants(W + "t").TextOf());
        Assert.NotEmpty(Marks(moved));
        // Der zweite Ort der Verschiebung ist weg. Die Tabelle ist in der neuen Datei deshalb Block 8, nicht mehr Block 9.
        Assert.Equal(
            "Tracked changes were rejected in block 6. Still open, neither accepted nor rejected: block 1-2, 4-5, 7-8 of the new file. Block numbers have shifted: these are the new ones.",
            (string)answer["notes"]![0]!);

        // Bleibt die Verschiebung offen, zählen ihre Marken zwischen den Absätzen nicht als Stelle außerhalb der Blöcke.
        var (_, partly) = await ReviewAsync("""{"accept_changes": "1"}""");
        Assert.Equal("Tracked changes were accepted in block 1. Still open, neither accepted nor rejected: block 2, 4-9 of the new file.", (string)partly["notes"]![0]!);

        var text = await server.ReadAsync("read_docx", new { file = server.OpenWebUi.Put("a", "entwurf.docx", ServerFixture.Word(Reviewed)) });
        Assert.Contains("[-monatlich-][+wöchentlich+]", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task What_stays_open_is_named_with_the_blocks_of_the_new_file()
    {
        const string eva = "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"";
        const string outside = "places outside the blocks such as headers and footers, which only 'all' reaches.";
        var original = ServerFixture.Word(
            $"""
            <w:p><w:pPr><w:rPr><w:del w:id="1" {eva}/></w:rPr></w:pPr><w:del w:id="2" {eva}><w:r><w:delText>Weg.</w:delText></w:r></w:del></w:p>
            <w:p><w:r><w:t>Bleibt.</w:t></w:r></w:p>
            <w:p><w:pPr><w:rPr><w:ins w:id="3" {eva}/></w:rPr></w:pPr><w:ins w:id="4" {eva}><w:r><w:t>Neu.</w:t></w:r></w:ins></w:p>
            <w:p><w:r><w:t>Schluss</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>
            """,
            package =>
            {
                package.Add(
                    "word/footnotes.xml",
                    Xml.Parse($"""<w:footnotes xmlns:w="{Ns.W}"><w:footnote w:id="2"><w:p><w:r><w:t>Quelle</w:t></w:r><w:ins w:id="5" {eva}><w:r><w:t xml:space="preserve"> 2026</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>"""),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
                package.Relate("word/document.xml", "footnotes", "word/footnotes.xml");
                package.Add(
                    "word/header1.xml",
                    Xml.Parse($"""<w:hdr xmlns:w="{Ns.W}"><w:p><w:r><w:t>Kopf</w:t></w:r><w:ins w:id="6" {eva}><w:r><w:t xml:space="preserve"> neu</w:t></w:r></w:ins></w:p></w:hdr>"""),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
                var section = package.Tree("word/document.xml").Element(W + "body")!.Element(W + "sectPr")!;
                section.AddFirst(new XElement(W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(Ns.R + "id", package.Relate("word/document.xml", "header", "word/header1.xml"))));
            });

        // Mit dem gelöschten Absatz fällt Block 1 weg. Der neue Absatz ist in der neuen Datei Block 2, nicht mehr Block 3, und
        // die Fußnote gehört zu Block 3.
        var (first, data) = await server.CreateAsync("create_docx", new { filename = "fertig", template = server.OpenWebUi.Put("a", "entwurf.docx", original), accept_changes = "1" });
        Assert.Equal(["Bleibt.", "Neu.", "Schluss"], Texts(Body(data)));
        Assert.Equal(
            $"Tracked changes were accepted in block 1. Still open, neither accepted nor rejected: block 2-3 of the new file. Block numbers have shifted: these are the new ones. Also open: {outside}",
            (string)first["notes"]![0]!);

        // Der nächste Aufruf baut auf der neuen Datei auf. Mit der alten Nummer träfe er den falschen Block.
        var next = server.OpenWebUi.Put("a", "zwischenstand.docx", data);
        var (second, rest) = await server.CreateAsync("create_docx", new { filename = "fertig", template = next, reject_changes = "2" });
        Assert.Equal(["Bleibt.", "Schluss"], Texts(Body(rest)));
        Assert.Equal("Quelle 2026", Package.Load(rest).Tree("word/footnotes.xml").Descendants(W + "t").TextOf());
        Assert.Equal(
            $"Tracked changes were rejected in block 2. Still open, neither accepted nor rejected: block 2 of the new file. Block numbers have shifted: these are the new ones. Also open: {outside}",
            (string)second["notes"]![0]!);

        // Ohne Verschiebung steht der Satz dazu nicht da.
        var (third, last) = await server.CreateAsync("create_docx", new { filename = "fertig", template = server.OpenWebUi.Put("a", "fast fertig.docx", rest), accept_changes = "2" });
        Assert.Equal($"Tracked changes were accepted in block 2. Still open, neither accepted nor rejected: {outside}", (string)third["notes"]![0]!);

        var (done, clean) = await server.CreateAsync("create_docx", new { filename = "fertig", template = server.OpenWebUi.Put("a", "kopf.docx", last), reject_changes = "all" });
        Assert.Equal("Kopf", Package.Load(clean).Tree("word/header1.xml").Descendants(W + "t").TextOf());
        Assert.Equal("Tracked changes were rejected in the whole document. None remain in the document.", (string)done["notes"]![0]!);
    }

    [Fact]
    public async Task A_long_list_of_blocks_is_cut_short()
    {
        // 70 Absätze, jeder zweite mit einem eingefügten Wort: 35 einzelne Blöcke, mehr als eine Meldung aufzählen soll.
        const string eva = "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"";
        var body = string.Concat(Enumerable.Range(1, 70).Select(number => number % 2 == 1
            ? $"""<w:p><w:r><w:t xml:space="preserve">Absatz {number} </w:t></w:r><w:ins w:id="{number}" {eva}><w:r><w:t>neu</w:t></w:r></w:ins></w:p>"""
            : $"<w:p><w:r><w:t>Absatz {number}</w:t></w:r></w:p>"));
        var (_, answer) = await ReviewAsync("""{"accept_changes": "1"}""", body);
        var shown = string.Join(", ", Enumerable.Range(1, 30).Select(index => 2 * index + 1));
        Assert.Equal($"Tracked changes were accepted in block 1. Still open, neither accepted nor rejected: block {shown} of the new file and 4 more blocks after these.", (string)answer["notes"]![0]!);

        var first = string.Join(", ", Enumerable.Range(0, 30).Select(index => 2 * index + 1));
        await server.RefuseAsync(
            "create_docx",
            new { filename = "x", template = server.OpenWebUi.Put("a", "entwurf.docx", ServerFixture.Word(body)), accept_changes = "2" },
            $"block 2 has no tracked changes. Tracked changes are in block {first} and 5 more blocks after these.");
    }

    [Fact]
    public async Task New_changes_of_the_same_call_stay_tracked()
    {
        var (body, answer) = await ReviewAsync("""
            {"accept_changes": "all", "track_changes": true, "insert": [{"after_block": 10, "content": "Nachtrag"}], "replace": {"Schluss": "Ende"}}
            """);
        var marks = Marks(body).Where(node => node.Name.LocalName != "delText").ToList();
        Assert.NotEmpty(marks);
        Assert.All(marks, mark => Assert.Equal("KI-Assistent", mark.Get(W + "author")));
        Assert.Equal([.. Accepted[..^1], "Ende", "Nachtrag"], Texts(body));

        // "None remain" meint, was vorher im Dokument stand. Vom Neuen berichtet der zweite Hinweis.
        var notes = answer["notes"]!.AsArray().Select(note => (string)note!).ToList();
        Assert.Contains("Tracked changes were accepted in the whole document. None remain in the document.", notes);
        Assert.Contains(notes, note => note.StartsWith("The changes are tracked under the name 'KI-Assistent'", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Comments_and_notes_on_text_that_disappears_go_with_it()
    {
        const string body = """
            <w:p><w:r><w:t xml:space="preserve">Bleibt. </w:t></w:r><w:ins w:id="1" w:author="Eva" w:date="2026-01-02T10:00:00Z"><w:commentRangeStart w:id="0"/><w:r><w:t>Neu</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:ins></w:p>
            """;
        var original = ServerFixture.Word(body, package =>
        {
            package.Add(
                "word/comments.xml",
                Xml.Parse($"""<w:comments xmlns:w="{Ns.W}"><w:comment w:id="0" w:author="Eva"><w:p><w:r><w:t>Stimmt das?</w:t></w:r></w:p></w:comment></w:comments>"""),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
            package.Relate("word/document.xml", "comments", "word/comments.xml");
            package.Add(
                "word/footnotes.xml",
                Xml.Parse($"""<w:footnotes xmlns:w="{Ns.W}"><w:footnote w:id="2"><w:p><w:r><w:t>Quelle</w:t></w:r></w:p></w:footnote></w:footnotes>"""),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
            package.Relate("word/document.xml", "footnotes", "word/footnotes.xml");
        });
        var file = server.OpenWebUi.Put("a", "entwurf.docx", original);

        var (answer, rejected) = await server.CreateAsync("create_docx", new { filename = "fertig", template = file, reject_changes = "all" });
        Assert.Equal(["Bleibt. "], Texts(Body(rejected)));
        Assert.DoesNotContain(Body(rejected).Descendants(), node => node.Name.LocalName.StartsWith("comment", StringComparison.Ordinal));
        var package = Package.Load(rejected);
        Assert.Empty(package.Tree("word/comments.xml").Elements());
        Assert.Empty(package.Tree("word/footnotes.xml").Elements(W + "footnote"));
        Assert.Contains("Comments on deleted text are gone too", (string)answer["warnings"]![0]!, StringComparison.Ordinal);

        var (_, accepted) = await server.CreateAsync("create_docx", new { filename = "fertig", template = file, accept_changes = "all" });
        Assert.Equal(["Bleibt. Neu"], Texts(Body(accepted)));
        Assert.Single(Package.Load(accepted).Tree("word/comments.xml").Elements());
        Assert.Single(Package.Load(accepted).Tree("word/footnotes.xml").Elements(W + "footnote"));
    }

    [Fact]
    public async Task A_rejected_picture_leaves_the_file()
    {
        // Ein Dokument mit Bild, das Bild als Einfügung einer anderen Person markiert.
        var image = server.OpenWebUi.Put("a", "plan.png", ServerFixture.Picture(200, 100));
        var (_, plain) = await server.CreateAsync("create_docx", new { filename = "bild", content = $"Davor\n\n![Plan]({image})\n\nDanach" });
        var package = Package.Load(plain);
        var run = package.Tree("word/document.xml").Descendants(Ns.W + "drawing").Single().Ancestors(W + "r").First();
        run.ReplaceWith(new XElement(W + "ins", new XAttribute(W + "id", "900"), new XAttribute(W + "author", "Eva"), new XAttribute(W + "date", "2026-01-02T10:00:00Z"), run));
        var file = server.OpenWebUi.Put("a", "entwurf.docx", package.Save());
        static List<string> Media(byte[] data) => [.. Package.Load(data).Names.Where(name => name.StartsWith("word/media/", StringComparison.Ordinal))];
        Assert.Single(Media(plain));

        var (_, accepted) = await server.CreateAsync("create_docx", new { filename = "fertig", template = file, accept_changes = "all" });
        Assert.Single(Body(accepted).Descendants(W + "drawing"));
        Assert.Single(Media(accepted));

        var (_, rejected) = await server.CreateAsync("create_docx", new { filename = "fertig", template = file, reject_changes = "all" });
        Assert.Empty(Body(rejected).Descendants(W + "drawing"));
        Assert.Empty(Media(rejected));
        Assert.Empty(Marks(Body(rejected)));
    }

    [Fact]
    public async Task Changes_in_a_footnote_belong_to_the_block_that_refers_to_it()
    {
        const string eva = "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"";
        var original = ServerFixture.Word(
            """<w:p><w:r><w:t>Ohne Änderung</w:t></w:r></w:p><w:p><w:r><w:t>Satz</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>""",
            package =>
            {
                package.Add(
                    "word/footnotes.xml",
                    Xml.Parse($"""
                        <w:footnotes xmlns:w="{Ns.W}"><w:footnote w:id="2"><w:p><w:r><w:t xml:space="preserve">Quelle </w:t></w:r><w:del w:id="1" {eva}><w:r><w:delText>2025</w:delText></w:r></w:del><w:ins w:id="2" {eva}><w:r><w:t>2026</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>
                        """),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
                package.Relate("word/document.xml", "footnotes", "word/footnotes.xml");
            });
        var file = server.OpenWebUi.Put("a", "entwurf.docx", original);
        foreach (var (argument, text) in new[] { ("accept_changes", "Quelle 2026"), ("reject_changes", "Quelle 2025") })
        {
            var (answer, data) = await server.CreateAsync("create_docx", new JsonObject { ["filename"] = "fertig", ["template"] = file, [argument] = "2" });
            var note = Package.Load(data).Tree("word/footnotes.xml").Elements(W + "footnote").Single();
            Assert.Equal(text, note.Descendants(W + "t").TextOf());
            Assert.Empty(Marks(note));
            Assert.EndsWith("in block 2. None remain in the document.", (string)answer["notes"]![0]!, StringComparison.Ordinal);
        }

        await server.RefuseAsync("create_docx", new { filename = "x", template = file, accept_changes = "1" }, "block 1 has no tracked changes. Tracked changes are in block 2.");
    }

    [Fact]
    public async Task Changes_in_headers_are_settled_with_all()
    {
        const string eva = "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"";
        var original = ServerFixture.Word("<w:p><w:r><w:t>Text</w:t></w:r></w:p>", package =>
        {
            package.Add(
                "word/header1.xml",
                Xml.Parse($"""
                    <w:hdr xmlns:w="{Ns.W}" xmlns:r="{Ns.R}"><w:p><w:r><w:t>Kopf</w:t></w:r><w:ins w:id="1" {eva}><w:hyperlink r:id="rId3"><w:r><w:t xml:space="preserve"> mit Link</w:t></w:r></w:hyperlink></w:ins></w:p></w:hdr>
                    """),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
            // Die dritte Beziehung der Kopfzeile heißt wie die des Textkörpers zu seinen Formatvorlagen.
            string[] ids = [.. new[] { "a", "b", "c" }.Select(page => package.RelateExternal("word/header1.xml", "hyperlink", $"https://example.com/{page}"))];
            Assert.Equal("styles", package.Relation("word/document.xml", ids[2])?.Kind);
            Assert.Equal("rId3", ids[2]);
            var section = package.Tree("word/document.xml").Element(W + "body")!.Element(W + "sectPr")!;
            section.AddFirst(new XElement(W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(Ns.R + "id", package.Relate("word/document.xml", "header", "word/header1.xml"))));
        });
        var file = server.OpenWebUi.Put("a", "entwurf.docx", original);
        var before = Package.Load(original).Relations("word/document.xml").Select(relation => relation.Kind).Order().ToList();
        foreach (var (argument, text) in new[] { ("accept_changes", "Kopf mit Link"), ("reject_changes", "Kopf") })
        {
            var (_, data) = await server.CreateAsync("create_docx", new JsonObject { ["filename"] = "fertig", ["template"] = file, [argument] = "all" });
            var package = Package.Load(data);
            Assert.Equal(text, package.Tree("word/header1.xml").Descendants(W + "t").TextOf());
            Assert.Empty(Marks(package.Tree("word/header1.xml")));

            // Der Textkörper behält alle seine Teile, auch wenn in der Kopfzeile ein Link mit derselben Kennung wegfällt.
            Assert.Equal(before, package.Relations("word/document.xml").Select(relation => relation.Kind).Order());
            Assert.True(package.Contains("word/styles.xml"));

            // Der abgelehnte Link hinterlässt in der Kopfzeile keine Adresse.
            Assert.Equal(argument == "accept_changes", package.Relations("word/header1.xml").Any(relation => relation.Target.EndsWith("/c", StringComparison.Ordinal)));
        }

        // Ein Block des Textkörpers erreicht die Kopfzeile nicht.
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, accept_changes = "1" }, "block 1 has no tracked changes. The document has none in its text.");
    }

    [Fact]
    public async Task Inserted_and_deleted_columns_are_resolved()
    {
        // So markiert Word eine neue erste Spalte und eine gelöschte letzte: an jeder Zelle und am Raster der Tabelle.
        static string Cell(string text, string mark = "") => $"""<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{mark}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>""";
        const string eva = "w:author=\"Eva\" w:date=\"2026-01-02T10:00:00Z\"";
        var body = $"""
            <w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:tblGridChange w:id="1"><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid>
              <w:tr>{Cell("Neu", $"<w:cellIns w:id=\"2\" {eva}/>")}{Cell("A")}{Cell("Alt", $"<w:cellDel w:id=\"3\" {eva}/>")}</w:tr>
              <w:tr>{Cell("N2", $"<w:cellIns w:id=\"4\" {eva}/>")}{Cell("B")}{Cell("A2", $"<w:cellDel w:id=\"5\" {eva}/>")}</w:tr>
            </w:tbl>
            <w:p/>
            """;
        var (accepted, _) = await ReviewAsync("""{"accept_changes": "1"}""", body);
        Assert.Equal(["NeuA", "N2B"], accepted.Element(W + "tbl")!.Elements(W + "tr").Select(row => row.Descendants(W + "t").TextOf()));
        Assert.Equal(3, accepted.Descendants(W + "gridCol").Count());

        var (rejected, _) = await ReviewAsync("""{"reject_changes": "1"}""", body);
        Assert.Equal(["AAlt", "BA2"], rejected.Element(W + "tbl")!.Elements(W + "tr").Select(row => row.Descendants(W + "t").TextOf()));
        Assert.Equal(["3000", "3000"], rejected.Descendants(W + "gridCol").Select(column => column.Get(W + "w")));
        Assert.Empty(Marks(rejected));
    }

    [Fact]
    public async Task Unclear_requests_are_refused_with_a_hint()
    {
        var file = server.OpenWebUi.Put("a", "entwurf.docx", ServerFixture.Word(Reviewed));
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, accept_changes = "all", reject_changes = "all" }, "cannot both be 'all'");
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, accept_changes = "1-2", reject_changes = "2" }, "Block 2 is in accept_changes and in reject_changes");
        await server.RefuseAsync("create_docx", new { filename = "x", template = file, accept_changes = "3,10" }, "block 3, 10 has no tracked changes. Tracked changes are in block 1-2, 4-9.");
        await server.RefuseAsync("create_docx", new { filename = "x", accept_changes = "all" }, "need a `template`");

        // Ohne Überarbeitungen im Dokument gibt es nichts zu tun, aber auch keinen Grund für einen Fehler.
        var clean = server.OpenWebUi.Put("a", "sauber.docx", ServerFixture.Word("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"));
        var (answer, _) = await server.CreateAsync("create_docx", new { filename = "x", template = clean, accept_changes = "all" });
        Assert.Contains("no tracked changes", (string)answer["notes"]![0]!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Rewriting_a_block_with_its_visible_text_points_to_accepting()
    {
        // Das probieren Modelle zuerst: den Text so zurückgeben, wie er nach dem Annehmen aussähe.
        var (body, answer) = await ReviewAsync("""{"replace_blocks": [{"blocks": "1", "content": "Die Wartung findet wöchentlich statt."}]}""");
        Assert.Contains(body.Descendants(W + "delText"), text => text.Value == "monatlich");
        var warning = Assert.Single(answer["warnings"]!.AsArray())!.GetValue<string>();
        Assert.Contains("replace_blocks[0]: the content says the same as the block does now", warning, StringComparison.Ordinal);
        Assert.Contains("accept_changes or reject_changes", warning, StringComparison.Ordinal);
    }
}

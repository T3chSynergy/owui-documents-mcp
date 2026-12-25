using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Fußnoten anlegen und den Text vorhandener Fuß- und Endnoten ändern.</summary>
public sealed class WordNoteTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace W = Ns.W;

    private const string Contract = """
        <w:p><w:r><w:t>Die Frist beträgt</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> zehn Tage.</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>
        <w:p><w:r><w:t xml:space="preserve">Der </w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>Preis</w:t></w:r><w:r><w:t xml:space="preserve"> gilt bis Jahresende.</w:t></w:r></w:p>
        <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
        """;

    private const string Footnote = """<w:footnote w:id="2"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Laut </w:t></w:r><w:r><w:rPr><w:i/><w:color w:val="1F3864"/></w:rPr><w:t>Vertrag</w:t></w:r><w:r><w:t xml:space="preserve"> vom 3. Mai.</w:t></w:r></w:p></w:footnote>""";

    private const string Endnote = """<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Siehe Anlage 2.</w:t></w:r></w:p></w:endnote>""";

    /// <summary>Ein Dokument mit Fuß- und Endnoten, wie Word sie ablegt: mit den Trennlinien als ersten Einträgen.</summary>
    private static byte[] WithNotes(string body, string footnotes, string endnotes = "") => ServerFixture.Word(body, package =>
    {
        foreach (var (kind, content) in new[] { ("footnotes", footnotes), ("endnotes", endnotes) }.Where(entry => entry.Item2.Length > 0))
        {
            var one = kind[..^1];
            var lines = $"<w:{one} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{one}>"
                + $"<w:{one} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{one}>";
            package.Add($"word/{kind}.xml", Xml.Parse($"<w:{kind} xmlns:w=\"{Ns.W}\" xmlns:r=\"{Ns.R}\">{lines}{content}</w:{kind}>"), $"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml");
            package.Relate("word/document.xml", kind, $"word/{kind}.xml");
        }
    });

    private static byte[] Sample() => WithNotes(Contract, Footnote, Endnote);

    private static XElement Body(byte[] data) => Package.Load(data).Tree("word/document.xml").Element(W + "body")!;

    /// <summary>Die Noten einer Datei ohne die Trennlinien.</summary>
    private static List<XElement> Notes(byte[] data, string kind = "footnote")
    {
        var package = Package.Load(data);
        return package.Contains($"word/{kind}s.xml") ? [.. package.Tree($"word/{kind}s.xml").Elements(W + kind).Where(note => note.Get(W + "type") is null)] : [];
    }

    private static string Text(XElement node) => node.Descendants(W + "t").TextOf();

    private static string Raw(IEnumerable<XElement> nodes) => string.Concat(nodes.Select(node => node.ToString(SaveOptions.DisableFormatting)));

    [Fact]
    public async Task New_document_gets_footnotes()
    {
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "bericht",
            content = """
                # Bericht

                Der Umsatz stieg um 4 %.[^1] Die Kosten blieben gleich.[^quelle] In Code bleibt `[^1]` stehen.

                | Jahr | Wert |
                |---|---|
                | 2025 | 10[^1] |

                [^1]: Laut **Jahresabschluss** 2025, siehe [Bericht](https://example.com/bericht).
                [^quelle]: Eigene Berechnung,
                    über zwei Zeilen.
                """,
        });
        Assert.Null(answer["warnings"]);
        var package = Package.Load(data);
        var body = Body(data);

        // Jeder Verweis bekommt seine eigene Fußnote, denn Word kennt keine zwei Verweise auf dieselbe.
        var references = body.Descendants(W + "footnoteReference").ToList();
        Assert.Equal(["1", "2", "3"], references.Select(node => node.Get(W + "id")));
        Assert.All(references, node => Assert.Equal("FootnoteReference", node.Parent!.Element(W + "rPr")!.Element(W + "rStyle")!.Get(W + "val")));
        Assert.Contains("In Code bleibt [^1] stehen.", body.Value, StringComparison.Ordinal);
        var notes = Notes(data);
        Assert.Equal([" Laut Jahresabschluss 2025, siehe Bericht.", " Eigene Berechnung, über zwei Zeilen.", " Laut Jahresabschluss 2025, siehe Bericht."], notes.Select(Text));
        Assert.All(notes, note => Assert.Single(note.Descendants(W + "footnoteRef")));
        Assert.Equal("Jahresabschluss", notes[0].Descendants(W + "b").Single().Ancestors(W + "r").First().Value);
        var link = notes[0].Descendants(W + "hyperlink").Single().Get(Ns.R + "id");
        Assert.Equal("https://example.com/bericht", package.Relation("word/footnotes.xml", link)!.Target);

        // Was Word selbst anlegt, wenn die erste Fußnote entsteht: Trennlinien, ihr Eintrag in den Einstellungen und zwei Formatvorlagen.
        Assert.Equal(["separator", "continuationSeparator"], package.Tree("word/footnotes.xml").Elements().Take(2).Select(note => note.Get(W + "type")));
        Assert.Equal(["-1", "0"], package.Tree("word/settings.xml").Element(W + "footnotePr")!.Elements(W + "footnote").Select(note => note.Get(W + "id")));
        var styles = package.Tree("word/styles.xml").Elements(W + "style").ToDictionary(style => style.Get(W + "styleId")!, style => style.Element(W + "name")!.Get(W + "val"));
        Assert.Equal("footnote text", styles["FootnoteText"]);
        Assert.Equal("footnote reference", styles["FootnoteReference"]);

        // Das Modell liest sie so, wie es sie geschrieben hat.
        var file = server.OpenWebUi.Put("a", "bericht.docx", data);
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.Contains("[2] (Normal) Der Umsatz stieg um 4 %.[^1] Die Kosten blieben gleich.[^2] In Code", text, StringComparison.Ordinal);
        Assert.Contains("\n    [^1]: Laut **Jahresabschluss** 2025, siehe [Bericht](https://example.com/bericht).\n    [^2]: Eigene Berechnung, über zwei Zeilen.\n", text, StringComparison.Ordinal);
        Assert.Contains("| 2025 | 10[^3] |\n    [^3]: Laut **Jahresabschluss**", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Existing_text_gets_footnotes()
    {
        var edit = await WordEditTests.EditAsync(server, Sample(), """
            {"replace_blocks": [{"blocks": "2", "content": "Der **Preis**[^1] gilt bis Jahresende.\n\n[^1]: Ohne Umsatzsteuer."}],
             "insert": [{"after_block": 2, "content": "Neuer Absatz.[^a]\n\n[^a]: Noch eine *Anmerkung*."}]}
            """);
        Assert.Null(edit.Answer["warnings"]);
        var body = Body(edit.Direct);
        Assert.Equal(["2", "3", "4"], body.Descendants(W + "footnoteReference").Select(node => node.Get(W + "id")));
        Assert.Equal([" Laut Vertrag vom 3. Mai.", " Ohne Umsatzsteuer.", " Noch eine Anmerkung."], Notes(edit.Direct).Select(Text));

        // Der Absatz bleibt, wie er war. Die Nummer steht hinter dem Wort und übernimmt dessen Farbe nicht.
        var changed = body.Elements(W + "p").ElementAt(1);
        Assert.Equal("Der Preis gilt bis Jahresende.", changed.Value);
        Assert.Equal("C00000", changed.Descendants(W + "color").Single().Get(W + "val"));
        var number = changed.Descendants(W + "footnoteReference").Single().Parent!;
        Assert.Equal("Preis", (number.PreviousNode as XElement)!.Value);
        Assert.Equal("""<w:rStyle w:val="FootnoteReference" />""", Raw(number.Element(W + "rPr")!.Elements()).Replace($" xmlns:w=\"{Ns.W}\"", "", StringComparison.Ordinal));

        // Als Überarbeitung sind Verweis und Fußnote eingefügt. Wer ablehnt, hat keine der beiden mehr.
        Assert.All(Body(edit.Tracked).Descendants(W + "footnoteReference").Skip(1), node => Assert.Contains(node.Ancestors(), outer => outer.Name == W + "ins"));
        Assert.All(Notes(edit.Tracked).Skip(1), note => Assert.All(note.Descendants(W + "r"), run => Assert.Equal(W + "ins", run.Parent!.Name)));
        Assert.Equal(Raw(Notes(Sample())), Raw(Notes(edit.Rejected)));
        Assert.Equal(Raw(Notes(edit.Direct)), Raw(Notes(edit.Accepted)));

        // Das Modell liest die neue Fußnote als eingefügt, ohne den Abstand hinter ihrer Nummer.
        var text = await server.ReadAsync("read_docx", new { file = server.OpenWebUi.Put("a", "markiert.docx", edit.Tracked) });
        Assert.Contains("Der **Preis**[+[^2]+] gilt bis Jahresende.\n    [^2]: [+Ohne Umsatzsteuer.+]\n", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Existing_notes_get_new_text()
    {
        var edit = await WordEditTests.EditAsync(server, Sample(), """
            {"change_footnotes": {"1": "Laut *Vertrag* vom 5. Mai, Abschnitt 2.", "[^e1]": "Siehe Anlage 3."}}
            """);
        Assert.Null(edit.Answer["warnings"]);
        var note = Assert.Single(Notes(edit.Direct));
        Assert.Equal(" Laut Vertrag vom 5. Mai, Abschnitt 2.", Text(note));

        // Wörter, die bleiben, behalten ihr Format, und die Nummer steht weiter vorn.
        Assert.Equal("1F3864", note.Descendants(W + "t").Single(text => text.Value == "Vertrag").Parent!.Element(W + "rPr")!.Element(W + "color")!.Get(W + "val"));
        Assert.Equal(W + "footnoteRef", note.Descendants(W + "r").First().Elements().Last().Name);
        Assert.Equal(" Siehe Anlage 3.", Text(Assert.Single(Notes(edit.Direct, "endnote"))));

        // Als Überarbeitung ist nur markiert, was sich ändert.
        var tracked = Assert.Single(Notes(edit.Tracked));
        Assert.Equal(["5", ", Abschnitt 2"], tracked.Elements(W + "p").Elements(W + "ins").Select(Text));
        Assert.Equal("3", tracked.Descendants(W + "delText").Single().Value);
        foreach (var kind in new[] { "footnote", "endnote" })
        {
            Assert.Equal(Notes(Sample(), kind).Select(Text), Notes(edit.Rejected, kind).Select(Text));
            Assert.Equal(Notes(edit.Direct, kind).Select(Text), Notes(edit.Accepted, kind).Select(Text));
            Assert.DoesNotContain(Notes(edit.Accepted, kind).Concat(Notes(edit.Rejected, kind)).Descendants(), node => node.Name.LocalName is "ins" or "del");
        }
    }

    [Fact]
    public async Task Notes_take_links_and_images()
    {
        var image = server.OpenWebUi.Put("a", "skizze.png", ServerFixture.Picture(100, 50));
        var edit = await WordEditTests.EditAsync(server, Sample(), """
            {"change_footnotes": {"1": "Laut *Vertrag* vom 3. Mai, siehe ![Skizze](BILD) und [Seite 4](https://example.com/s)."}}
            """.Replace("BILD", image, StringComparison.Ordinal));
        Assert.Null(edit.Answer["warnings"]);

        // Bild und Link gehören zum Teil mit den Fußnoten, nicht zum Textkörper.
        var package = Package.Load(edit.Direct);
        var note = Assert.Single(Notes(edit.Direct));
        Assert.Equal("https://example.com/s", package.Relation("word/footnotes.xml", note.Descendants(W + "hyperlink").Single().Get(Ns.R + "id"))!.Target);
        Assert.True(package.Contains(package.Relation("word/footnotes.xml", note.Descendants(Ns.A + "blip").Single().Get(Ns.R + "embed"))!.Target));
        Assert.DoesNotContain(package.Relations("word/document.xml"), relation => relation.Kind is "image" or "hyperlink");

        // Das Modell liest die Note mit beidem, und derselbe Text ändert nichts.
        var file = server.OpenWebUi.Put("a", "neu.docx", edit.Direct);
        var line = Regex.Match(await server.ReadAsync("read_docx", new { file }), @"^    \[\^1\]: (.*)$", RegexOptions.Multiline).Groups[1].Value;
        Assert.Matches(@"^Laut \*Vertrag\* vom 3\. Mai, siehe \[image: Skizze, [^\]]*\] und \[Seite 4\]\(https://example\.com/s\)\.$", line);
        var (answer, same) = await server.CreateAsync("create_docx", new { filename = "x", template = file, change_footnotes = new Dictionary<string, string> { ["1"] = line } });
        Assert.Contains("note 1 already has this text", answer["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        Assert.Equal(Raw(Notes(edit.Direct)), Raw(Notes(same)));
    }

    [Fact]
    public async Task Notes_change_with_their_block()
    {
        // Unter dem Block steht der Text der Noten. Ändert das Modell eine dieser Zeilen, ändert sich die Note.
        var edit = await WordEditTests.EditAsync(server, Sample(), """
            {"replace_blocks": [{"blocks": "1", "content": "[1] (Normal) Die Frist beträgt[^1] zehn Tage.[^e1]\n    [^1]: Laut *Vertrag* vom 3. Mai und **Nachtrag**.\n    [^e1]: Siehe Anlage 2."}]}
            """);
        Assert.Null(edit.Answer["warnings"]);
        Assert.Equal(Raw(Body(Sample()).Elements(W + "p")), Raw(Body(edit.Direct).Elements(W + "p")));
        var note = Assert.Single(Notes(edit.Direct));
        Assert.Equal(" Laut Vertrag vom 3. Mai und Nachtrag.", Text(note));
        Assert.Equal("Nachtrag", note.Descendants(W + "b").Single().Ancestors(W + "r").First().Value);
        Assert.Equal(Raw(Notes(Sample(), "endnote")), Raw(Notes(edit.Direct, "endnote")));
        Assert.Equal(Notes(Sample()).Select(Text), Notes(edit.Rejected).Select(Text));
        Assert.Equal(Notes(edit.Direct).Select(Text), Notes(edit.Accepted).Select(Text));
        Assert.DoesNotContain(Notes(edit.Accepted).Concat(Notes(edit.Rejected)).Descendants(), node => node.Name.LocalName is "ins" or "del");
    }

    [Fact]
    public async Task Own_text_with_notes_changes_nothing()
    {
        // Ein Diagramm aus einer Präsentation des Servers, hier in einem Absatz mit Fußnote.
        var (_, deck) = await server.CreateAsync("create_pptx", new { filename = "zahlen", slides = new[] { new { title = "Umsatz", chart = new { type = "column", title = "Umsatz", categories = new[] { "Q1", "Q2" }, series = new Dictionary<string, double[]> { ["2025"] = [1, 2] } } } } });
        var chart = Package.Load(deck).Tree("ppt/charts/chart1.xml");
        chart.Descendants(Ns.C + "externalData").Remove();
        var original = WithNotes(
            Contract + """
                <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Zelle</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p><w:r><w:t>Schluss</w:t></w:r></w:p>
                """,
            Footnote + """<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Erste Zeile [^9]: mit Zeichen</w:t></w:r></w:p><w:p><w:r><w:t>Zweite Zeile</w:t></w:r></w:p></w:footnote>"""
                + """<w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Vorläufige Zahlen</w:t></w:r></w:p></w:footnote>""",
            Endnote);
        var package = Package.Load(original);
        package.Add("word/charts/chart1.xml", chart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        var id = package.Relate("word/document.xml", "chart", "word/charts/chart1.xml");
        package.Tree("word/document.xml").Element(W + "body")!.Elements(W + "p").Last().AddAfterSelf(XElement.Parse($"""
            <w:p xmlns:w="{Ns.W}" xmlns:wp="{Ns.Wp}" xmlns:a="{Ns.A}" xmlns:c="{Ns.C}" xmlns:r="{Ns.R}"><w:r><w:t>Zahlen</w:t></w:r><w:r><w:footnoteReference w:id="4"/></w:r><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="3600000" cy="1800000"/><wp:docPr id="5" name="Umsatz"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
            """));
        original = package.Save();
        var file = server.OpenWebUi.Put("a", "vertrag.docx", original);
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.Contains("[1] (Normal) Die Frist beträgt[^1] zehn Tage.[^e1]\n    [^1]: Laut *Vertrag* vom 3. Mai.\n    [^e1]: Siehe Anlage 2.\n[2]", text, StringComparison.Ordinal);
        Assert.Contains("| Zelle[^2] |\n    [^2]: Erste Zeile [^9]: mit Zeichen<br>Zweite Zeile\n[5]", text, StringComparison.Ordinal);
        Assert.Contains("[6] (Normal) Zahlen[^3][chart: Umsatz, 10.0 × 5.0 cm]\n    [^3]: Vorläufige Zahlen\n    ⟦data of the column chart 'Umsatz'\n      categories: Q1, Q2\n      2025: 1, 2⟧", text, StringComparison.Ordinal);
        var blocks = Regex.Matches(text, @"^\[(\d+)\] \([^)]*\)[ \n](.*?)(?=\n\[\d+\] |\z)", RegexOptions.Singleline | RegexOptions.Multiline);
        Assert.Equal(6, blocks.Count);
        foreach (var block in blocks.Cast<Match>())
        {
            var call = JsonSerializer.Serialize(new { replace_blocks = new[] { new { blocks = block.Groups[1].Value, content = block.Groups[2].Value } } });
            var edit = await WordEditTests.EditAsync(server, original, call);
            Assert.Contains("nothing was changed", edit.Answer["warnings"]!.ToJsonString(), StringComparison.Ordinal);
            foreach (var data in new[] { edit.Direct, edit.Tracked })
            {
                Assert.Equal(Review.Show(Body(original)), Review.Show(Body(data)));
                Assert.Equal(Raw(Notes(original)), Raw(Notes(data)));
                Assert.Equal(Raw(Notes(original, "endnote")), Raw(Notes(data, "endnote")));
            }
        }
    }

    [Fact]
    public async Task Notes_with_several_paragraphs_keep_their_number()
    {
        var original = WithNotes(
            """<w:p><w:r><w:t>Satz</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>""",
            """<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t>Erstens gilt der Vertrag.</w:t></w:r></w:p><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Zweitens gilt das Gesetz.</w:t></w:r></w:p></w:footnote>""");

        // Fällt die erste Zeile weg, zieht die Nummer in den Absatz, der bleibt.
        var edit = await WordEditTests.EditAsync(server, original, """{"change_footnotes": {"1": "*Zweitens gilt das Gesetz.*<br>Drittens gilt die Satzung."}}""");
        var note = Assert.Single(Notes(edit.Direct));
        Assert.Equal(["Zweitens gilt das Gesetz.", "Drittens gilt die Satzung."], note.Elements(W + "p").Select(paragraph => Text(paragraph).Trim()));
        Assert.Equal(W + "footnoteRef", note.Elements(W + "p").First().Elements(W + "r").First().Elements().Last().Name);
        Assert.Single(note.Descendants(W + "footnoteRef"));
        foreach (var data in new[] { edit.Tracked, edit.Rejected, edit.Accepted })
        {
            var number = Assert.Single(Assert.Single(Notes(data)).Descendants(W + "footnoteRef"));
            Assert.Equal(W + "p", number.Parent!.Parent!.Name);
        }

        Assert.Equal(Notes(original).Select(Text), Notes(edit.Rejected).Select(Text));
        Assert.Equal(Notes(edit.Direct).Select(Text), Notes(edit.Accepted).Select(Text));
    }

    [Fact]
    public async Task Footnotes_stand_wherever_text_stands()
    {
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            content = """
                # Titel[^t]

                [[TOC]]

                ## Kapitel[^k]

                - Punkt eins[^1]
                - Punkt zwei

                > Zitat[^1]

                **Fett[^2]** und [Link[^2]](https://example.com/a) und https://example.com/b[^2] Ende.

                Absatz eins.[^3]
                [^3]: Drei
                Absatz zwei.

                [^t]: Zum Titel
                [^k]: Zum Kapitel
                [^1]: Eins
                [^2]: Zwei
                """,
        });
        Assert.Null(answer["warnings"]);
        var package = Package.Load(data);
        var paragraphs = Body(data).Elements(W + "p").ToList();
        Assert.Equal(
            ["Titel", "Kapitel", "Kapitel", "Punkt eins", "Punkt zwei", "Zitat", "Fett und Link und https://example.com/b Ende.", "Absatz eins.", "Absatz zwei."],
            paragraphs.Select(Text));

        // Die Überschrift hat ihre Fußnote, ihr Eintrag im Inhaltsverzeichnis nicht. Dasselbe Zeichen an drei Stellen ergibt drei Fußnoten.
        Assert.Equal([1, 0, 1, 1, 0, 1, 3, 1, 0], paragraphs.Select(paragraph => paragraph.Descendants(W + "footnoteReference").Count()));
        Assert.Equal([" Zum Titel", " Zum Kapitel", " Eins", " Eins", " Zwei", " Zwei", " Zwei", " Drei"], Notes(data).Select(Text));

        // Die Nummer steht hinter einem Link, nicht darin, und sie ist nicht fett.
        var references = paragraphs.Descendants(W + "footnoteReference").ToList();
        Assert.DoesNotContain(references, node => node.Ancestors(W + "hyperlink").Any() || node.Parent!.Element(W + "rPr")!.Element(W + "b") is not null);
        Assert.Equal(["https://example.com/a", "https://example.com/b"], paragraphs.Descendants(W + "hyperlink").Select(link => package.Relation("word/document.xml", link.Get(Ns.R + "id"))!.Target));

        // Von den Zeichen, mit denen sich der Server die Stellen merkt, bleibt nichts in der Datei.
        Assert.All(package.Names.Where(name => name.EndsWith(".xml", StringComparison.Ordinal)), name => Assert.DoesNotMatch(@"[\uE000-\uE7FF⸢⸣]", package.Tree(name).ToString()));
    }

    [Fact]
    public async Task Cells_get_footnotes()
    {
        var original = WithNotes(
            """
            <w:p><w:r><w:t>Vorher</w:t></w:r></w:p>
            <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Zelle</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Alt</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
            """,
            Footnote);
        var edit = await WordEditTests.EditAsync(server, original, """
            {"change_tables": [{"block": 2, "cells": {"A1": "Zelle[^1] mit **mehr**\n[^1]: In der Zelle"}, "add_rows": [["Neu[^x]\n[^x]: In der neuen Zeile"]]}]}
            """);
        Assert.Null(edit.Answer["warnings"]);

        // Die Nummer steht hinter ihrem Wort, und die Zeile mit dem Text der Fußnote ist kein Zeilenumbruch geworden.
        var cells = Body(edit.Direct).Descendants(W + "tc").ToList();
        Assert.Equal(["Zelle mit mehr", "Alt", "Neu"], cells.Select(Text));
        Assert.All(cells, cell => Assert.Single(cell.Descendants(W + "footnoteReference")));
        Assert.Equal("Zelle", (cells[0].Descendants(W + "footnoteReference").Single().Parent!.PreviousNode as XElement)!.Value);
        Assert.Empty(cells.Descendants(W + "br"));

        // Die neue Zeile entsteht nach dem Vorbild der letzten. Deren Fußnote nimmt sie nicht mit, auch nicht als Rest in der Datei.
        Assert.Equal([" Laut Vertrag vom 3. Mai.", " In der Zelle", " In der neuen Zeile"], Notes(edit.Direct).Select(Text));
        foreach (var data in new[] { edit.Direct, edit.Tracked, edit.Rejected, edit.Accepted })
        {
            Assert.Equal(Body(data).Descendants(W + "footnoteReference").Select(node => node.Get(W + "id")).Order(), Notes(data).Select(note => note.Get(W + "id")).Order());
        }

        Assert.Equal(Raw(Notes(original)), Raw(Notes(edit.Rejected)));
        Assert.Equal(Notes(edit.Direct).Select(Text), Notes(edit.Accepted).Select(Text));
    }

    [Fact]
    public async Task Headers_and_footers_get_no_footnotes()
    {
        var original = ServerFixture.Word(
            """<w:p><w:r><w:t>{{text}}</w:t></w:r></w:p><w:p><w:r><w:t>Ende</w:t></w:r></w:p>""",
            package => package.Tree(package.Related("word/document.xml", "footer").First()).Add(Xml.Parse($"<w:p xmlns:w=\"{Ns.W}\"><w:r><w:t>{{{{fuss}}}}</w:t></w:r></w:p>")));
        var template = server.OpenWebUi.Put("a", "vorlage.docx", original);
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template,
            values = new Dictionary<string, string> { ["text"] = "Zeile eins[^1]\n\nZeile zwei\n\n[^1]: Im Text", ["fuss"] = "Stand heute[^1]\n\n[^1]: Im Fuß" },
        });

        // Im Text füllt auch ein Platzhalter eine Fußnote.
        var body = Body(data);
        Assert.Equal(["Zeile eins", "Zeile zwei", "Ende"], body.Elements(W + "p").Select(Text));
        Assert.Single(body.Elements(W + "p").First().Descendants(W + "footnoteReference"));
        Assert.Equal(" Im Text", Text(Assert.Single(Notes(data))));

        // Word kennt Fußnoten nur im Text. In der Fußzeile bleibt stehen, was geschrieben wurde, und das Modell erfährt es.
        var package = Package.Load(data);
        var footer = package.Tree(package.Related("word/document.xml", "footer").First());
        Assert.Empty(footer.Descendants(W + "footnoteReference"));
        Assert.Contains("Stand heute[^1]", Text(footer), StringComparison.Ordinal);
        Assert.Contains("only possible in the body of the document", Assert.Single(answer["warnings"]!.AsArray())!.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_moved_reference_takes_the_new_text_along()
    {
        var original = WithNotes(
            """<w:p><w:r><w:t>Die Frist beträgt</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> zehn Tage.</w:t></w:r></w:p><w:p><w:r><w:t>Leer</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>""",
            """<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Laut Vertrag</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r></w:p></w:footnote>""");
        var edit = await WordEditTests.EditAsync(server, original, """
            {"replace_blocks": [{"blocks": "1", "content": "Die Frist beträgt zehn Tage.[^1]\n\n[^1]: Laut Vertrag und Gesetz"}], "change_footnotes": {"2": "Jetzt mit **Text**"}}
            """);
        Assert.Null(edit.Answer["warnings"]);
        var first = Body(edit.Direct).Elements(W + "p").First();
        Assert.Equal("Die Frist beträgt zehn Tage.", Text(first));
        Assert.Equal(W + "footnoteReference", first.Elements(W + "r").Last().Elements().Last().Name);

        // Eine leere Fußnote bekommt ihren Text hinter die Nummer, mit einem Abstand wie in Word.
        Assert.Equal([" Jetzt mit Text", " Laut Vertrag und Gesetz"], Notes(edit.Direct).Select(Text).Order());
        Assert.All(Notes(edit.Direct), note => Assert.Equal(W + "footnoteRef", note.Descendants(W + "r").First().Elements().Last().Name));
        foreach (var data in new[] { edit.Direct, edit.Tracked, edit.Rejected, edit.Accepted })
        {
            // Zu jedem Verweis gehört genau eine Fußnote und umgekehrt, auch solange die Überarbeitung offen ist.
            Assert.Equal(Body(data).Descendants(W + "footnoteReference").Select(node => node.Get(W + "id")).Order(), Notes(data).Select(note => note.Get(W + "id")).Order());
        }

        Assert.Equal([" Laut Vertrag", ""], Notes(edit.Rejected).Select(Text));
        Assert.Equal(Notes(edit.Direct).Select(Text), Notes(edit.Accepted).Select(Text));
        Assert.DoesNotContain(Notes(edit.Accepted).Concat(Notes(edit.Rejected)).Descendants(), node => node.Name.LocalName is "ins" or "del");
    }

    [Fact]
    public async Task Templates_get_the_styles_for_footnotes_once()
    {
        var (_, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template = "Geschäftsbrief",
            content = "Wir bestätigen den Termin.[^1] Die Rechnung folgt.[^2]\n\n[^1]: Vorbehaltlich der Zusage.\n[^2]: Bis Monatsende.",
        });
        Assert.Equal(["footnote reference", "footnote text"], Styles(data));
        Assert.All(Notes(data), note => Assert.Equal("FootnoteText", note.Element(W + "p")!.Element(W + "pPr")!.Element(W + "pStyle")!.Get(W + "val")));

        // Eine weitere Fußnote in derselben Datei nimmt die Formatvorlagen, die es jetzt gibt.
        var template = server.OpenWebUi.Put("a", "brief.docx", data);
        var blocks = Package.Load(data).Tree("word/document.xml").Element(W + "body")!.Elements(W + "p").Count();
        (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template, insert = new[] { new { after_block = blocks, content = "Nachtrag.[^1]\n\n[^1]: Dritte Fußnote." } } });
        Assert.Equal(["footnote reference", "footnote text"], Styles(data));
        Assert.Equal([" Vorbehaltlich der Zusage.", " Bis Monatsende.", " Dritte Fußnote."], Notes(data).Select(Text));

        static List<string> Styles(byte[] file) =>
            [.. Package.Load(file).Tree("word/styles.xml").Elements(W + "style").Select(style => style.Element(W + "name")!.Get(W + "val")!).Where(name => name.StartsWith("footnote", StringComparison.Ordinal)).Order()];
    }

    [Fact]
    public async Task Placeholders_in_notes_are_filled()
    {
        var template = server.OpenWebUi.Put("a", "vorlage.docx", WithNotes(
            Contract, Footnote.Replace("Vertrag", "{{vertrag}}", StringComparison.Ordinal), Endnote.Replace("Siehe Anlage 2.", "{{anlage}}", StringComparison.Ordinal)));
        Assert.Contains("Template placeholders: {{vertrag}}, {{anlage}}", await server.ReadAsync("inspect_document", new { file = template }), StringComparison.Ordinal);

        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template,
            values = new Dictionary<string, object> { ["vertrag"] = "Rahmenvertrag", ["anlage"] = "Erste Zeile\nZweite Zeile" },
        });
        Assert.Null(answer["values_without_placeholder"]);

        // Der Wert sieht aus wie der Platzhalter, und die Note behält ihre Nummer, auch wenn der Wert mehrere Zeilen hat.
        var note = Assert.Single(Notes(data));
        Assert.Equal(" Laut Rahmenvertrag vom 3. Mai.", Text(note));
        Assert.Contains("<w:i /><w:color w:val=\"1F3864\" /></w:rPr><w:t>Rahmenvertrag</w:t>", Raw([note]), StringComparison.Ordinal);
        var end = Assert.Single(Notes(data, "endnote"));
        Assert.Single(end.Elements(W + "p"));
        Assert.Single(end.Descendants(W + "endnoteRef"));
        Assert.Single(end.Descendants(W + "br"));
        Assert.Equal(" Erste ZeileZweite Zeile", Text(end));
    }

    [Fact]
    public async Task Words_are_replaced_in_notes_too()
    {
        var template = server.OpenWebUi.Put("a", "vertrag.docx", Sample());
        var (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", template, replace = new Dictionary<string, string> { ["Mai"] = "Juni", ["Anlage 2"] = "Anlage 7", ["fehlt"] = "x" } });
        Assert.Equal(" Laut Vertrag vom 3. Juni.", Text(Assert.Single(Notes(data))));
        Assert.Equal(" Siehe Anlage 7.", Text(Assert.Single(Notes(data, "endnote"))));
        Assert.Equal("""["fehlt"]""", answer["text_not_found"]!.ToJsonString());
    }

    /// <summary>
    /// Ein Dokument, dessen Kennungen nicht der Reihenfolge im Text folgen. So sieht eine Datei aus, in die später etwas
    /// eingefügt wurde oder die ein anderes Programm als Word geschrieben hat.
    /// </summary>
    private static byte[] Shuffled()
    {
        static string Note(int id, string text, string kind = "footnote") =>
            $"<w:{kind} w:id=\"{id}\"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t xml:space=\"preserve\"> {text}</w:t></w:r></w:p></w:{kind}>";

        return WithNotes(
            """
            <w:p><w:r><w:t>Erstens</w:t></w:r><w:r><w:footnoteReference w:id="7"/></w:r></w:p>
            <w:p><w:r><w:t>Stern</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows="1" w:id="9"/><w:t>*</w:t></w:r></w:p>
            <w:p><w:del w:id="90" w:author="Eva" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Gestrichen</w:delText></w:r><w:r><w:footnoteReference w:id="4"/></w:r></w:del><w:r><w:t>Bleibt</w:t></w:r></w:p>
            <w:p><w:r><w:t>Zweitens</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="5"/></w:r></w:p>
            <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
            """,
            Note(7, "Sieben") + Note(9, "Neun") + Note(4, "Vier") + Note(2, "Zwei"),
            Note(5, "Fünf", "endnote"));
    }

    [Fact]
    public async Task Notes_are_numbered_like_in_word()
    {
        // Die Person nennt eine Fußnote bei der Nummer, die Word anzeigt. Die zählt nach der Stelle im Text, nicht nach der Kennung.
        var file = server.OpenWebUi.Put("a", "noten.docx", Shuffled());
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.Contains("Erstens[^1]\n    [^1]: Sieben\n", text, StringComparison.Ordinal);
        Assert.Contains("Zweitens[^2][^e1]\n    [^2]: Zwei\n    [^e1]: Fünf\n", text, StringComparison.Ordinal);

        // Ein eigenes Zeichen wie der Stern zählt in Word nicht mit, und eine Fußnote in gelöschtem Text zeigt read_docx nicht.
        Assert.Contains("Stern[^c1]*\n    [^c1]: Neun\n", text, StringComparison.Ordinal);
        Assert.Contains("[-Gestrichen-]Bleibt\n[4]", text, StringComparison.Ordinal);
        var overview = await server.ReadAsync("inspect_document", new { file });
        Assert.Contains("Footnotes:\n  [^1] Sieben\n  [^c1] Neun\n  [^2] Zwei\nEndnotes:\n  [^e1] Fünf\nNotes in deleted text [-…-]: 1.", overview, StringComparison.Ordinal);
        // Endnoten zeigt Word als i, ii, iii, solange die Datei nichts anderes festlegt. Die Fußnoten zählen hier wie in Word.
        Assert.Contains("Word shows other numbers than the marks, which count from 1 through the whole text: endnotes are shown as i, ii, iii. Keep", overview, StringComparison.Ordinal);

        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template = file,
            change_footnotes = new Dictionary<string, string> { ["2"] = "Zwei, geändert", ["c1"] = "Neun, geändert", ["e1"] = "Fünf, geändert" },
        });
        Assert.Null(answer["warnings"]);
        Assert.Equal([" Sieben", " Neun, geändert", " Vier", " Zwei, geändert"], Notes(data).Select(Text));
        Assert.Equal(" Fünf, geändert", Text(Assert.Single(Notes(data, "endnote"))));
        Assert.DoesNotContain("is now", answer.ToJsonString(), StringComparison.Ordinal);
        await server.RefuseAsync(
            "create_docx", new { filename = "x", template = file, change_footnotes = new Dictionary<string, string> { ["7"] = "Neu" } }, "has no note '7'. Its notes are 1, c1, 2, e1");
    }

    [Theory]
    [InlineData("<w:numFmt w:val=\"lowerLetter\"/><w:numStart w:val=\"5\"/>", "", "", "footnotes are shown as a, b, c, start at 5; endnotes are shown as i, ii, iii.")]
    [InlineData("", "<w:numRestart w:val=\"eachPage\"/>", "<w:numFmt w:val=\"decimal\"/>", "footnotes restart on each page.")]
    [InlineData("<w:numRestart w:val=\"eachSect\"/>", "<w:numRestart w:val=\"continuous\"/>", "<w:numFmt w:val=\"decimal\"/>", null)]
    [InlineData("", "", "<w:numFmt w:val=\"upperRoman\"/>", "endnotes are shown as I, II, III.")]
    public async Task Other_numbers_in_word_are_named(string whole, string section, string endnotes, string? hint)
    {
        // Die Zeichen zählen von 1 an durch den Text. Zeigt Word etwas anderes, muss das Modell es wissen, wenn die Person eine Nummer nennt.
        var original = ServerFixture.Word(
            $"""<w:p><w:r><w:t>Erstens</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="3"/></w:r></w:p>""",
            package =>
            {
                static XElement Node(string kind, string content) => Xml.Parse($"<w:{kind}Pr xmlns:w=\"{Ns.W}\">{content}</w:{kind}Pr>");
                package.Tree("word/settings.xml").Add(Node("footnote", whole), Node("endnote", endnotes));
                package.Tree("word/document.xml").Descendants(W + "sectPr").Last().AddFirst(Node("footnote", section));
            });
        var overview = await server.ReadAsync("inspect_document", new { file = server.OpenWebUi.Put("a", "zaehlung.docx", original) });
        if (hint is null)
        {
            Assert.DoesNotContain("Word shows other numbers", overview, StringComparison.Ordinal);
        }
        else
        {
            Assert.Contains($"Word shows other numbers than the marks, which count from 1 through the whole text: {hint} Keep this in mind", overview, StringComparison.Ordinal);
        }
    }

    [Fact]
    public async Task Marks_mean_the_file_as_read()
    {
        // Ein Aufruf nimmt die erste Fußnote heraus und ändert die zweite. Deren Zeichen meint weiter die gelesene Datei.
        var file = server.OpenWebUi.Put("a", "noten.docx", Shuffled());
        var (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template = file,
            replace_blocks = new[]
            {
                new { blocks = "1", content = "Erstens" },
                new { blocks = "4", content = "Zweitens[^2][^e1]\n    [^2]: Zwei, geändert" },
            },
        });
        Assert.Equal([" Neun", " Vier", " Zwei, geändert"], Notes(data).Select(Text));
        Assert.Contains("the new text leaves out [^1]", Assert.Single(answer["warnings"]!.AsArray())!.ToString(), StringComparison.Ordinal);

        // In der neuen Datei ist sie die erste. Das sagt die Antwort, damit der nächste Aufruf nicht die falsche trifft.
        Assert.Contains("[^2] is now [^1]. Read the new file", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
        var result = server.OpenWebUi.Put("a", "neu.docx", data);
        Assert.Contains("Zweitens[^1][^e1]\n    [^1]: Zwei, geändert\n    [^e1]: Fünf\n", await server.ReadAsync("read_docx", new { file = result }), StringComparison.Ordinal);

        // Eine neue Fußnote am Anfang schiebt die anderen weiter. Das eigene Zeichen und die Endnote bleiben, wie sie sind.
        (answer, data) = await server.CreateAsync("create_docx", new
        {
            filename = "x",
            template = file,
            insert = new[] { new { after_block = 0, content = "Vorweg.[^1]\n\n[^1]: Ganz neu" } },
            change_footnotes = new Dictionary<string, string> { ["1"] = "Sieben, geändert" },
        });
        Assert.Contains("[^1] is now [^2], [^2] is now [^3]. New: [^1]. Read the new file", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
        result = server.OpenWebUi.Put("a", "neu.docx", data);
        var text = await server.ReadAsync("read_docx", new { file = result });
        Assert.Contains("Vorweg.[^1]\n    [^1]: Ganz neu\n", text, StringComparison.Ordinal);
        Assert.Contains("Erstens[^2]\n    [^2]: Sieben, geändert\n", text, StringComparison.Ordinal);
        Assert.Contains("Stern[^c1]*", text, StringComparison.Ordinal);
        Assert.Contains("Zweitens[^3][^e1]", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_note_under_another_number_is_kept()
    {
        // Das Modell hat die Nummern einer älteren Fassung im Kopf oder zählt selbst weiter. Gemeint ist trotzdem die Note, die da steht.
        var edit = await WordEditTests.EditAsync(server, Sample(), """
            {"replace_blocks": [{"blocks": "1", "content": "Die Frist beträgt[^2] vierzehn Tage.[^e1]"}]}
            """);
        Assert.Contains("Block 1: [^2] was taken as the note [^1]", Assert.Single(edit.Answer["warnings"]!.AsArray())!.ToString(), StringComparison.Ordinal);
        var first = Body(edit.Direct).Elements(W + "p").First();
        Assert.Equal("Die Frist beträgt vierzehn Tage.", Text(first));
        Assert.Equal("2", first.Descendants(W + "footnoteReference").Single().Get(W + "id"));
        Assert.Equal(Raw(Notes(Sample())), Raw(Notes(edit.Direct)));

        // Steht ein eigener Text dabei, ist es eine neue Fußnote, und die alte fällt weg. Auch das erfährt das Modell.
        edit = await WordEditTests.EditAsync(server, Sample(), """
            {"replace_blocks": [{"blocks": "1", "content": "Die Frist beträgt[^2] vierzehn Tage.[^e1]\n\n[^2]: Laut Nachtrag."}]}
            """);
        Assert.Contains("the new text leaves out [^1]", Assert.Single(edit.Answer["warnings"]!.AsArray())!.ToString(), StringComparison.Ordinal);
        Assert.Equal(" Laut Nachtrag.", Text(Assert.Single(Notes(edit.Direct))));
    }

    [Fact]
    public async Task Mistakes_with_notes_are_explained()
    {
        var template = server.OpenWebUi.Put("a", "vertrag.docx", Sample());
        await server.RefuseAsync("create_docx", new { filename = "x", template, change_footnotes = new Dictionary<string, string> { ["7"] = "Neu" } }, "the document has no note '7'. Its notes are 1, e1");
        // Manche Modelle wollen eine neue Fußnote über dieses Argument anlegen. Die Meldung sagt, wie es geht.
        await server.RefuseAsync(
            "create_docx",
            new { filename = "x", template, change_footnotes = new Dictionary<string, string> { ["neu"] = "Neu" } },
            "This argument only changes the text of existing notes. For a new footnote, write a mark such as [^new] at its place in the text and add a line '[^new]: text' to the same content or table cell.");
        await server.RefuseAsync("create_docx", new { filename = "x", template, change_footnotes = new Dictionary<string, string> { ["1"] = " " } }, "leave its [^1] out of the block");
        await server.RefuseAsync("create_docx", new { filename = "x", change_footnotes = new Dictionary<string, string> { ["2"] = "Neu" } }, "need a `template`");

        // Ein Verweis ohne Text bleibt Text, und ein Text ohne Verweis fällt weg. Beides erfährt das Modell.
        var (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", content = "Erster Satz.[^1]\n\nZweiter Satz.\n\n[^2]: Ohne Stelle im Text." });
        Assert.Equal(["Erster Satz.[^1]", "Zweiter Satz."], Body(data).Elements(W + "p").Select(paragraph => paragraph.Value));
        Assert.Empty(Notes(data));
        var warnings = answer["warnings"]!.ToJsonString();
        Assert.Contains("[^1] stays plain text, because it has no footnote text", warnings, StringComparison.Ordinal);
        Assert.Contains("The footnote text for [^2] was left out", warnings, StringComparison.Ordinal);

        // Derselbe Text wie bisher ändert nichts.
        (answer, data) = await server.CreateAsync("create_docx", new { filename = "x", template, change_footnotes = new Dictionary<string, string> { ["1"] = "[^1]: Laut *Vertrag* vom 3. Mai." } });
        Assert.Contains("note 1 already has this text", answer["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        Assert.Equal(Raw(Notes(Sample())), Raw(Notes(data)));
    }
}

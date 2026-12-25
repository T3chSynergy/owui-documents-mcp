using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Vorhandenen Text, Tabellen und Bilder ändern, ohne den Rest anzufassen.</summary>
public sealed class WordEditTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace W = Ns.W;

    private const string Handbook = """
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Betrieb</w:t></w:r></w:p>
        <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:bookmarkStart w:id="1" w:name="Stelle"/><w:r><w:t xml:space="preserve">Die Sicherung läuft </w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>jede Nacht</w:t></w:r><w:r><w:t xml:space="preserve"> um zwei, siehe Seite </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF Stelle </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>.</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
        <w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>Band wechseln</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>Protokoll 📎 lesen</w:t></w:r></w:p>
        <w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
          <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>Dienst</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>Preis</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Mail</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>10 €</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Web</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>20 €</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p><w:r><w:t>Nach der Tabelle</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Anhang</w:t></w:r></w:p>
        <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>Schluss</w:t></w:r></w:p>
        """;

    private static XElement Body(byte[] data) => Package.Load(data).Tree("word/document.xml").Element(W + "body")!;

    private static IEnumerable<string> Texts(XElement body) => body.Elements().Where(node => node.Name != W + "sectPr").Select(node => node.Descendants(W + "t").TextOf());

    /// <summary>
    /// Führt die Änderungen direkt und als Überarbeitung aus. Alles abgelehnt ergibt das Original, alles angenommen dasselbe
    /// wie die direkte Änderung.
    /// </summary>
    private async Task<(XElement Body, JsonNode Answer)> EditAsync(byte[] original, string changes)
    {
        var edit = await EditAsync(server, original, changes);
        return (Body(edit.Direct), edit.Answer);
    }

    /// <summary>Die Dateien eines Laufs: direkt geändert, als Überarbeitung, und diese vom Server abgelehnt und angenommen.</summary>
    internal sealed record Edit(JsonNode Answer, byte[] Direct, byte[] Tracked, byte[] Rejected, byte[] Accepted);

    internal static async Task<Edit> EditAsync(ServerFixture server, byte[] original, string changes)
    {
        var template = server.OpenWebUi.Put("a", "handbuch.docx", original);
        JsonNode Call(bool isTracked)
        {
            var call = JsonNode.Parse(changes)!;
            (call["filename"], call["template"], call["track_changes"]) = ("neu", template, isTracked);
            return call;
        }

        var (answer, direct) = await server.CreateAsync("create_docx", Call(false));
        var (_, tracked) = await server.CreateAsync("create_docx", Call(true));
        Assert.DoesNotContain(Body(direct).Descendants(), node => node.Name.LocalName is "ins" or "del" or "pPrChange" or "rPrChange");
        var (rejected, accepted) = (Body(tracked), Body(tracked));
        Review.Reject(rejected);
        Assert.Equal(Review.Show(Body(original)), Review.Show(rejected));
        Review.Accept(accepted);
        Assert.Equal(Review.Show(Body(direct)).Select(WithoutIds), Review.Show(accepted).Select(WithoutIds));

        // Der Server selbst kommt beim Ablehnen und Annehmen zum selben Ergebnis.
        var marked = server.OpenWebUi.Put("a", "markiert.docx", tracked);
        var files = new List<byte[]>();
        foreach (var (verdict, expected) in new[] { ("reject_changes", rejected), ("accept_changes", accepted) })
        {
            var (_, resolved) = await server.CreateAsync("create_docx", new JsonObject { ["filename"] = "fertig", ["template"] = marked, [verdict] = "all" });
            Assert.Equal(Review.Show(expected).Select(WithoutIds), Review.Show(Body(resolved)).Select(WithoutIds));
            files.Add(resolved);
        }

        return new Edit(answer, direct, tracked, files[0], files[1]);

        static string WithoutIds(string line) => Regex.Replace(line, " (id|r:embed)=\"[^\"]*\"", "");
    }

    [Fact]
    public async Task Blocks_are_replaced_moved_and_deleted()
    {
        var original = ServerFixture.Word(Handbook);
        var (body, _) = await EditAsync(original, """
            {
              "replace_blocks": [{"blocks": "2", "content": "Die Sicherung läuft **jeden Tag** um zwei, siehe Seite {PAGEREF Stelle}.\n\nEin *neuer* Absatz."}],
              "move_blocks": [{"blocks": "7", "after_block": 0}],
              "delete_blocks": "3,6",
              "insert": [{"after_block": 4, "content": "- Band ablegen"}]
            }
            """);
        Assert.Equal(["Anhang", "Betrieb", "Die Sicherung läuft jeden Tag um zwei, siehe Seite 3.", "Ein neuer Absatz.", "Protokoll 📎 lesen", "Band ablegen", "DienstPreisMail10 €Web20 €", "Schluss"], Texts(body));

        // Wer nur zwei Wörter ändert, verliert weder Farbe noch Textmarke noch Feld, und Neues sieht aus wie der alte Text.
        var changed = body.Elements(W + "p").ElementAt(2);
        Assert.Equal("C00000", changed.Descendants(W + "t").Single(text => text.Value.Contains("Tag", StringComparison.Ordinal)).Parent!.Element(W + "rPr")!.Element(W + "color")!.Get(W + "val"));
        Assert.Single(changed.Elements(W + "bookmarkStart"));
        Assert.Equal(" PAGEREF Stelle ", changed.Descendants(W + "instrText").Single().Value);
        var added = body.Elements(W + "p").ElementAt(3);
        Assert.Equal("both", added.Element(W + "pPr")!.Element(W + "jc")!.Get(W + "val"));
        Assert.Equal("neuer", Assert.Single(added.Descendants(W + "i")).Ancestors(W + "r").First().Value);
        Assert.Equal("ListBullet", body.Elements(W + "p").ElementAt(5).Element(W + "pPr")!.Element(W + "pStyle")!.Get(W + "val"));
    }

    [Fact]
    public async Task Own_text_changes_nothing()
    {
        // Das Modell gibt meist den ganzen Block zurück, auch wenn es nur wenig ändern will.
        var original = ServerFixture.Word(Handbook + """
            <w:p><w:r><w:t xml:space="preserve">2 * 3 ist </w:t></w:r><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>sechs</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> und nicht</w:t></w:r><w:r><w:t xml:space="preserve"> _sieben_ [siehe] C:\Daten</w:t><w:br/><w:t># kein Titel</w:t></w:r></w:p>
            <w:p><w:r><w:t>1. steht hier von Hand</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:hyperlink w:anchor="Stelle"><w:r><w:t>Zur Stelle</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
            """);
        var file = server.OpenWebUi.Put("a", "handbuch.docx", original);
        var text = await server.ReadAsync("read_docx", new { file });
        var blocks = Regex.Matches(text, @"^\[(\d+)\] \([^)]*\)[ \n](.*?)(?=\n\[\d+\] |\z)", RegexOptions.Singleline | RegexOptions.Multiline);
        Assert.True(blocks.Count == 12, text);
        foreach (var block in blocks.Cast<Match>())
        {
            var call = JsonSerializer.Serialize(new { replace_blocks = new[] { new { blocks = block.Groups[1].Value, content = block.Groups[2].Value.Trim() } } });
            var (body, _) = await EditAsync(original, call);
            Assert.Equal(Review.Show(Body(original)), Review.Show(body));
        }
    }

    [Fact]
    public async Task Tables_change_row_by_row()
    {
        var original = ServerFixture.Word(Handbook);
        var (body, _) = await EditAsync(original, """
            {"change_tables": [{"block": 5, "cells": {"B2": "12 €"}, "add_rows": [["Datei", "30 €"], ["Druck", 4.5]], "after_row": 2, "delete_rows": "3"}]}
            """);
        var rows = body.Descendants(W + "tr").ToList();
        Assert.Equal(["DienstPreis", "Mail12 €", "Datei30 €", "Druck4.5"], rows.Select(row => row.Value));
        Assert.All(rows.Skip(1), row => Assert.Null(row.Element(W + "trPr")?.Element(W + "tblHeader")));
        Assert.All(rows.Skip(1).Select(row => row.Elements(W + "tc").Last()), cell =>
        {
            Assert.Equal("right", cell.Descendants(W + "jc").Single().Get(W + "val"));
            Assert.All(cell.Descendants(W + "r"), run => Assert.NotNull(run.Element(W + "rPr")!.Element(W + "i")));
        });

        // Derselbe Weg über Markdown: Nur was anders ist, ändert sich.
        var (again, _) = await EditAsync(original, """
            {"replace_blocks": [{"blocks": "5", "content": "| Dienst | Preis |\n|---|---|\n| Mail | *10 €* |\n| Neu | 5 € |\n| Web | *25 €* |"}]}
            """);
        rows = [.. again.Descendants(W + "tr")];
        Assert.Equal(["DienstPreis", "Mail10 €", "Neu5 €", "Web25 €"], rows.Select(row => row.Value));
        Assert.Equal("1F3864", rows[0].Descendants(W + "shd").First().Get(W + "fill"));
        Assert.Equal("6000", again.Descendants(W + "tblW").Single().Get(W + "w"));
    }

    [Fact]
    public async Task Notes_comments_sections_and_merged_cells_survive()
    {
        var original = ServerFixture.Word(
            """
            <w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Die Frist</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"> beträgt</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> zehn Tage.</w:t></w:r></w:p>
            <w:p><w:r><w:t>Entfällt</w:t></w:r></w:p>
            <w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr><w:r><w:t>Letzter Absatz im Querformat</w:t></w:r></w:p>
            <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Übersicht</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Nord</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>eins</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>zwei</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
            """,
            package =>
            {
                void Add(string kind, string content)
                {
                    package.Add($"word/{kind}.xml", Xml.Parse($"<w:{kind} xmlns:w=\"{Ns.W}\">{content}</w:{kind}>"), $"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml");
                    package.Relate("word/document.xml", kind, $"word/{kind}.xml");
                }

                Add("comments", "<w:comment w:id=\"0\" w:author=\"Eva\"><w:p><w:r><w:t>Stimmt das?</w:t></w:r></w:p></w:comment>");
                Add("footnotes", "<w:footnote w:id=\"2\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Laut Vertrag</w:t></w:r></w:p></w:footnote>");
            });
        var (body, _) = await EditAsync(original, """
            {
              "replace_blocks": [
                {"blocks": "1", "content": "Die neue Frist beträgt[^1] vierzehn Tage."},
                {"blocks": "4", "content": "| Übersicht | < |\n|---|---|\n| Nord | eins |\n| ^ | drei |"}
              ],
              "delete_blocks": "2"
            }
            """);
        Assert.Equal(["Die neue Frist beträgt vierzehn Tage.", "Letzter Absatz im Querformat", "ÜbersichtNordeinsdrei", "Ende"], Texts(body));
        Assert.Single(body.Descendants(W + "footnoteReference"));
        Assert.Single(body.Descendants(W + "commentReference"));
        Assert.Equal(2, body.Descendants(W + "vMerge").Count());

        // Fällt der letzte Absatz eines Abschnitts weg, behält der Rest trotzdem sein Querformat.
        var template = server.OpenWebUi.Put("a", "frist.docx", original);
        var (_, data) = await server.CreateAsync("create_docx", new { filename = "x", template, delete_blocks = "2-3" });
        var first = Body(data).Elements(W + "p").First();
        Assert.Equal("Die Frist beträgt zehn Tage.", first.Value);
        Assert.Equal("landscape", first.Descendants(W + "pgSz").Single().Get(W + "orient"));
    }

    [Theory]
    [InlineData("REF Ziel", true)]
    [InlineData("TOC \\o", false)] // Word schreibt die Einträge eines Verzeichnisses beim Aktualisieren neu.
    public async Task Lost_targets_of_references_are_named(string field, bool isLost)
    {
        static string Field(string instruction, string result) =>
            $"""<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>""";
        var original = ServerFixture.Word($"""
            <w:p>{Field(field, Field("PAGEREF Ziel", "<w:r><w:t>2</w:t></w:r>"))}</w:p>
            <w:p><w:bookmarkStart w:id="1" w:name="Ziel"/><w:r><w:t>Kapitel</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
            <w:p><w:r><w:t>Ende</w:t></w:r></w:p>
            """);
        var (_, answer) = await EditAsync(original, """{"delete_blocks": "2"}""");
        Assert.Equal(isLost, answer["warnings"]?.ToJsonString().Contains("Cross-references in block 1", StringComparison.Ordinal) == true);
    }

    [Fact]
    public async Task Look_of_existing_text_changes()
    {
        var (body, answer) = await EditAsync(ServerFixture.Word(Handbook), """
            {
              "format": [
                {"blocks": "6", "style": "Heading 2"},
                {"blocks": "2", "text": "Sicherung läuft jede", "bold": false, "underline": true, "highlight": "yellow"},
                {"blocks": "3-4", "color": "red", "font": "Georgia", "font_size": 9.5, "align": "center"},
                {"text": "gibt es nicht", "bold": true}
              ]
            }
            """);
        Assert.Equal("gibt es nicht", (string?)Assert.Single(answer["text_not_found"]!.AsArray()));
        var paragraphs = body.Elements(W + "p").ToList();
        Assert.Equal("Heading2", paragraphs[4].Element(W + "pPr")!.Element(W + "pStyle")!.Get(W + "val"));
        Assert.Equal("Sicherung läuft jede", paragraphs[1].Descendants(W + "highlight").Select(node => node.Ancestors(W + "r").First().Value).Aggregate(string.Concat));
        Assert.Equal(" Nacht", string.Concat(paragraphs[1].Elements(W + "r").Where(run => run.Element(W + "rPr")?.Element(W + "b") is { } bold && bold.Get(W + "val") is null).Select(run => run.Value)));
        Assert.All(paragraphs[2..4], paragraph =>
        {
            Assert.Equal("center", paragraph.Element(W + "pPr")!.Element(W + "jc")!.Get(W + "val"));
            Assert.Equal("19", paragraph.Descendants(W + "sz").Single(size => size.Parent!.Parent!.Name == W + "r").Get(W + "val"));
        });
    }

    [Fact]
    public async Task Pictures_are_exchanged_and_deleted()
    {
        var (first, second, other) = (server.OpenWebUi.Put("a", "a.png", ServerFixture.Picture(200, 100)), server.OpenWebUi.Put("a", "b.png", ServerFixture.Picture(100, 100)), server.OpenWebUi.Put("a", "c.png", ServerFixture.Picture(100, 100)));
        var (_, original) = await server.CreateAsync("create_docx", new { filename = "bilder", content = $"Davor\n\n![Plan]({first})\n\n![Foto]({second})\n\nDanach" });
        var names = Package.Load(original).Names.Where(name => name.StartsWith("word/media/", StringComparison.Ordinal)).Select(Path.GetFileName).ToList();
        Assert.Equal(2, names.Count);
        var (body, _) = await EditAsync(original, JsonSerializer.Serialize(new { replace_images = new Dictionary<string, string> { [names[0]!] = other, [names[1]!] = "" } }));
        var extent = Assert.Single(body.Descendants(Ns.Wp + "extent"));
        Assert.Equal(extent.Get("cx"), extent.Get("cy")); // Das neue Bild ist quadratisch und wird nicht verzerrt.
        Assert.Equal(["Davor", "", "Danach"], Texts(body));
    }

    [Theory]
    [InlineData("\"3-4\"")]
    [InlineData("\"3,4\"")]
    [InlineData("\"3 – 4\"")]
    [InlineData("\"[3, 4]\"")]
    [InlineData("\"[\\\"3-4\\\"]\"")]
    [InlineData("[3, 4]")]
    [InlineData("[\"3\", \"4\"]")]
    [InlineData("[\"3-4\"]")]
    public async Task A_selection_may_be_text_or_a_list(string blocks)
    {
        // Was ein Modell schreibt, wenn es mehrere Blöcke meint, ist nicht einheitlich. Gemeint ist immer dasselbe.
        var (body, _) = await EditAsync(ServerFixture.Word(Handbook), $$"""{"delete_blocks": {{blocks}}}""");
        Assert.DoesNotContain(Texts(body), text => text.Contains("Band", StringComparison.Ordinal) || text.Contains("Protokoll", StringComparison.Ordinal));
        Assert.Equal(6, Texts(body).Count());
    }

    [Theory]
    [InlineData("""{"delete_blocks": "9"}""", "8")]
    [InlineData("""{"delete_blocks": "2", "replace_blocks": [{"blocks": "2-3", "content": "x"}]}""", "2")]
    [InlineData("""{"move_blocks": [{"blocks": "2-4", "after_block": 3}]}""", "after_block")]
    [InlineData("""{"replace_blocks": [{"blocks": "2", "content": " "}]}""", "delete_blocks")]
    [InlineData("""{"change_tables": [{"block": 2, "delete_rows": "1"}]}""", "table")]
    [InlineData("""{"change_tables": [{"block": 5, "cells": {"C9": "x"}}]}""", "C9")]
    [InlineData("""{"change_tables": [{"block": 5, "add_rows": [["1", "2", "3"]]}]}""", "2")]
    [InlineData("""{"change_tables": [{"block": 5, "cells": {"A2": "x"}, "delete_rows": "2"}]}""", "cells: 'A2' is in row 2, which this call deletes")]
    [InlineData("""{"format": [{"blocks": "2"}]}""", "format[0]")]
    [InlineData("""{"format": [{"blocks": "2", "style": "Gibt es nicht"}]}""", "Heading 1")]
    [InlineData("""{"replace_images": {"image9.png": ""}}""", "image9.png")]
    [InlineData("""{"delete_blocks": "1", "keep_template_content": false}""", "keep_template_content")]
    [InlineData("""{"content": "## Neu\n\nEin Absatz.", "insert": [{"after_block": 2, "content": "## Neu\nEin Absatz."}]}""", "insert[0].content repeats `content`")]
    [InlineData("""{"content": "Ein Absatz.", "replace_blocks": [{"blocks": "3", "content": "Ein **Absatz**."}]}""", "replace_blocks[0].content repeats `content`")]
    [InlineData("""{"delete_blocks": [{"from": 2}]}""", "delete_blocks[0]: expected a number or a range such as '2-5'")]
    public async Task Mistakes_are_explained(string changes, string hint)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("x", server.OpenWebUi.Put("a", "handbuch.docx", ServerFixture.Word(Handbook)));
        await server.RefuseAsync("create_docx", call, hint);
    }
}

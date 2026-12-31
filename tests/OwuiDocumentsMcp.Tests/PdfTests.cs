using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Präsentationen als PDF.</summary>
public sealed partial class PdfTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private const string Slides = """
        [{"title": "Neuer Dienst", "subtitle": "Ein Beispiel"},
         {"title": "Ablauf", "content": "- planen\n- [Anleitung](https://example.com/hilfe) lesen"},
         {"title": "Dauer", "chart": {"type": "column", "categories": ["alt", "neu"], "series": {"Minuten": [15, 8]}}}]
        """;

    private async Task<JsonNode> CallAsync(string call)
    {
        var arguments = JsonNode.Parse(call)!;
        arguments["filename"] ??= "Bericht";
        return JsonNode.Parse(await server.ReadAsync("create_pptx", arguments))!;
    }

    /// <summary>Der Inhalt eines PDF als Text. Seiten und Links stehen darin lesbar, gepackt ist nur, was auf der Seite steht.</summary>
    private (string Name, string Text) Pdf(JsonNode entry)
    {
        var file = server.OpenWebUi.Files[(string)entry["file_id"]!];
        var text = Encoding.Latin1.GetString(file.Data);
        Assert.StartsWith("%PDF-", text, StringComparison.Ordinal);
        Assert.EndsWith("%%EOF", text.TrimEnd(), StringComparison.Ordinal);
        return (file.Name, text);
    }

    private static int Pages(string pdf) => Page().Count(pdf);

    private static List<string> Notes(JsonNode answer) => [.. answer["pdf_notes"]!.AsArray().Select(note => (string)note!)];

    [Fact]
    public async Task A_new_presentation_comes_with_a_pdf()
    {
        var answer = await CallAsync($$"""{"slides": {{Slides}}, "pdf": true}""");
        ServerFixture.AssertValid("pptx", server.OpenWebUi.Files[(string)answer["file_id"]!].Data);
        Assert.Equal("Bericht.pptx", (string)answer["filename"]!);
        Assert.Contains("Give the link of the PDF too", (string)answer["next_step"]!, StringComparison.Ordinal);
        Assert.StartsWith("The PDF is drawn without PowerPoint.", Notes(answer)[0], StringComparison.Ordinal);

        var (name, pdf) = Pdf(answer["pdf"]!);
        Assert.Equal("Bericht.pdf", name);
        Assert.Equal(3, Pages(pdf));
        Assert.Contains("/MediaBox [0 0 960 540]", pdf, StringComparison.Ordinal);
        // Schriften mit einer Tabelle der Zeichen: Text lässt sich suchen und kopieren.
        Assert.Contains("/ToUnicode", pdf, StringComparison.Ordinal);
        Assert.Contains("/URI (https://example.com/hilfe)", pdf, StringComparison.Ordinal);

        // Ohne den Wunsch gibt es keines.
        answer = await CallAsync($$"""{"slides": {{Slides}}}""");
        Assert.Null(answer["pdf"]);
        Assert.Null(answer["pdf_notes"]);
    }

    [Fact]
    public async Task A_finished_presentation_is_exported_without_a_copy()
    {
        var first = (string)(await CallAsync($$"""{"slides": {{Slides}}}"""))["file_id"]!;
        var deck = new Presentation(Package.Load(server.OpenWebUi.Files[first].Data));
        deck.Package.Tree(deck.Slides[1]).Set("show", 0);
        var file = server.OpenWebUi.Put("a", "fertig.pptx", deck.Package.Save());
        var count = server.OpenWebUi.Files.Count;

        var answer = await CallAsync($$"""{"template": "{{file}}", "filename": "Bericht.pdf", "pdf": true}""");
        Assert.Equal(count + 1, server.OpenWebUi.Files.Count);
        Assert.Null(answer["pdf"]);
        var (name, pdf) = Pdf(answer);
        Assert.Equal(("Bericht.pdf", 2), (name, Pages(pdf)));
        Assert.Contains("Hidden slides are not in the PDF: 2.", Notes(answer));
        Assert.DoesNotContain("view_slides", (string)answer["next_step"]!, StringComparison.Ordinal);

        deck.Slides.ToList().ForEach(slide => deck.Package.Tree(slide).Set("show", 0));
        file = server.OpenWebUi.Put("a", "versteckt.pptx", deck.Package.Save());
        await server.RefuseAsync("create_pptx", new { filename = "x", template = file, pdf = true }, "at least one slide that is not hidden");
        // Mit einer Änderung bleibt die Präsentation erhalten, auch wenn das PDF scheitert.
        answer = await CallAsync($$"""{"template": "{{file}}", "replace": {"Dauer": "Zeit"}, "pdf": true}""");
        Assert.Null(answer["pdf"]);
        Assert.Contains("there is no PDF", (string)Assert.Single(answer["warnings"]!.AsArray())!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task What_is_missing_is_named_and_pictures_are_stored_once()
    {
        var picture = Photo(1200, 700);
        var id = server.OpenWebUi.Put("a", "foto.png", picture);
        var one = await CallAsync($$"""{"slides": [{"title": "A"}], "design": {"background": {"image": "{{id}}"}, "body_font": "Gibt es nicht", "heading_font": "Gibt es nicht"}, "pdf": true}""");
        var many = await CallAsync($$"""{"slides": [{"title": "A"}, {"title": "B"}, {"title": "C"}, {"title": "D"}], "design": {"background": {"image": "{{id}}"}, "body_font": "Gibt es nicht", "heading_font": "Gibt es nicht"}, "pdf": true}""");
        Assert.Contains(Notes(one), note => note.StartsWith("Fonts not installed on this server: Gibt es nicht.", StringComparison.Ordinal));
        var (small, large) = (Pdf(one["pdf"]!).Text, Pdf(many["pdf"]!).Text);
        Assert.Single(Image().Matches(large));
        Assert.True(large.Length < small.Length * 1.5, $"{large.Length} statt {small.Length}");
        // Ein Foto kommt als JPEG hinein und ist damit viel kleiner als das PNG.
        Assert.Contains("/DCTDecode", large, StringComparison.Ordinal);
        Assert.True(large.Length < picture.Length, $"{large.Length} statt {picture.Length}");

        var deck = SlideTests.Deck(SlideTests.Form("{2|2|10|5}", text: "<a:bodyPr><a:prstTxWarp prst=\"textWave1\"/></a:bodyPr><a:p><a:r><a:t>Welle</a:t></a:r></a:p>"));
        var file = server.OpenWebUi.Put("a", "welle.pptx", deck.Package.Save());
        var answer = await CallAsync($$"""{"template": "{{file}}", "pdf": true}""");
        Assert.Contains(Notes(answer), note => note.StartsWith("Slide 1: the WordArt \"Form\" is bent in PowerPoint", StringComparison.Ordinal));
    }

    /// <summary>Ein Bild mit Rauschen wie auf einem Foto, das sich als PNG schlecht packen lässt.</summary>
    private static byte[] Photo(int width, int height)
    {
        using var bitmap = new SKBitmap(width, height);
        var random = new Random(1);
        bitmap.Pixels = [.. Enumerable.Range(0, width * height).Select(index => new SKColor((byte)(60 + random.Next(12)), (byte)(index % width * 200 / width), (byte)(90 + random.Next(12))))];
        return bitmap.Encode(SKEncodedImageFormat.Png, 100).ToArray();
    }

    [GeneratedRegex(@"/Type /Page\b(?!s)")]
    private static partial Regex Page();

    [GeneratedRegex("/Subtype /Image")]
    private static partial Regex Image();
}

using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json.Nodes;
using ModelContextProtocol.Protocol;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Diagramme zeichnen, Bilder umwandeln und dem Modell zeigen.</summary>
public sealed class ImageTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private const string Flowchart = "graph LR;\n  A[Störung] -->|ja| B((Ende)); B --x C\n  click A \"https://example.com\"";

    /// <summary>Ein echtes, einfarbiges Bild.</summary>
    private static byte[] Real(int width, int height, SKEncodedImageFormat format = SKEncodedImageFormat.Png, uint color = 0xFFCC0000)
    {
        using var bitmap = new SKBitmap(new SKImageInfo(width, height, SKColorType.Rgba8888, color >> 24 == 0xFF ? SKAlphaType.Opaque : SKAlphaType.Premul));
        bitmap.Erase(new SKColor(color));
        using var data = bitmap.Encode(format, 90);
        return data.ToArray();
    }

    private static SKColor[] Colors(byte[] png)
    {
        using var bitmap = SKBitmap.Decode(png);
        return [.. bitmap.Pixels.Distinct()];
    }

    private static byte[] Svg(string content, string attributes = "viewBox=\"0 0 100 50\"") => Encoding.UTF8.GetBytes($"<svg {attributes}>{content}</svg>");

    [Theory]
    [InlineData(Flowchart)]
    [InlineData("```mermaid\nflowchart TD\n  A[\"a; b\"] --> |x| B\n```")]
    [InlineData("sequenceDiagram\n  Anna->>Bernd: Hallo")]
    [InlineData("pie\n  \"A\": 40\n  \"B\": 60")]
    [InlineData("gantt\n  dateFormat YYYY-MM-DD\n  section Bau\n  Fundament: a1, 2026-01-05, 7d\n  Mauern: after a1, 5d")]
    public void Mermaid_becomes_a_sharp_picture(string text)
    {
        var info = ImageInfo.Read(Diagram.Draw(text, "de-DE"));
        Assert.InRange(Math.Max(info.Width, info.Height), 2000, 3001);
        Assert.InRange(info.WidthEmu / 360_000.0, 2, 40); // Natürliche Größe in cm statt der vielen Pixel
    }

    [Fact]
    public void Schedules_follow_the_language()
    {
        const string Plan = "gantt\n  dateFormat YYYY-MM-DD\n  section Bau\n  Fundament: done, a1, 2026-03-02, 7d";
        Assert.NotEqual(Diagram.Draw(Plan, "en-US"), Diagram.Draw(Plan, "de-DE"));
        Assert.Equal(Diagram.Draw(Flowchart, "en-US"), Diagram.Draw(Flowchart, "de-DE"));
    }

    [Fact]
    public void Mermaid_mistakes_name_the_place()
    {
        var problem = Assert.Throws<DocumentException>(() => Diagram.Draw("flowchart TD\n  A[Test --> B", "de-DE"));
        Assert.Contains("line 2", problem.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Svg_keeps_size_styles_and_transparency()
    {
        var png = SvgImage.ToPng(Svg(
            "<style>:root{--c:#00c} .a{fill:var(--c)}</style><defs><g id=\"k\"><rect class=\"a\" width=\"20\" height=\"20\"/></g></defs><use xlink:href=\"#k\" clip-path=\"\"/>",
            "xmlns=\"https://www.w3.org/2000/svg\" width=\"100%\" viewBox=\"0 0 96 48\""));
        var info = ImageInfo.Read(png);
        Assert.Equal(2.54, info.WidthEmu / 360_000.0, 1);
        Assert.Equal(2.0, info.Width / (double)info.Height, 2);
        Assert.Equal([SKColors.Empty, new SKColor(0, 0, 0xCC)], Colors(png).OrderBy(color => color.Alpha));
    }

    [Fact]
    public void Svg_loads_nothing()
    {
        using var web = new TcpListener(IPAddress.Loopback, 0);
        web.Start();
        var address = $"http://127.0.0.1:{((IPEndPoint)web.LocalEndpoint).Port}";
        SvgImage.ToPng(Svg($$"""
            <style>@import url("{{address}}/a.css"); @font-face { font-family: x; src: url({{address}}/x.ttf) } .a { fill: \75rl({{address}}/p.svg#p) }</style>
            <image href="{{address}}/a.png" width="9" height="9"/><image xlink:href="file:///etc/hosts" width="9" height="9"/>
            <use href="{{address}}/a.svg#a"/><text font-family="x">a</text><rect class="a" width="9" height="9"/><rect width="50" height="50"/>
            """));
        Assert.False(web.Pending());
    }

    [Fact]
    public void Svg_text_takes_the_font_the_system_offers_for_a_name()
    {
        // Linux hat kein Arial, aber oft eine Schrift mit denselben Maßen. Ohne eine solche gibt es nichts zu prüfen.
        // Die Schrift teilen sich alle, die danach fragen. Sie wird deshalb nicht freigegeben.
        var known = SKFontManager.Default.MatchFamily("Arial");
        if (known is null)
        {
            return;
        }

        static byte[] Draw(string font) => SvgImage.ToPng(Svg($"<text y=\"40\" font-family=\"{font}\" font-size=\"30\">Größe</text>"));
        Assert.Equal(Draw(known.FamilyName), Draw("Arial"));
        Assert.NotEqual(Draw("serif"), Draw("Arial"));
    }

    [Theory]
    [InlineData("<g id=\"a\"><use href=\"#a\"/></g>", "refers to itself")]
    [InlineData("<pattern id=\"a\"><rect fill=\"url(#b)\"/></pattern><pattern id=\"b\"><rect fill=\"url(#a)\"/></pattern>", "refers to itself")]
    [InlineData("<foreignObject width=\"9\" height=\"9\"><p>HTML</p></foreignObject>", "shows nothing")]
    [InlineData("<rect>", "not valid XML")]
    public void Unusable_svg_gets_a_hint(string content, string hint)
    {
        var problem = Assert.Throws<DocumentException>(() => SvgImage.ToPng(Svg(content)));
        Assert.Contains(hint, problem.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Prepared_svg_does_not_block_the_server()
    {
        var clock = Stopwatch.StartNew();
        var doubled = string.Concat(Enumerable.Range(1, 40).Select(i => $"<g id=\"a{i}\"><use href=\"#a{i - 1}\"/><use href=\"#a{i - 1}\"/></g>"));
        Assert.Throws<DocumentException>(() => SvgImage.ToPng(Svg($"<g id=\"a0\"><rect width=\"1\" height=\"1\"/></g>{doubled}")));
        Assert.Throws<DocumentException>(() => SvgImage.ToPng(Svg(string.Concat(Enumerable.Repeat("<g>", 100_000)) + string.Concat(Enumerable.Repeat("</g>", 100_000)))));
        SvgImage.ToPng(Svg("<filter id=\"f\"><feMorphology radius=\"99\"/></filter><rect width=\"90\" height=\"40\" filter=\"url(#f)\"/>"));
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(20), $"{clock.Elapsed}");
    }

    [Fact]
    public void The_model_gets_pictures_it_can_read()
    {
        var small = Real(40, 20);
        var same = PictureConverter.ForModel("a.png", small);
        Assert.Equal(("image/png", small), (same.MimeType, same.Data));

        var large = PictureConverter.ForModel("a.jpg", Real(5000, 2500, SKEncodedImageFormat.Jpeg));
        var info = ImageInfo.Read(large.Data);
        Assert.InRange(info.Width, 1500, 2048);
        Assert.Equal(2.0, info.Width / (double)info.Height, 2);

        // Durchsichtiges bekommt einen weißen Grund, WebP und SVG werden zu PNG.
        Assert.Equal([SKColors.White], Colors(PictureConverter.ForModel("a.png", Real(9, 9, color: 0)).Data));
        Assert.Equal("image/png", PictureConverter.ForModel("a.webp", Real(9, 9, SKEncodedImageFormat.Webp)).MimeType);
        Assert.Equal("image/png", PictureConverter.ForModel("a.svg", Svg("<rect width=\"9\" height=\"9\"/>")).MimeType);

        Assert.Throws<DocumentException>(() => PictureConverter.ForModel("a.emf", [1, 0, 0, 0, 5, 5]));
        Assert.Throws<DocumentException>(() => PictureConverter.ForModel("a.png", ServerFixture.Picture(100_000, 100_000)));
        Assert.Throws<DocumentException>(() => PictureConverter.ForModel("a.png", ServerFixture.Picture(10, 10)));
    }

    [Fact]
    public async Task Model_sees_the_images_of_a_document()
    {
        var red = server.OpenWebUi.Put("a", "rot.png", Real(40, 20));
        var blue = server.OpenWebUi.Put("a", "blau.webp", Real(30, 30, SKEncodedImageFormat.Webp, 0xFF0000CC));
        var (answer, _) = await server.CreateAsync("create_docx", new { filename = "x", content = $"![Rot]({red})\n\n![Blau]({blue})" });
        var file = (string)answer["file_id"]!;
        var text = await server.ReadAsync("read_docx", new { file });
        Assert.Contains("[image: Rot, 1.1 × 0.5 cm, image1.png]", text, StringComparison.Ordinal);
        Assert.Contains("image2.png]", text, StringComparison.Ordinal);

        var all = await server.InvokeAsync("view_images", new { file });
        Assert.Equal(3, all.Content.Count);
        Assert.Contains("2 of 2 images", Assert.IsType<TextContentBlock>(all.Content[0]).Text, StringComparison.Ordinal);

        var one = await server.InvokeAsync("view_images", new { file, images = new[] { "image2.png" } });
        Assert.Contains("1. image2.png", Assert.IsType<TextContentBlock>(one.Content[0]).Text, StringComparison.Ordinal);
        var picture = Assert.IsType<BlobResourceContents>(Assert.IsType<EmbeddedResourceBlock>(one.Content[1]).Resource);
        Assert.Equal("image/png", picture.MimeType);
        Assert.All(Colors(picture.DecodedData.ToArray()), color => Assert.True(color is { Blue: > 200, Red: < 5 }, color.ToString()));

        await server.RefuseAsync("view_images", new { file, images = new[] { "logo.png" } }, "It has: image1.png, image2.png");
        await server.RefuseAsync("view_images", new { file = server.OpenWebUi.Put("a", "leer.docx", ServerFixture.Word("")) }, "contains no images");
    }

    [Fact]
    public async Task Many_or_unreadable_images_are_listed()
    {
        var file = server.OpenWebUi.Put("a", "viele.docx", ServerFixture.Word("", package =>
        {
            package.Add("word/media/image1.emf", [1, 0, 0, 0], "image/x-emf");
            for (var i = 2; i <= 12; i++)
            {
                package.Add($"word/media/image{i}.png", Real(5, 5), "image/png");
            }
        }));
        var result = await server.InvokeAsync("view_images", new { file });
        var text = Assert.IsType<TextContentBlock>(result.Content[0]).Text;
        Assert.Contains("5 of 12 images", text, StringComparison.Ordinal);
        Assert.Contains("image1.emf cannot be shown", text, StringComparison.Ordinal);
        Assert.Contains("Not shown yet, pass the names in `images`: image7.png, image8.png, image9.png, image10.png", text, StringComparison.Ordinal);
        Assert.Equal(6, result.Content.Count);
    }

    [Fact]
    public async Task Word_takes_diagrams_from_code_blocks()
    {
        var content = $"```mermaid Ablauf\n{Flowchart}\n```\n\n- Punkt\n\n  ```svg\n  <svg viewBox=\"0 0 9 9\"><circle cx=\"4\" cy=\"4\" r=\"3\"/></svg>\n  ```\n\n```text\ngraph TD\n```";
        var (_, data) = await server.CreateAsync("create_docx", new { filename = "x", content });
        var body = Package.Load(data).Tree("word/document.xml");
        Assert.Equal(["Ablauf", "Diagramm"], body.Descendants(Ns.Wp + "docPr").Select(node => node.Get("descr")));
        Assert.Contains("graph TD", body.Descendants(Ns.W + "t").TextOf(), StringComparison.Ordinal);
        await server.RefuseAsync("create_docx", new { filename = "x", content = "```mermaid\nflowchart TD\n  A[Test --> B\n```" }, "Mermaid diagram cannot be drawn");
    }

    [Fact]
    public async Task Diagrams_written_like_an_image_are_drawn_too()
    {
        // So schrieb es ein kleines Modell im Test: der Codeblock als Ziel eines Bildes. Markdown kennt das nicht.
        var content = $"Davor\n\n![Ablauf der Störung](```mermaid\n{Flowchart}\n```)\n\nDanach mit ![Logo](```svg\n<svg viewBox=\"0 0 9 9\"><circle cx=\"4\" cy=\"4\" r=\"3\"/></svg>\n```) im Satz";
        var (_, data) = await server.CreateAsync("create_docx", new { filename = "x", content });
        var body = Package.Load(data).Tree("word/document.xml");
        Assert.Equal(["Ablauf der Störung", "Logo"], body.Descendants(Ns.Wp + "docPr").Select(node => node.Get("descr")));
        // Ein Diagramm steht in Word für sich, auch wenn es mitten im Satz geschrieben war.
        Assert.Equal(["Davor", "", "Danach mit", "", "im Satz"], body.Descendants(Ns.W + "p").Select(paragraph => paragraph.Descendants(Ns.W + "t").TextOf()));

        // Ein Bild mit einer Datei-ID als Ziel und ein Codeblock im Text bleiben, was sie sind.
        Assert.Equal("Text ![a](`code`) und ![b](x.png)", Diagram.Unwrap("Text ![a](`code`) und ![b](x.png)"));

        // Sehr viele Anfänge ohne Ende halten den Server nicht auf.
        var clock = Stopwatch.StartNew();
        var open = string.Concat(Enumerable.Repeat("![a](```mermaid\n", 100_000));
        Assert.Equal(open, Diagram.Unwrap(open));
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(20), $"{clock.Elapsed}");
    }

    [Fact]
    public async Task Slides_take_diagrams()
    {
        var svg = server.OpenWebUi.Put("a", "logo.svg", Svg("<rect width=\"100\" height=\"50\"/>"));
        object[] slides =
        [
            new { title = "Ablauf", content = "- Punkt", diagram = "flowchart TD\n  A --> B" },
            new { title = "Logo", image = svg },
        ];
        var (answer, data) = await server.CreateAsync("create_pptx", new { filename = "x", slides });
        var package = Package.Load(data);
        var small = package.Tree("ppt/slides/slide1.xml").Descendants(Ns.P + "pic").Single().Descendants(Ns.A + "ext").Single();
        Assert.InRange(small.Long("cx") / 360_000.0, 2, 6); // Zwei Kästen bleiben klein.
        Assert.Contains("(picture image", await server.ReadAsync("read_pptx", new { file = (string)answer["file_id"]! }), StringComparison.Ordinal);
        await server.RefuseAsync("create_pptx", new { filename = "x", slides = new[] { new { title = "a", content = "```mermaid\npie\n```" } } }, "in `diagram`");
    }

    [Fact]
    public async Task Excel_names_images_and_their_place()
    {
        var file = server.OpenWebUi.Put("a", "bild.xlsx", Workbook());
        Assert.Contains("Images: image.png at B3", await server.ReadAsync("inspect_document", new { file }), StringComparison.Ordinal);
        Assert.Equal(2, (await server.InvokeAsync("view_images", new { file })).Content.Count);

        static byte[] Workbook()
        {
            using var book = new ClosedXML.Excel.XLWorkbook();
            var sheet = book.AddWorksheet("A");
            sheet.AddPicture(new MemoryStream(Real(20, 20))).MoveTo(sheet.Cell("B3"));
            using var stream = new MemoryStream();
            book.SaveAs(stream);
            return stream.ToArray();
        }
    }
}

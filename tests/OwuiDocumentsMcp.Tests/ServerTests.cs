using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using ClosedXML.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

public sealed class ServerTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static byte[] Workbook(params object[] values)
    {
        using var book = new XLWorkbook();
        book.AddWorksheet("Tabelle1").Cell("A1").InsertData(new[] { values });
        using var stream = new MemoryStream();
        book.SaveAs(stream);
        return stream.ToArray();
    }

    [Fact]
    public async Task Tools_are_described_for_small_models()
    {
        await using var client = await server.ConnectAsync();
        Assert.Contains("display_file", client.ServerInstructions!, StringComparison.Ordinal);
        Assert.Equal("owui-documents", client.ServerInfo?.Name);
        var tools = await client.ListToolsAsync();
        Assert.Equal(
            ["create_docx", "create_pptx", "create_xlsx", "inspect_document", "list_templates", "read_docx", "read_pptx", "read_xlsx", "view_images", "view_slides"],
            tools.Select(tool => tool.Name).Order());
        foreach (var tool in tools)
        {
            var schema = tool.JsonSchema.GetRawText();
            Assert.DoesNotContain("$ref", schema, StringComparison.Ordinal);
            Assert.DoesNotContain("$defs", schema, StringComparison.Ordinal);
            Assert.Equal(!tool.Name.StartsWith("create_", StringComparison.Ordinal), tool.ProtocolTool.Annotations!.ReadOnlyHint);
        }

        var read = tools.Single(tool => tool.Name == "read_xlsx").JsonSchema;
        Assert.Equal(["file"], read.GetProperty("required").EnumerateArray().Select(name => name.GetString()));
    }

    [Fact]
    public async Task Health_shows_version_and_connection()
    {
        var http = server.CreateClient();
        Assert.Equal("ok", (string?)JsonNode.Parse(await http.GetStringAsync("/health"))!["status"]);
        var ready = JsonNode.Parse(await http.GetStringAsync("/health/ready"))!;
        Assert.Equal("0.14.3", (string?)ready["openWebUi"]);
        Assert.Equal(3, (int?)ready["templates"]);
        Assert.Contains("http://localhost/mcp", await http.GetStringAsync("/"), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Missing_template_folder_shows_up_in_the_check()
    {
        using var broken = new ServerFixture { Settings = { ["Documents:TemplatesDirectory"] = "gibt-es-nicht" } };
        var response = await broken.CreateClient().GetAsync("/health/ready");
        Assert.Equal(HttpStatusCode.ServiceUnavailable, response.StatusCode);
        Assert.Contains("No templates", await broken.ReadAsync("list_templates", new { }), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("openwebui.firma.local")]
    public void Server_does_not_start_without_address(string url)
    {
        using var broken = new ServerFixture { Settings = { ["Documents:OpenWebUiUrl"] = url } };
        var error = Assert.ThrowsAny<Exception>(broken.CreateClient);
        Assert.Contains("Documents:OpenWebUiUrl", error.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Files_of_others_stay_private()
    {
        var id = server.OpenWebUi.Put("a", "geheim.xlsx", Workbook("geheim"));
        foreach (var (reference, hint) in new[] { (id, "No file with id"), ("geheim.xlsx", "No file named") })
        {
            var (isError, text) = await server.CallAsync("read_xlsx", new { file = reference }, "token-b");
            Assert.True(isError);
            Assert.Contains(hint, text, StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("abgelaufen")]
    public async Task Every_tool_needs_a_session(string? token)
    {
        var calls = new Dictionary<string, object>
        {
            ["list_templates"] = new { },
            ["inspect_document"] = new { file = "angebot" },
            ["read_xlsx"] = new { file = "angebot" },
            ["read_docx"] = new { file = "geschaeftsbrief" },
            ["read_pptx"] = new { file = "praesentation" },
            ["view_images"] = new { file = "praesentation" },
            ["view_slides"] = new { file = "praesentation" },
            ["create_docx"] = new { filename = "x", content = "x" },
            ["create_xlsx"] = new { filename = "x" },
            ["create_pptx"] = new { filename = "x" },
        };
        foreach (var (tool, arguments) in calls)
        {
            var (isError, text) = await server.CallAsync(tool, arguments, token);
            Assert.True(isError);
            Assert.Contains("'Session'", text, StringComparison.Ordinal);
        }
    }

    [Fact]
    public async Task File_can_be_given_in_several_ways()
    {
        var id = server.OpenWebUi.Put("a", "Über uns.xlsx", Workbook("x"));
        foreach (var reference in new[] { id, $"/api/v1/files/{id}/content", $"https://chat.example/api/v1/files/{id}", "über uns.xlsx" })
        {
            Assert.Contains("\"x\"", await server.ReadAsync("read_xlsx", new { file = reference }), StringComparison.Ordinal);
        }

        // Dieselbe Datei noch einmal hochgeladen: Der Name reicht nicht mehr, die Meldung nennt beide mit Zeitpunkt.
        var later = server.OpenWebUi.Put("a", "Über uns.xlsx", [], new DateTimeOffset(2026, 3, 4, 9, 30, 0, TimeSpan.Zero));
        await server.RefuseAsync(
            "read_xlsx",
            new { file = "Über uns.xlsx" },
            $"newest first:\n- Über uns.xlsx, uploaded 2026-03-04 09:30 UTC: {later}\n- Über uns.xlsx, uploaded 2026-01-01 08:00 UTC: {id}");
        await server.RefuseAsync("read_xlsx", new { file = "Über uns.xlsx" }, "Pass the file id instead of the name. The attached_files block");
    }

    [Fact]
    public async Task Own_file_comes_before_a_template_with_the_same_name()
    {
        using var other = new ServerFixture();
        Assert.Contains("Pos.", await other.ReadAsync("read_xlsx", new { file = "angebot.xlsx" }), StringComparison.Ordinal);
        other.OpenWebUi.Put("a", "angebot.xlsx", Workbook("mein eigenes"));
        Assert.Contains("mein eigenes", await other.ReadAsync("read_xlsx", new { file = "angebot.xlsx" }), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Too_large_files_are_refused()
    {
        using var small = new ServerFixture { Settings = { ["Documents:MaxFileMegabytes"] = "1" } };
        await small.RefuseAsync("read_xlsx", new { file = small.OpenWebUi.Put("a", "x.xlsx", new byte[1_048_577]) }, "larger than the limit of 1 MB");
    }

    [Fact]
    public async Task Wrong_arguments_are_explained()
    {
        await server.RefuseAsync("read_xlsx", new { }, "file: this argument is required");
        await server.RefuseAsync("read_xlsx", new { file = "x", blatt = 1 }, "Allowed: file, sheet, range, show_formats");
        await server.RefuseAsync("read_docx", new { file = "x", start_block = "eins" }, "start_block: expected a whole number");
        await server.RefuseAsync(
            "create_xlsx",
            new { filename = "x", sheets = new[] { new { name = "S", charts = new[] { new { type = "torte", categories = "A1:A2", values = new[] { "B1:B2" } } } } } },
            "sheets[0].charts[0].type: 'torte' is not possible. Use one of: column");
    }

    [Fact]
    public async Task Json_as_text_is_accepted()
    {
        var (_, data) = await server.CreateAsync(
            "create_xlsx", new { filename = "x", sheets = """[{"name": "S", "rows": "[[1, 2]]", "header": "false"}]""" });
        using var book = new XLWorkbook(new MemoryStream(data));
        Assert.Equal(2, book.Worksheet("S").Cell("B1").GetDouble());
    }

    [Fact]
    public async Task Answer_is_plain_json_with_a_link()
    {
        var text = await server.ReadAsync("create_xlsx", new { filename = "Übersicht [1]", sheets = new[] { new { name = "S", cells = new { A1 = 1 } } } });
        var answer = JsonDocument.Parse(text).RootElement;
        Assert.Contains("Übersicht", text, StringComparison.Ordinal);
        var id = answer.GetProperty("file_id").GetString()!;
        Assert.Equal($"[Übersicht (1).xlsx](/api/v1/files/{id}/content)", answer.GetProperty("link").GetString());
        Assert.Equal("Übersicht [1].xlsx", server.OpenWebUi.Files[id].Name);
    }

    [Fact]
    public async Task A_tool_without_arguments_ignores_a_placeholder()
    {
        // Kleine Modelle schicken list_templates manchmal ein erfundenes Argument mit, statt ein leeres Objekt zu schreiben.
        var plain = await server.ReadAsync("list_templates", new { });
        Assert.Equal(plain, await server.ReadAsync("list_templates", new { dummy = "true" }));

        // Wo es Argumente gibt, bleibt ein unbekanntes ein Fehler, den die Meldung erklärt.
        await server.RefuseAsync("inspect_document", new { file = "angebot", dummy = "true" }, "dummy: this argument does not exist. Allowed: file");
    }

    [Fact]
    public async Task Example_templates_can_be_filled()
    {
        var listing = await server.ReadAsync("list_templates", new { });
        Assert.All(["Angebot", "Geschäftsbrief", "Präsentation"], title => Assert.Contains(title, listing, StringComparison.Ordinal));
        var values = new
        {
            angebot = new { nummer = "1", datum = "2026-12-23", gueltig_bis = "2027-01-31" },
            kunde = new { name = "K", ort = "O" },
            positionen = new[]
            {
                new { leistung = "a", menge = 2, einheit = "Tage", einzelpreis = 100 },
                new { leistung = "b", menge = 1, einheit = "Tag", einzelpreis = 50 },
            },
            hinweis = "",
        };
        var (answer, data) = await server.CreateAsync("create_xlsx", new { filename = "A", template = "Angebot", values });
        Assert.Equal(["file_id", "filename", "link", "next_step"], answer.AsObject().Select(entry => entry.Key));
        using var book = new XLWorkbook(new MemoryStream(data));
        Assert.Equal("SUM(F7:F8)", book.Worksheet(1).Cell("F10").FormulaA1);
        Assert.Equal(250, book.Worksheet(1).Cell("F10").CachedValue.GetNumber());

        (answer, _) = await server.CreateAsync("create_docx", new { filename = "B", template = "Geschäftsbrief", content = "Text" });
        Assert.Contains("betreff", answer["placeholders_without_value"]!.AsArray().Select(name => (string?)name));

        // Ein Wert darf auch unter dem ganzen Namen des Platzhalters stehen und gilt dann nicht als überzählig.
        var flat = new Dictionary<string, object> { ["empfaenger.name"] = "Musterbau GmbH", ["empfaenger"] = new { strasse = "Weg 1" }, ["unbekannt.feld"] = "x" };
        (answer, data) = await server.CreateAsync("create_docx", new { filename = "B", template = "Geschäftsbrief", values = flat });
        Assert.Equal(["unbekannt.feld"], answer["values_without_placeholder"]!.AsArray().Select(name => (string?)name));
        var letter = Package.Load(data).Tree("word/document.xml").Descendants(Ns.W + "t").TextOf();
        Assert.Contains("Musterbau GmbH", letter, StringComparison.Ordinal);
        Assert.Contains("Weg 1", letter, StringComparison.Ordinal);
        (answer, _) = await server.CreateAsync("create_pptx", new { filename = "C", template = "praesentation", slides = new[] { new { title = "Neu" } } });
        Assert.Contains("were left out", (string?)answer["notes"]![0], StringComparison.Ordinal);
    }
}

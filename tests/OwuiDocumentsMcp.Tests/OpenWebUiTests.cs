using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;
using System.Text.Json.Nodes;
using ClosedXML.Excel;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using SkiaSharp;

namespace OwuiDocumentsMcp.Tests;

/// <summary>
/// Prüft einen laufenden Server zusammen mit einem echten, frisch gestarteten Open WebUI. Ohne die beiden Adressen
/// OWUI_TEST_URL und MCP_TEST_URL wird der Test übersprungen. In der CI läuft der Server dafür im IIS und als Container.
/// </summary>
public sealed class OpenWebUiTests
{
    private static readonly string? OpenWebUi = Environment.GetEnvironmentVariable("OWUI_TEST_URL");
    private static readonly string? Server = Environment.GetEnvironmentVariable("MCP_TEST_URL");

    private sealed class RunningServersFactAttribute : FactAttribute
    {
        public RunningServersFactAttribute()
        {
            if (OpenWebUi is null || Server is null)
            {
                Skip = "Braucht OWUI_TEST_URL und MCP_TEST_URL.";
            }
        }
    }

    [RunningServersFact]
    public async Task Files_go_from_open_webui_to_the_model_and_back()
    {
        using var http = new HttpClient(new HttpClientHandler { UseCookies = false }) { BaseAddress = new Uri(OpenWebUi!), Timeout = TimeSpan.FromMinutes(2) };
        // Das erste Konto wird in Open WebUI Admin. Beide verschwinden mit der Testinstanz.
        var password = Guid.NewGuid().ToString();
        var admin = await TokenAsync(await http.PostAsJsonAsync("api/v1/auths/signup", new { name = "Anna", email = "anna@example.com", password }));
        var other = await TokenAsync(await SendAsync(
            http, admin, "api/v1/auths/add", JsonContent.Create(new { name = "Bernd", email = "bernd@example.com", password, role = "user" })));

        // Open WebUI selbst baut die Verbindung zum Server auf, wie beim Speichern des Konnektors.
        var connection = new
        {
            url = Server,
            path = "",
            type = "mcp",
            auth_type = "session",
            key = "",
            config = new { enable = true },
            info = new { id = "docs", name = "Dokumente", description = "" },
        };
        var verified = await SendAsync(http, admin, "api/v1/configs/tool_servers/verify", JsonContent.Create(connection));
        var answer = await verified.Content.ReadAsStringAsync();
        Assert.True(verified.IsSuccessStatusCode, answer);
        Assert.Contains("create_pptx", answer, StringComparison.Ordinal);

        var (isError, text) = await CallAsync(admin, "create_xlsx", new
        {
            filename = "Übersicht März",
            sheets = new[] { new { name = "Umsatz", rows = new object[][] { ["Monat", "Betrag"], ["März", 1200.5], ["Summe", "=SUM(B2:B2)*2"] } } },
        });
        Assert.False(isError, text);
        var id = (string)JsonNode.Parse(text)!["file_id"]!;

        // Die Datei liegt mit richtigem Namen in Open WebUI und gehört der Person, die das Werkzeug aufgerufen hat.
        var stored = await SendAsync(http, admin, $"api/v1/files/{id}/content");
        Assert.True(stored.IsSuccessStatusCode);
        Assert.Contains(Uri.EscapeDataString("Übersicht März.xlsx"), stored.Content.Headers.GetValues("Content-Disposition").Single(), StringComparison.OrdinalIgnoreCase);
        var data = await stored.Content.ReadAsByteArrayAsync();
        ServerFixture.AssertValid("xlsx", data);
        using (var book = new XLWorkbook(new MemoryStream(data)))
        {
            Assert.Equal(2401, book.Worksheet("Umsatz").Cell("B3").CachedValue.GetNumber());
        }

        Assert.Equal(HttpStatusCode.NotFound, (await SendAsync(http, other, $"api/v1/files/{id}/content")).StatusCode);
        foreach (var reference in new[] { id, "Übersicht März.xlsx" })
        {
            (isError, text) = await CallAsync(admin, "read_xlsx", new { file = reference });
            Assert.False(isError, text);
            Assert.Contains("=SUM(B2:B2)*2 → 2401", text, StringComparison.Ordinal);

            (isError, text) = await CallAsync(other, "read_xlsx", new { file = reference });
            Assert.True(isError, text);
            Assert.Contains("No file", text, StringComparison.Ordinal);
        }

        // Das Schaubild besteht nur aus Text. Ohne Schriften auf dem Server wäre es leer, und der Server würde es ablehnen.
        const string Drawing = "```svg\n<svg viewBox=\"0 0 200 50\"><text y=\"40\" font-family=\"Arial\" font-size=\"40\">Größe</text></svg>\n```";
        (isError, text) = await CallAsync(admin, "create_docx", new { filename = "Brief", template = "Geschäftsbrief", content = $"Größe: **10 €**\n\n{Drawing}" });
        Assert.False(isError, text);
        var letter = (string)JsonNode.Parse(text)!["file_id"]!;
        (isError, text) = await CallAsync(admin, "read_docx", new { file = letter });
        Assert.False(isError, text);
        Assert.Contains("Größe: **10 €**", text, StringComparison.Ordinal);
        Assert.Contains("[image: Diagramm", text, StringComparison.Ordinal);
        var seen = await InvokeAsync(admin, "view_images", new { file = letter });
        Assert.Contains(seen.Content, item => item is EmbeddedResourceBlock { Resource: BlobResourceContents { MimeType: "image/png" } });

        // Auf der Folie steht nur schwarzer Text auf Weiß. Auch hier wäre ohne Schriften nichts zu sehen.
        (isError, text) = await CallAsync(admin, "create_pptx", new { filename = "Folien", slides = new[] { new { title = "Größe", content = "- Punkt" } } });
        Assert.False(isError, text);
        seen = await InvokeAsync(admin, "view_slides", new { file = (string)JsonNode.Parse(text)!["file_id"]! });
        var slide = (BlobResourceContents)seen.Content.OfType<EmbeddedResourceBlock>().Single().Resource;
        using var bitmap = SKBitmap.Decode(slide.DecodedData.ToArray());
        Assert.InRange(bitmap.Pixels.Count(color => color != SKColors.White), 1000, 100_000);
        // Die Schriften neuer Dateien gibt es auf dem Server, unter Linux als freie Schriften mit denselben Maßen.
        Assert.DoesNotContain(seen.Content.OfType<TextContentBlock>(), block => block.Text.Contains("Fonts not installed", StringComparison.Ordinal));

        (isError, text) = await CallAsync("abgelaufen", "list_templates", new { });
        Assert.True(isError, text);
    }

    private static async Task<string> TokenAsync(HttpResponseMessage response)
    {
        var text = await response.Content.ReadAsStringAsync();
        Assert.True(response.IsSuccessStatusCode, text);
        return (string)JsonNode.Parse(text)!["token"]!;
    }

    private static async Task<HttpResponseMessage> SendAsync(HttpClient http, string token, string path, HttpContent? content = null)
    {
        using var request = new HttpRequestMessage(content is null ? HttpMethod.Get : HttpMethod.Post, path) { Content = content };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        return await http.SendAsync(request);
    }

    private static async Task<(bool IsError, string Text)> CallAsync(string token, string tool, object arguments)
    {
        var result = await InvokeAsync(token, tool, arguments);
        return (result.IsError ?? false, Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
    }

    private static async Task<CallToolResult> InvokeAsync(string token, string tool, object arguments)
    {
        await using var client = await McpClient.CreateAsync(new HttpClientTransport(new HttpClientTransportOptions
        {
            Endpoint = new Uri(Server!),
            TransportMode = HttpTransportMode.StreamableHttp,
            AdditionalHeaders = new Dictionary<string, string> { ["Authorization"] = $"Bearer {token}" },
        }));
        var given = JsonSerializer.SerializeToElement(arguments).EnumerateObject().ToDictionary(entry => entry.Name, entry => (object?)entry.Value);
        return await client.CallToolAsync(tool, given);
    }
}

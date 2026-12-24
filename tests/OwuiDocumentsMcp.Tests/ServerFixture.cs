using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.OpenWebUi;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Der ganze Server mit nachgebildetem Open WebUI. Die Tests rufen ihn wie Open WebUI über MCP auf.</summary>
public sealed class ServerFixture : WebApplicationFactory<Program>
{
    internal FakeOpenWebUi OpenWebUi { get; } = new();

    internal Dictionary<string, string?> Settings { get; init; } = [];

    /// <summary>Die Beispielvorlagen des Repos.</summary>
    internal static string Examples { get; } = FindExamples();

    private static string FindExamples()
    {
        var folder = new DirectoryInfo(AppContext.BaseDirectory);
        while (!File.Exists(Path.Combine(folder.FullName, "OwuiDocumentsMcp.slnx")))
        {
            folder = folder.Parent ?? throw new InvalidOperationException("Das Repo ist nicht zu finden.");
        }

        return Path.Combine(folder.FullName, "templates");
    }

    protected override void ConfigureWebHost(IWebHostBuilder builder)
    {
        builder.UseEnvironment("Testing");
        builder.UseSetting("Documents:OpenWebUiUrl", "http://owui.test/");
        builder.UseSetting("Documents:TemplatesDirectory", Examples);
        foreach (var (key, value) in Settings)
        {
            builder.UseSetting(key, value);
        }

        builder.ConfigureTestServices(services => services.AddSingleton(provider => new OpenWebUiClient(
            new HttpClient(OpenWebUi),
            provider.GetRequiredService<IOptions<DocumentsOptions>>(),
            provider.GetRequiredService<IMemoryCache>(),
            provider.GetRequiredService<ILogger<OpenWebUiClient>>())));
    }

    internal async Task<McpClient> ConnectAsync(string? token = "token-a")
    {
        var http = CreateClient();
        if (token is not null)
        {
            http.DefaultRequestHeaders.Authorization = new("Bearer", token);
        }

        return await McpClient.CreateAsync(new HttpClientTransport(
            new HttpClientTransportOptions { Endpoint = new Uri(http.BaseAddress!, "/mcp"), TransportMode = HttpTransportMode.StreamableHttp }, http));
    }

    internal async Task<(bool IsError, string Text)> CallAsync(string tool, object arguments, string? token = "token-a")
    {
        var result = await InvokeAsync(tool, arguments, token);
        return (result.IsError ?? false, Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
    }

    internal async Task<CallToolResult> InvokeAsync(string tool, object arguments, string? token = "token-a")
    {
        await using var client = await ConnectAsync(token);
        var given = JsonSerializer.SerializeToElement(arguments).EnumerateObject().ToDictionary(entry => entry.Name, entry => (object?)entry.Value);
        return await client.CallToolAsync(tool, given);
    }

    /// <summary>Ruft ein Werkzeug auf, das gelingen muss.</summary>
    internal async Task<string> ReadAsync(string tool, object arguments)
    {
        var (isError, text) = await CallAsync(tool, arguments);
        Assert.False(isError, text);
        return text;
    }

    /// <summary>Ruft ein Werkzeug auf, das den Aufruf mit einer hilfreichen Meldung ablehnen muss.</summary>
    internal async Task RefuseAsync(string tool, object arguments, string hint)
    {
        var (isError, text) = await CallAsync(tool, arguments);
        Assert.True(isError, text);
        Assert.Contains(hint, text, StringComparison.Ordinal);
    }

    /// <summary>Erstellt eine Datei und prüft sie gegen das Schema von Office.</summary>
    internal async Task<(JsonNode Answer, byte[] Data)> CreateAsync(string tool, object arguments)
    {
        var answer = JsonNode.Parse(await ReadAsync(tool, arguments))!;
        var data = OpenWebUi.Files[(string)answer["file_id"]!].Data;
        AssertValid(tool["create_".Length..], data);
        return (answer, data);
    }

    internal static void AssertValid(string kind, byte[] data)
    {
        var stream = new MemoryStream(data);
        using OpenXmlPackage package = kind switch
        {
            "docx" => WordprocessingDocument.Open(stream, false),
            "xlsx" => SpreadsheetDocument.Open(stream, false),
            _ => PresentationDocument.Open(stream, false),
        };
        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package);
        Assert.Equal([], errors.Select(error => $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}"));
    }

    /// <summary>Ein PNG mit dieser Größe. Der Server liest nur den Kopf.</summary>
    internal static byte[] Picture(int width, int height)
    {
        byte[] data = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, .. "IHDR"u8, .. new byte[17], 0, 0, 0, 0, .. "IDAT"u8, 0, 0, 0, 0];
        System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(data.AsSpan(16), width);
        System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(data.AsSpan(20), height);
        return data;
    }

    /// <summary>Ein Word-Dokument mit diesem Inhalt von w:body.</summary>
    internal static byte[] Word(string body, Action<Package>? change = null)
    {
        var package = Package.Load(Office.Resource.Read("blank.docx"));
        var node = package.Tree("word/document.xml").Element(Ns.W + "body")!;
        var content = XElement.Parse($"<x xmlns:w=\"{Ns.W}\" xmlns:r=\"{Ns.R}\">{body}</x>", LoadOptions.PreserveWhitespace);
        node.AddFirst(content.Elements());
        change?.Invoke(package);
        return package.Save();
    }
}

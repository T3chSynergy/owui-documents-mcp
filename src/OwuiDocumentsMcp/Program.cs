using System.Globalization;
using System.Reflection;
using System.Runtime.Versioning;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Logging.EventLog;
using Microsoft.Extensions.Options;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OwuiDocumentsMcp;
using OwuiDocumentsMcp.OpenWebUi;
using OwuiDocumentsMcp.Templates;
using OwuiDocumentsMcp.Tools;

// In Dateien und Antworten stehen Zahlen immer mit Punkt, auch auf einem deutsch eingestellten Server.
CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

var builder = WebApplication.CreateBuilder(args);
var version = Assembly.GetExecutingAssembly().GetName().Version!.ToString(3);

if (OperatingSystem.IsWindows() && builder.Environment.IsProduction())
{
    LogToOwnSource(builder.Services);
}

builder.Services.AddOptions<DocumentsOptions>().BindConfiguration(DocumentsOptions.Section).ValidateDataAnnotations().ValidateOnStart();
builder.Services.AddHttpContextAccessor();
builder.Services.AddMemoryCache();
builder.Services.AddSingleton<TemplateStore>();
builder.Services.AddSingleton<DocumentTools>();
builder.Services.AddSingleton(services => new OpenWebUiClient(
    new HttpClient(new SocketsHttpHandler
    {
        ConnectTimeout = TimeSpan.FromSeconds(15),
        PooledConnectionLifetime = TimeSpan.FromMinutes(5),
        // Bei einer Weiterleitung ginge das Token verloren. Die Meldung im Protokoll nennt die richtige Adresse.
        AllowAutoRedirect = false,
        UseCookies = false,
        UseProxy = services.GetRequiredService<IOptions<DocumentsOptions>>().Value.UseProxy,
    })
    {
        Timeout = TimeSpan.FromMinutes(2),
    },
    services.GetRequiredService<IOptions<DocumentsOptions>>(),
    services.GetRequiredService<IMemoryCache>(),
    services.GetRequiredService<ILogger<OpenWebUiClient>>()));

// Ohne Sitzungen im Server: Jede Anfrage trägt ihr eigenes Token, und ein Neustart des App-Pools stört niemanden.
builder.Services.AddMcpServer().WithHttpTransport(options => options.Stateless = true);
builder.Services.AddOptions<McpServerOptions>().Configure<DocumentTools>((options, tools) =>
{
    options.ServerInfo = new Implementation { Name = "owui-documents", Title = "Office documents", Version = version };
    options.ServerInstructions = DocumentTools.Instructions;
    options.ToolCollection = [.. tools.All()];
});

var app = builder.Build();

app.MapMcp("/mcp");
app.MapGet("/", (HttpRequest request) =>
    Results.Text($"owui-documents-mcp {version} läuft.\nAdresse für Open WebUI: {request.Scheme}://{request.Host}{request.PathBase}/mcp\n"));
app.MapGet("/health", () => Results.Json(new { status = "ok", version }));

// Prüft zusätzlich Vorlagenordner und Verbindung zu Open WebUI. Das Installationsskript ruft diese Adresse auf.
app.MapGet("/health/ready", async (OpenWebUiClient openWebUi, TemplateStore templates, IMemoryCache cache, CancellationToken cancel) =>
{
    var openWebUiVersion = await cache.GetOrCreateAsync("version", entry =>
    {
        entry.AbsoluteExpirationRelativeToNow = TimeSpan.FromSeconds(10);
        return openWebUi.VersionAsync(cancel);
    });
    int? count;
    try
    {
        count = Directory.Exists(templates.Folder) ? templates.All().Count : null;
    }
    catch (DocumentException)
    {
        count = null;
    }

    var isReady = openWebUiVersion is not null && count is not null;
    return Results.Json(
        new { status = isReady ? "ok" : "problem", version, openWebUi = openWebUiVersion, templates = count },
        statusCode: isReady ? StatusCodes.Status200OK : StatusCodes.Status503ServiceUnavailable);
});

app.Run();

/// <summary>Öffentlich für WebApplicationFactory in den Tests.</summary>
public partial class Program
{
    /// <summary>
    /// Warnungen und Fehler stehen im Ereignisprotokoll unter eigenem Namen. Die Quelle legt das Installationsskript an.
    /// Jede Meldung braucht eine feste Nummer bis 65535. Mit den Nummern, die der Compiler sonst vergibt, bleibt sie dort leer.
    /// </summary>
    [SupportedOSPlatform("windows")]
    private static void LogToOwnSource(IServiceCollection services) =>
        services.Configure<EventLogSettings>(settings => settings.SourceName = "owui-documents-mcp");
}

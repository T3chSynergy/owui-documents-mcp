using System.Diagnostics;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OwuiDocumentsMcp.Images;

namespace OwuiDocumentsMcp.Tools;

/// <summary>Antwort eines Werkzeugs: Text und Bilder, die sich das Modell ansieht.</summary>
internal sealed record Reply(string Text, IReadOnlyList<Picture> Pictures)
{
    public static implicit operator Reply(string text) => new(text, []);
}

/// <summary>
/// Ein Werkzeug für das Sprachmodell. Erwartete Probleme gehen als Text an das Modell, damit es den Aufruf korrigieren
/// kann. Alles andere steht nur im Protokoll des Servers.
/// </summary>
internal sealed partial class DocumentTool<TInput>(
    string name, string title, string description, IHttpContextAccessor http, ILogger log, Func<TInput, string?, CancellationToken, Task<Reply>> run) : McpServerTool
{
    public override Tool ProtocolTool { get; } = new()
    {
        Name = name,
        Title = title,
        Description = description,
        InputSchema = Arguments.Schema<TInput>(),
        Annotations = new ToolAnnotations
        {
            ReadOnlyHint = !name.StartsWith("create_", StringComparison.Ordinal),
            DestructiveHint = false,
            OpenWorldHint = false,
        },
    };

    public override IReadOnlyList<object> Metadata => [];

    public override async ValueTask<CallToolResult> InvokeAsync(RequestContext<CallToolRequestParams> request, CancellationToken cancellationToken = default)
    {
        var clock = Stopwatch.StartNew();
        try
        {
            var input = Arguments.Bind<TInput>(request.Params?.Arguments);
            var reply = await run(input, http.HttpContext?.Request.Headers.Authorization, cancellationToken);
            LogDone(name, clock.ElapsedMilliseconds);
            return Answer(reply, isError: false);
        }
        catch (DocumentException problem)
        {
            LogProblem(name, clock.ElapsedMilliseconds, problem.Message);
            return Answer(problem.Message, isError: true);
        }
        catch (Exception error) when (error is not OperationCanceledException || !cancellationToken.IsCancellationRequested)
        {
            LogFailed(error, name);
            return Answer(
                "The documents server failed with an unexpected error. Try a simpler request or another part of the file. "
                + "An admin finds the details in the server log.",
                isError: true);
        }
    }

    private static CallToolResult Answer(Reply reply, bool isError) => new()
    {
        Content =
        [
            new TextContentBlock { Text = reply.Text },
            // Als eingebettete Datei gibt Open WebUI ein Bild nur dem Modell. Als Bildinhalt stünde es auch im Chat.
            .. reply.Pictures.Select(picture => new EmbeddedResourceBlock
            {
                Resource = BlobResourceContents.FromBytes(picture.Data, $"image://document/{Uri.EscapeDataString(picture.Name)}", picture.MimeType),
            }),
        ],
        IsError = isError,
    };

    [LoggerMessage(1000, LogLevel.Information, "{Tool}: fertig nach {Milliseconds} ms")]
    private partial void LogDone(string tool, long milliseconds);

    [LoggerMessage(1001, LogLevel.Information, "{Tool}: abgelehnt nach {Milliseconds} ms: {Problem}")]
    private partial void LogProblem(string tool, long milliseconds, string problem);

    [LoggerMessage(2006, LogLevel.Error, "{Tool}: unerwarteter Fehler")]
    private partial void LogFailed(Exception error, string tool);
}

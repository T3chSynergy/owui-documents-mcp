using System.Collections.Concurrent;
using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Die Datei-Schnittstelle von Open WebUI 0.14 mit zwei Personen, die nur ihre eigenen Dateien sehen.</summary>
internal sealed partial class FakeOpenWebUi : HttpMessageHandler
{
    private static readonly Dictionary<string, string> Users = new() { ["Bearer token-a"] = "a", ["Bearer token-b"] = "b" };

    public ConcurrentDictionary<string, (string Owner, string Name, byte[] Data, long Created)> Files { get; } = [];

    public ConcurrentQueue<string> Requests { get; } = [];

    /// <summary>Legt eine Datei ab, auf Wunsch mit dem Zeitpunkt, zu dem sie hochgeladen wurde.</summary>
    public string Put(string owner, string name, byte[] data, DateTimeOffset? uploaded = null)
    {
        var id = Guid.NewGuid().ToString();
        Files[id] = (owner, name, data, (uploaded ?? new DateTimeOffset(2026, 1, 1, 8, 0, 0, TimeSpan.Zero)).ToUnixTimeSeconds());
        return id;
    }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var (path, query) = (request.RequestUri!.AbsolutePath, HttpUtility.ParseQueryString(request.RequestUri.Query));
        Requests.Enqueue($"{request.Method} {path}");
        if (path == "/api/version")
        {
            return Json(new { version = "0.14.3" });
        }

        if (!Users.TryGetValue(request.Headers.TryGetValues("Authorization", out var sent) ? sent.Single() : "", out var user))
        {
            return Json(new { detail = "Invalid token" }, HttpStatusCode.Unauthorized);
        }

        if (path == "/api/v1/files/user/count")
        {
            return Json(1);
        }

        if (path == "/api/v1/files/user/search")
        {
            var wanted = query["filename"]!.Trim('*');
            return Json(Files.Where(file => file.Value.Owner == user && file.Value.Name.Contains(wanted, StringComparison.OrdinalIgnoreCase))
                .Select(file => new { id = file.Key, filename = file.Value.Name, meta = new { name = file.Value.Name }, created_at = file.Value.Created }));
        }

        if (path == "/api/v1/files/" && request.Method == HttpMethod.Post)
        {
            // Latin1 bildet jedes Byte auf ein Zeichen ab, so bleibt der Inhalt der Datei unverändert.
            var body = Encoding.Latin1.GetString(await request.Content!.ReadAsByteArrayAsync(cancellationToken));
            Assert.Contains("name=\"metadata\"", body, StringComparison.Ordinal);
            var match = Upload().Match(body);
            var name = Encoding.UTF8.GetString(Encoding.Latin1.GetBytes(match.Groups[1].Value));
            return Json(new { id = Put(user, name, Encoding.Latin1.GetBytes(match.Groups[2].Value)) });
        }

        if (Content().Match(path) is { Success: true } wantedFile && Files.TryGetValue(wantedFile.Groups[1].Value, out var file) && file.Owner == user)
        {
            var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(file.Data) };
            response.Content.Headers.TryAddWithoutValidation("Content-Disposition", $"attachment; filename*=UTF-8''{Uri.EscapeDataString(file.Name)}");
            return response;
        }

        return Json(new { detail = "not found" }, HttpStatusCode.NotFound);
    }

    private static HttpResponseMessage Json<T>(T value, HttpStatusCode status = HttpStatusCode.OK) => new(status) { Content = JsonContent.Create(value) };

    [GeneratedRegex("name=\"file\"; filename=\"([^\"]+)\"\r\n\r\n(.*?)\r\n--", RegexOptions.Singleline)]
    private static partial Regex Upload();

    [GeneratedRegex("^/api/v1/files/([^/]+)/content$")]
    private static partial Regex Content();
}

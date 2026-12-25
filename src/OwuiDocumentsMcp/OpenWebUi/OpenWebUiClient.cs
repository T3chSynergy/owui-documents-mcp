using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Options;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.OpenWebUi;

internal sealed record RemoteFile(string Id, string Name, byte[] Data);

/// <summary>
/// Der kleine Teil der Datei-Schnittstelle von Open WebUI, den dieser Server braucht. Jeder Aufruf trägt das Token der
/// Person im Chat. Welche Dateien sie sieht, entscheidet also Open WebUI.
/// </summary>
internal sealed partial class OpenWebUiClient(HttpClient http, IOptions<DocumentsOptions> options, IMemoryCache cache, ILogger<OpenWebUiClient> log)
{
    private static readonly TimeSpan VerifiedFor = TimeSpan.FromSeconds(60);

    private readonly DocumentsOptions _options = options.Value;

    /// <summary>Die Datei-ID in einer bloßen ID, in /api/v1/files/&lt;id&gt;/content oder in einem Link darauf.</summary>
    public static string? FileIdIn(string reference)
    {
        var match = FileId().Match(reference.Trim());
        return match.Success ? match.Groups[1].Value : null;
    }

    /// <summary>
    /// Prüft das Token, bevor der Server etwas preisgibt oder rechnet, z. B. Vorlagen. Das Ergebnis gilt eine Minute.
    /// </summary>
    public async Task<string> AuthenticateAsync(string? authorization, CancellationToken cancel)
    {
        if (!AuthenticationHeaderValue.TryParse(authorization, out var header)
            || !"Bearer".Equals(header.Scheme, StringComparison.OrdinalIgnoreCase) || string.IsNullOrWhiteSpace(header.Parameter))
        {
            throw new DocumentException(
                "No credentials arrived. An admin must open the connector in Open WebUI (Settings > Integrations > Connectors) "
                + "and set Authentication to 'Session'.");
        }

        var token = header.Parameter.Trim();
        var key = "token:" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(token)));
        if (!cache.TryGetValue(key, out _))
        {
            using var response = await SendAsync(HttpMethod.Get, "api/v1/files/user/count", token, null, cancel);
            await CheckAsync(response, "check your session", cancel);
            cache.Set(key, true, VerifiedFor);
        }

        return token;
    }

    public async Task<RemoteFile> DownloadAsync(string token, string id, CancellationToken cancel)
    {
        using var response = await SendAsync(HttpMethod.Get, $"api/v1/files/{id}/content", token, null, cancel);
        if (response.StatusCode == HttpStatusCode.NotFound)
        {
            throw new DocumentException(
                $"No file with id {id} is available to this user. Use the id from the attached_files block or from an earlier tool result.");
        }

        await CheckAsync(response, "load the file", cancel);
        using var buffer = new MemoryStream();
        try
        {
            await using var stream = await response.Content.ReadAsStreamAsync(cancel);
            var block = new byte[81_920];
            int count;
            while ((count = await stream.ReadAsync(block, cancel)) > 0)
            {
                if (buffer.Length + count > _options.MaxFileBytes)
                {
                    throw new DocumentException($"The file is larger than the limit of {_options.MaxFileMegabytes} MB.");
                }

                buffer.Write(block, 0, count);
            }
        }
        catch (Exception error) when (error is HttpRequestException or IOException)
        {
            throw new DocumentException("Loading the file from Open WebUI failed. Try again.", error);
        }

        return new RemoteFile(id, NameIn(response), buffer.ToArray());
    }

    private static string NameIn(HttpResponseMessage response)
    {
        var disposition = response.Content.Headers.TryGetValues("Content-Disposition", out var values) ? string.Join(';', values) : "";
        var encoded = EncodedName().Match(disposition);
        var plain = PlainName().Match(disposition);
        return encoded.Success ? Uri.UnescapeDataString(encoded.Groups[1].Value.Trim())
            : plain.Success ? plain.Groups[1].Value.Trim()
            : "The file";
    }

    /// <summary>Findet eine eigene Datei der Person über den Namen. Manche Modelle schicken ihn statt der ID.</summary>
    public async Task<string> FindByNameAsync(string token, string name, CancellationToken cancel)
    {
        var wanted = name.Trim();
        // Der Name wird Teil eines Suchmusters, eigene Platzhalterzeichen darin fallen deshalb weg.
        var pattern = Uri.EscapeDataString($"*{wanted.Replace("*", "", StringComparison.Ordinal).Replace("?", "", StringComparison.Ordinal)}*");
        using var response = await SendAsync(HttpMethod.Get, $"api/v1/files/user/search?filename={pattern}&limit=50", token, null, cancel);
        await CheckAsync(response, "search your files", cancel);
        using var json = await JsonAsync(response, cancel);
        var found = new List<(string Id, string Name, long Created)>();
        if (json.RootElement.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in json.RootElement.EnumerateArray())
            {
                var title = item.TryGetProperty("meta", out var meta) ? TextIn(meta, "name") : null;
                var created = item.TryGetProperty("created_at", out var time) && time.TryGetInt64(out var seconds) ? seconds : 0;
                found.Add((TextIn(item, "id") ?? "", title ?? TextIn(item, "filename") ?? "", created));
            }
        }

        var exact = found.Where(file => file.Name.Equals(wanted, StringComparison.OrdinalIgnoreCase)).ToList();
        var matches = exact.Count > 0 ? exact : [.. found.Where(file => OfficeFile.HasOfficeName(file.Name))];
        return matches.Count switch
        {
            1 => matches[0].Id,
            0 => throw new DocumentException(
                $"No file named '{wanted}' found. Pass the file id from the attached_files block or from an earlier tool result."),
            // Wer eine Datei mehrmals hochlädt, hat mehrere mit demselben Namen. Welche gemeint ist, weiß nur der Chat.
            _ => throw new DocumentException(
                $"Several files match '{wanted}'. Pass the file id instead of the name. The attached_files block and earlier tool results have the ids of the files in this chat. "
                + $"Your files with this name, newest first:\n{string.Join('\n', matches.OrderByDescending(file => file.Created).Take(10).Select(file => $"- {file.Name}{Uploaded(file.Created)}: {file.Id}"))}"),
        };
    }

    private static string Uploaded(long seconds) =>
        seconds > 0 ? $", uploaded {DateTimeOffset.FromUnixTimeSeconds(seconds).ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)} UTC" : "";

    public async Task<string> UploadAsync(string token, string name, byte[] data, string mimeType, CancellationToken cancel)
    {
        var file = new ByteArrayContent(data);
        file.Headers.ContentType = new MediaTypeHeaderValue(mimeType);
        // Der Dateiname geht wie bei Browsern als UTF-8 über die Leitung. Die Kodierung, die .NET sonst für Umlaute
        // wählt, versteht Open WebUI nicht.
        file.Headers.TryAddWithoutValidation("Content-Disposition", $"form-data; name=\"file\"; filename=\"{name}\"");
        var metadata = new StringContent("""{"source":"owui-documents-mcp"}""");
        metadata.Headers.TryAddWithoutValidation("Content-Disposition", "form-data; name=\"metadata\"");
        metadata.Headers.ContentType = null;
        using var form = new MultipartFormDataContent { HeaderEncodingSelector = (_, _) => Encoding.UTF8 };
        form.Add(metadata);
        form.Add(file);

        var process = _options.ProcessUploads ? "true" : "false";
        using var response = await SendAsync(HttpMethod.Post, $"api/v1/files/?process={process}", token, form, cancel);
        await CheckAsync(response, "store the new file", cancel);
        using var json = await JsonAsync(response, cancel);
        return TextIn(json.RootElement, "id") ?? throw new DocumentException("Open WebUI did not return the id of the new file.");
    }

    public string Link(string id) => $"{_options.PublicUrl.TrimEnd('/')}/api/v1/files/{id}/content";

    /// <summary>Version von Open WebUI oder null, wenn es nicht antwortet. Für die Prüfung nach der Installation.</summary>
    public async Task<string?> VersionAsync(CancellationToken cancel)
    {
        try
        {
            using var response = await SendAsync(HttpMethod.Get, "api/version", null, null, cancel);
            await CheckAsync(response, "report its version", cancel);
            using var json = await JsonAsync(response, cancel);
            return TextIn(json.RootElement, "version");
        }
        catch (DocumentException)
        {
            return null;
        }
    }

    private async Task<HttpResponseMessage> SendAsync(HttpMethod method, string path, string? token, HttpContent? content, CancellationToken cancel)
    {
        using var request = new HttpRequestMessage(method, new Uri(new Uri(_options.OpenWebUiUrl.TrimEnd('/') + "/"), path)) { Content = content };
        if (token is not null)
        {
            // Ohne Prüfung, damit ein ungewöhnliches Zeichen im Token zu einer Ablehnung durch Open WebUI führt.
            request.Headers.TryAddWithoutValidation("Authorization", $"Bearer {token}");
        }

        try
        {
            return await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, cancel);
        }
        catch (Exception error) when (error is HttpRequestException || (error is TaskCanceledException && !cancel.IsCancellationRequested))
        {
            LogUnreachable(error, _options.OpenWebUiUrl);
            throw new DocumentException(
                "Open WebUI is not reachable from the documents server. An admin should check Documents:OpenWebUiUrl and the server log.", error);
        }
    }

    private async Task CheckAsync(HttpResponseMessage response, string action, CancellationToken cancel)
    {
        if (response.IsSuccessStatusCode)
        {
            return;
        }

        if (response.StatusCode == HttpStatusCode.Unauthorized)
        {
            throw new DocumentException(
                "Open WebUI rejected the session. It may have expired during a long answer: ask the user to send the message again. "
                + "If it always fails, an admin should set the connector's Authentication to 'Session'.");
        }

        LogRefused((int)response.StatusCode, action, response.Headers.Location);
        string? detail = null;
        try
        {
            using var json = await JsonAsync(response, cancel);
            detail = TextIn(json.RootElement, "detail");
        }
        catch (DocumentException)
        {
            // Die Antwort kommt nicht von Open WebUI selbst, z. B. von einem Proxy.
        }

        throw new DocumentException($"Open WebUI could not {action}: {detail ?? $"HTTP {(int)response.StatusCode}"}");
    }

    private static async Task<JsonDocument> JsonAsync(HttpResponseMessage response, CancellationToken cancel)
    {
        try
        {
            return await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(cancel), cancellationToken: cancel);
        }
        catch (Exception error) when (error is JsonException or HttpRequestException or IOException)
        {
            throw new DocumentException("Open WebUI sent an unexpected answer. An admin should check Documents:OpenWebUiUrl.", error);
        }
    }

    private static string? TextIn(JsonElement json, string name) =>
        json.ValueKind == JsonValueKind.Object && json.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    [LoggerMessage(2001, LogLevel.Error, "Open WebUI unter {Url} ist nicht erreichbar")]
    private partial void LogUnreachable(Exception error, string url);

    [LoggerMessage(2002, LogLevel.Warning, "Open WebUI antwortete mit HTTP {Status} ({Action}). Weiterleitung nach: {Location}")]
    private partial void LogRefused(int status, string action, Uri? location);

    [GeneratedRegex(@"^(?:.*/files/)?([0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12})(?:[/?].*)?$")]
    private static partial Regex FileId();

    [GeneratedRegex(@"filename\*=UTF-8''([^;]+)", RegexOptions.IgnoreCase)]
    private static partial Regex EncodedName();

    [GeneratedRegex(@"filename=""?([^"";]+)""?", RegexOptions.IgnoreCase)]
    private static partial Regex PlainName();
}

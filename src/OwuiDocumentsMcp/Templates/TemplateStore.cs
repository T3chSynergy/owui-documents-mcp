using System.Collections.Concurrent;
using System.Text;
using Microsoft.Extensions.Options;
using OwuiDocumentsMcp.Office;
using YamlDotNet.Core;
using YamlDotNet.Serialization;

namespace OwuiDocumentsMcp.Templates;

/// <summary>
/// Vorlagen, die ein Administrator in einen Ordner auf dem Server legt. Jede Office-Datei ist eine Vorlage. Eine
/// YAML-Datei mit gleichem Namen daneben kann sie beschreiben:
/// <code>
/// title: Angebot
/// description: Angebot mit Positionstabelle, für Neukunden
/// usage: Nettopreise eintragen, die Summen rechnet die Vorlage.
/// keep_content: true
/// placeholders:
///   kunde.name: Firmenname des Kunden
/// styles:
///   table: Firmentabelle
/// </code>
/// Der Ordner wird bei jedem Zugriff neu gelesen, Änderungen gelten also sofort.
/// </summary>
internal sealed partial class TemplateStore(IOptions<DocumentsOptions> options, IHostEnvironment environment, ILogger<TemplateStore> log)
{
    private static readonly Dictionary<string, OfficeKind> Kinds = new(StringComparer.OrdinalIgnoreCase)
    {
        [".docx"] = OfficeKind.Docx,
        [".dotx"] = OfficeKind.Docx,
        [".docm"] = OfficeKind.Docx,
        [".dotm"] = OfficeKind.Docx,
        [".xlsx"] = OfficeKind.Xlsx,
        [".xltx"] = OfficeKind.Xlsx,
        [".xlsm"] = OfficeKind.Xlsx,
        [".xltm"] = OfficeKind.Xlsx,
        [".pptx"] = OfficeKind.Pptx,
        [".potx"] = OfficeKind.Pptx,
        [".pptm"] = OfficeKind.Pptx,
        [".potm"] = OfficeKind.Pptx,
    };

    private readonly ConcurrentDictionary<string, bool> _reported = new();

    public string Folder { get; } = Path.GetFullPath(options.Value.TemplatesDirectory, environment.ContentRootPath);

    public IReadOnlyList<Template> All()
    {
        if (!Directory.Exists(Folder))
        {
            Report(Folder, "der Ordner fehlt oder ist für den App-Pool nicht lesbar");
            return [];
        }

        try
        {
            return [.. Files(new DirectoryInfo(Folder)).Select(Load)];
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            LogUnreadable(error, Folder);
            throw new DocumentException("The template folder of the documents server cannot be read. An admin should check the server log.", error);
        }
    }

    /// <summary>Sucht nach Dateiname, Pfad oder Titel, mit oder ohne Endung.</summary>
    public Template? Find(string wanted)
    {
        var key = wanted.Trim().Replace('\\', '/');
        if (key.Length == 0)
        {
            return null;
        }

        var all = All();
        Func<Template, string[]>[] steps =
        [
            template => [template.Name],
            template => [Path.GetFileName(template.Name), template.Title],
            template => [Path.GetFileNameWithoutExtension(template.Name), Path.ChangeExtension(template.Name, null)],
        ];
        foreach (var names in steps)
        {
            var matches = all.Where(template => names(template).Contains(key, StringComparer.OrdinalIgnoreCase)).ToList();
            if (matches.Count > 1)
            {
                throw new DocumentException(
                    $"Several templates match '{wanted}'. Pass one of these names: {string.Join(", ", matches.Select(template => template.Name))}");
            }

            if (matches.Count == 1)
            {
                return matches[0];
            }
        }

        return null;
    }

    private IEnumerable<FileInfo> Files(DirectoryInfo folder)
    {
        foreach (var entry in folder.EnumerateFileSystemInfos().OrderBy(entry => entry.Name, StringComparer.OrdinalIgnoreCase))
        {
            // Word und Excel legen neben geöffneten Dateien versteckte Sperrdateien (~$Name.docx) ab.
            if (entry.Name.StartsWith('.') || entry.Name.StartsWith("~$", StringComparison.Ordinal) || entry.Attributes.HasFlag(FileAttributes.Hidden))
            {
                continue;
            }

            if (entry.LinkTarget is not null)
            {
                Report(entry.FullName, "Verknüpfungen im Vorlagenordner werden nicht verfolgt");
            }
            else if (entry is DirectoryInfo inner)
            {
                foreach (var file in Files(inner))
                {
                    yield return file;
                }
            }
            else if (entry is FileInfo file && Kinds.ContainsKey(file.Extension))
            {
                yield return file;
            }
        }
    }

    private Template Load(FileInfo file)
    {
        var details = Details(file);
        string Text(string key) => string.Join(' ', (details.GetValueOrDefault(key) as string ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        Dictionary<string, string> Map(string key) =>
            details.GetValueOrDefault(key) is Dictionary<object, object?> map
                ? map.ToDictionary(entry => entry.Key.ToString() ?? "", entry => entry.Value?.ToString() ?? "")
                : [];

        return new Template(Path.GetRelativePath(Folder, file.FullName).Replace('\\', '/'), file.FullName, Kinds[file.Extension])
        {
            Title = Text("title"),
            Description = Text("description"),
            Usage = Text("usage"),
            KeepContent = Text("keep_content").ToLowerInvariant() switch
            {
                "true" or "yes" or "ja" => true,
                "false" or "no" or "nein" => false,
                _ => null,
            },
            Placeholders = Map("placeholders"),
            Styles = Map("styles"),
        };
    }

    private Dictionary<string, object?> Details(FileInfo file)
    {
        var path = new[] { ".yaml", ".yml" }.Select(extension => Path.ChangeExtension(file.FullName, extension)).FirstOrDefault(File.Exists);
        if (path is null)
        {
            return [];
        }

        try
        {
            return new DeserializerBuilder().Build().Deserialize<Dictionary<string, object?>?>(ReadText(path)) ?? [];
        }
        catch (Exception error) when (error is YamlException or IOException or UnauthorizedAccessException)
        {
            Report(path, $"nicht lesbar: {error.Message}");
            return [];
        }
    }

    /// <summary>UTF-8 oder, wie ältere Windows-Editoren speichern, die westeuropäische Codepage.</summary>
    private static string ReadText(string path)
    {
        var data = File.ReadAllBytes(path);
        try
        {
            using var reader = new StreamReader(new MemoryStream(data), new UTF8Encoding(false, throwOnInvalidBytes: true));
            return reader.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            return Encoding.Latin1.GetString(data);
        }
    }

    /// <summary>Meldet jedes Problem nur einmal, weil der Ordner ständig neu gelesen wird.</summary>
    private void Report(string path, string problem)
    {
        if (_reported.TryAdd($"{path}|{problem}", true))
        {
            LogProblem(path, problem);
        }
    }

    [LoggerMessage(2003, LogLevel.Warning, "Vorlagen: {Path}: {Problem}")]
    private partial void LogProblem(string path, string problem);

    [LoggerMessage(2004, LogLevel.Error, "Der Vorlagenordner {Folder} ist nicht lesbar")]
    private partial void LogUnreadable(Exception error, string folder);
}

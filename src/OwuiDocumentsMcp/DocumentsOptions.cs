using System.ComponentModel.DataAnnotations;

namespace OwuiDocumentsMcp;

/// <summary>Einstellungen aus dem Abschnitt "Documents" in appsettings.json oder appsettings.Production.json.</summary>
public sealed class DocumentsOptions : IValidatableObject
{
    public const string Section = "Documents";

    /// <summary>Adresse, unter der dieser Server Open WebUI erreicht, z. B. https://openwebui.firma.local.</summary>
    public string OpenWebUiUrl { get; set; } = "";

    /// <summary>Adresse im Browser der Benutzer. Leer: Links ohne Host, die in Open WebUI selbst funktionieren.</summary>
    public string PublicUrl { get; set; } = "";

    /// <summary>Ordner mit den Vorlagen.</summary>
    public string TemplatesDirectory { get; set; } = "templates";

    /// <summary>Sprache neuer Dokumente für die Rechtschreibprüfung.</summary>
    public string Language { get; set; } = "de-DE";

    /// <summary>Name, unter dem Kommentare und Überarbeitungen in Word erscheinen.</summary>
    [Required, StringLength(100)]
    public string ReviewAuthor { get; set; } = "KI-Assistent";

    [Range(1, 1000)]
    public int MaxFileMegabytes { get; set; } = 50;

    /// <summary>Grenze für den Inhalt nach dem Entpacken, als Schutz vor präparierten Dateien.</summary>
    [Range(1, 1500)]
    public int MaxUnpackedMegabytes { get; set; } = 500;

    /// <summary>Längste Antwort eines Lesewerkzeugs in Zeichen.</summary>
    [Range(1000, 1_000_000)]
    public int MaxOutputCharacters { get; set; } = 40_000;

    /// <summary>Neue Dateien in Open WebUI auch für die Textsuche (RAG) aufbereiten.</summary>
    public bool ProcessUploads { get; set; }

    /// <summary>So viele Dokumente werden gleichzeitig bearbeitet, weitere warten.</summary>
    [Range(1, 64)]
    public int MaxParallelDocuments { get; set; } = 4;

    /// <summary>Open WebUI über den Proxy des Systems ansprechen. Im internen Netz ist das meist nicht nötig.</summary>
    public bool UseProxy { get; set; }

    public long MaxFileBytes => MaxFileMegabytes * 1024L * 1024L;

    public long MaxUnpackedBytes => MaxUnpackedMegabytes * 1024L * 1024L;

    public IEnumerable<ValidationResult> Validate(ValidationContext validationContext)
    {
        if (!IsHttp(OpenWebUiUrl))
        {
            yield return new ValidationResult(
                "Documents:OpenWebUiUrl fehlt oder ist keine http(s)-Adresse, z. B. https://openwebui.firma.local.");
        }

        if (PublicUrl.Length > 0 && !IsHttp(PublicUrl))
        {
            yield return new ValidationResult("Documents:PublicUrl ist keine http(s)-Adresse.");
        }

        if (string.IsNullOrWhiteSpace(TemplatesDirectory))
        {
            yield return new ValidationResult("Documents:TemplatesDirectory fehlt.");
        }
    }

    private static bool IsHttp(string value) =>
        Uri.TryCreate(value, UriKind.Absolute, out var uri) && (uri.Scheme is "http" or "https");
}

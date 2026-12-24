using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Templates;

/// <summary>Eine Vorlage aus dem Vorlagenordner mit den Angaben aus ihrer YAML-Datei.</summary>
internal sealed record Template(string Name, string Path, OfficeKind Kind)
{
    public string Title { get; init; } = "";

    public string Description { get; init; } = "";

    public string Usage { get; init; } = "";

    /// <summary>Ob der Inhalt der Vorlage bleibt. Ohne Angabe entscheidet, ob sie Platzhalter hat.</summary>
    public bool? KeepContent { get; init; }

    /// <summary>Platzhalter und ihre Bedeutung.</summary>
    public IReadOnlyDictionary<string, string> Placeholders { get; init; } = new Dictionary<string, string>();

    /// <summary>Eigene Formatvorlagen für Word, z. B. table: Firmentabelle.</summary>
    public IReadOnlyDictionary<string, string> Styles { get; init; } = new Dictionary<string, string>();
}

using System.Text;
using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Office;

internal enum OfficeKind
{
    Docx,
    Xlsx,
    Pptx,
}

internal static class OfficeKinds
{
    public static string Extension(this OfficeKind kind) => kind.ToString().ToLowerInvariant();

    public static string Title(this OfficeKind kind) => kind switch
    {
        OfficeKind.Docx => "Word document",
        OfficeKind.Xlsx => "Excel workbook",
        _ => "PowerPoint presentation",
    };

    public static string MimeType(this OfficeKind kind) => "application/vnd.openxmlformats-officedocument." + kind switch
    {
        OfficeKind.Docx => "wordprocessingml.document",
        OfficeKind.Xlsx => "spreadsheetml.sheet",
        _ => "presentationml.presentation",
    };
}

/// <summary>Eine geprüfte Office-Datei. Vorlagen (.dotx, .xltx, .potx) sind hier bereits normale Dateien.</summary>
internal sealed partial record OfficeFile(string Name, OfficeKind Kind, Package Package, bool HasMacros)
{
    private const int MaxCells = 2_000_000;

    private static readonly Dictionary<string, (OfficeKind Kind, bool HasMacros)> MainTypes = new()
    {
        [Plain(OfficeKind.Docx)] = (OfficeKind.Docx, false),
        [Plain(OfficeKind.Xlsx)] = (OfficeKind.Xlsx, false),
        [Plain(OfficeKind.Pptx)] = (OfficeKind.Pptx, false),
        ["application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"] = (OfficeKind.Docx, false),
        ["application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"] = (OfficeKind.Xlsx, false),
        ["application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"] = (OfficeKind.Pptx, false),
        ["application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"] = (OfficeKind.Pptx, false),
        ["application/vnd.ms-word.document.macroEnabled.main+xml"] = (OfficeKind.Docx, true),
        ["application/vnd.ms-word.template.macroEnabledTemplate.main+xml"] = (OfficeKind.Docx, true),
        ["application/vnd.ms-excel.sheet.macroEnabled.main+xml"] = (OfficeKind.Xlsx, true),
        ["application/vnd.ms-excel.template.macroEnabled.main+xml"] = (OfficeKind.Xlsx, true),
        ["application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"] = (OfficeKind.Pptx, true),
        ["application/vnd.ms-powerpoint.template.macroEnabled.main+xml"] = (OfficeKind.Pptx, true),
        ["application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml"] = (OfficeKind.Pptx, true),
    };

    /// <summary>Name des Hauptteils, z. B. word/document.xml.</summary>
    public string Main { get; } = Package.MainPart()!;

    private static string Plain(OfficeKind kind) => kind.MimeType() + ".main+xml";

    public static OfficeFile Open(string name, byte[] data, long maxUnpacked = 500L * 1024 * 1024)
    {
        if (data.AsSpan().StartsWith((ReadOnlySpan<byte>)[0xD0, 0xCF, 0x11, 0xE0]))
        {
            throw new DocumentException(data.AsSpan().IndexOf(Encoding.Unicode.GetBytes("EncryptedPackage")) >= 0
                ? $"{name} is password protected. Ask the user for a copy without a password."
                : $"{name} is in the old binary Office format. Ask the user to save it as .docx, .xlsx or .pptx.");
        }

        var package = Package.Load(data, maxUnpacked, name);
        var main = package.MainPart();
        if (main is null || package.ContentType(main) is not { } type || !MainTypes.TryGetValue(type, out var found))
        {
            throw new DocumentException($"{name} is not a Word, Excel or PowerPoint file (.docx, .xlsx, .pptx).");
        }

        var head = package.Read(main).AsSpan();
        if (head[..Math.Min(head.Length, 4096)].IndexOf("purl.oclc.org/ooxml"u8) >= 0)
        {
            throw new DocumentException(
                $"{name} uses the rare 'Strict Open XML' variant. Ask the user to save it as a normal Office file.");
        }

        if (found.Kind == OfficeKind.Xlsx && package.Count("<c ") > MaxCells)
        {
            throw new DocumentException(FormattableString.Invariant(
                $"{name} has more than {MaxCells:N0} cells. Ask the user for a smaller extract."));
        }

        package.SetContentType(main, Plain(found.Kind));
        return new OfficeFile(name, found.Kind, package, found.HasMacros);
    }

    /// <summary>Ein erlaubter Dateiname mit der passenden Endung.</summary>
    public static string OutputName(string name, OfficeKind kind) => OutputName(name, kind.Extension());

    public static string OutputName(string name, string extension)
    {
        var plain = OutputExtension().Replace(NotAllowed().Replace(name, " ").Trim(), "");
        plain = string.Join(' ', plain.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).Trim(' ', '.');
        plain = plain.Length > 120 ? plain[..120] : plain;
        return $"{(plain.Length > 0 ? plain : "document")}.{extension}";
    }

    public static bool HasOfficeName(string name) => OfficeExtension().IsMatch(name);

    [GeneratedRegex(@"\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx)$", RegexOptions.IgnoreCase)]
    private static partial Regex OfficeExtension();

    /// <summary>Ein Modell nennt beim PDF-Export oft schon den Namen mit Endung.</summary>
    [GeneratedRegex(@"\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx|pdf)$", RegexOptions.IgnoreCase)]
    private static partial Regex OutputExtension();

    [GeneratedRegex("[\\x00-\\x1f\\x7f<>:\"/\\\\|?*]+")]
    private static partial Regex NotAllowed();
}

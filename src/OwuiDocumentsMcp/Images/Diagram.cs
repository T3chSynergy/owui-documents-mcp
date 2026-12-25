using System.Text;
using System.Text.RegularExpressions;
using Mermaider;
using Mermaider.Models;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Images;

/// <summary>Zeichnet Diagramme, die das Modell als Mermaid oder SVG schreibt.</summary>
internal static partial class Diagram
{
    private static readonly RenderOptions Look = new()
    {
        Font = "Arial",
        // Schlicht wie in einem gedruckten Dokument, mit festen Farben statt CSS-Variablen.
        Gradient = false,
        Elevation = 0,
        ResolveColors = true,
    };

    // Zeitpläne beschriftet der Zeichner nur englisch.
    private static readonly Dictionary<string, string> Months = new()
    {
        ["Jan"] = "Jan",
        ["Feb"] = "Feb",
        ["Mar"] = "März",
        ["Apr"] = "Apr",
        ["May"] = "Mai",
        ["Jun"] = "Juni",
        ["Jul"] = "Juli",
        ["Aug"] = "Aug",
        ["Sep"] = "Sep",
        ["Oct"] = "Okt",
        ["Nov"] = "Nov",
        ["Dec"] = "Dez",
    };

    private static readonly Dictionary<string, string> States = new()
    {
        ["Done"] = "Fertig",
        ["Active"] = "Läuft",
        ["Critical"] = "Kritisch",
        ["Planned"] = "Geplant",
    };

    /// <summary>Sprachen von Codeblöcken, die als Bild ins Dokument gehören.</summary>
    public static bool Is(string? language) => language?.Trim().ToLowerInvariant() is "mermaid" or "svg";

    /// <summary>Ob ein Text Mermaid oder SVG ist und nicht die Kennung einer Datei.</summary>
    public static bool IsCode(string text) =>
        text.TrimStart() is ['<' or '`', ..] || text.Trim().Contains('\n', StringComparison.Ordinal) || text.Contains("--", StringComparison.Ordinal);

    /// <summary>
    /// Kleine Modelle schreiben ein Diagramm manchmal wie ein Bild: ![Titel](```mermaid … ```). Markdown kennt das nicht,
    /// der Code stünde als Text im Dokument. Daraus wird der Codeblock, der gemeint war, mit dem Titel als Beschreibung.
    /// </summary>
    public static string Unwrap(string markdown)
    {
        if (!markdown.Contains("](`", StringComparison.Ordinal))
        {
            return markdown;
        }

        try
        {
            return AsImage().Replace(markdown, match =>
                $"\n\n```{match.Groups[2].Value.ToLowerInvariant()} {match.Groups[1].Value.Replace("`", "", StringComparison.Ordinal).Trim()}\n{match.Groups[3].Value.Trim('\n')}\n```\n\n");
        }
        catch (RegexMatchTimeoutException)
        {
            return markdown; // Viele Anfänge ohne Ende: Der Text bleibt, wie er kam.
        }
    }

    /// <param name="source">Mermaid oder SVG.</param>
    /// <param name="language">Sprache des Dokuments, z. B. de-DE.</param>
    public static byte[] Draw(string source, string language)
    {
        var text = Fence().Replace(source.ReplaceLineEndings("\n"), "$1").Trim();
        return text.StartsWith('<') ? SvgImage.ToPng(Encoding.UTF8.GetBytes(text)) : FromMermaid(text, language.StartsWith("de", StringComparison.OrdinalIgnoreCase));
    }

    private static byte[] FromMermaid(string text, bool isGerman)
    {
        string svg;
        try
        {
            svg = MermaidRenderer.RenderSvg(FlowchartHeader().IsMatch(text) ? Simplify(text) : text, Look);
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            throw new DocumentException($"The Mermaid diagram cannot be drawn: {error.Message}", error);
        }

        if (isGerman && GanttHeader().IsMatch(text))
        {
            svg = AxisDate().Replace(svg, match =>
            {
                var month = Months[match.Groups[1].Value];
                return match.Groups[2].Length == 4 ? $">{month} {match.Groups[2].Value}<" : $">{match.Groups[2].Value}. {month}<";
            });
            svg = Legend().Replace(svg, match => $">{States[match.Groups[1].Value]}<");
        }

        return SvgImage.ToPng(Encoding.UTF8.GetBytes(svg));
    }

    /// <summary>Bringt übliche Schreibweisen von Ablaufdiagrammen, die der Zeichner nicht kennt, in eine gleichwertige Form.</summary>
    private static string Simplify(string text)
    {
        text = FlowchartHeader().Replace(text, match => $"{match.Groups[1].Value} {(match.Groups[2].Success ? match.Groups[2].Value : "TD")}\n", 1);
        text = Click().Replace(OnOwnLines(text), "");
        text = LabelAfterSpace().Replace(text, "$1|");
        // Kreise und Kreuze am Ende einer Linie werden zu Pfeilen.
        return LineEnd().Replace(text, match => (match.Groups[1].Success ? "<" : "") + match.Groups[2].Value + ">");
    }

    /// <summary>Mehrere Anweisungen in einer Zeile sind mit Semikolon getrennt. In Beschriftungen bleibt es stehen.</summary>
    private static string OnOwnLines(string text)
    {
        var result = new StringBuilder(text);
        var (depth, inQuotes, inLabel) = (0, false, false);
        for (var i = 0; i < result.Length; i++)
        {
            switch (result[i])
            {
                case '"':
                    inQuotes = !inQuotes;
                    break;
                case '|' when !inQuotes && depth == 0:
                    inLabel = !inLabel;
                    break;
                case '[' or '(' or '{' when !inQuotes:
                    depth++;
                    break;
                case ']' or ')' or '}' when !inQuotes:
                    depth--;
                    break;
                case '\n' when !inQuotes:
                    (depth, inLabel) = (0, false);
                    break;
                case ';' when !inQuotes && !inLabel && depth <= 0:
                    result[i] = '\n';
                    break;
            }
        }

        return result.ToString();
    }

    [GeneratedRegex(@"^[ \t]*gantt\s*$", RegexOptions.Multiline)]
    private static partial Regex GanttHeader();

    [GeneratedRegex(">(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) ([0-9]{1,2}|[0-9]{4})<")]
    private static partial Regex AxisDate();

    [GeneratedRegex(">(Done|Active|Critical|Planned)<")]
    private static partial Regex Legend();

    [GeneratedRegex(@"^[ \t]*(graph|flowchart)(?:[ \t]+(TB|TD|BT|LR|RL))?[ \t]*(?:;|\n|$)", RegexOptions.Multiline | RegexOptions.IgnoreCase)]
    private static partial Regex FlowchartHeader();

    [GeneratedRegex(@"^[ \t]*click[ \t].*$", RegexOptions.Multiline)]
    private static partial Regex Click();

    [GeneratedRegex(@"((?:--|==|-\.-)>|---|===)[ \t]+\|")]
    private static partial Regex LabelAfterSpace();

    [GeneratedRegex(@"(?<=[\s\])}])([ox](?=--|==|-\.))?(-{2,}|={2,}|-\.+-)[ox](?=\s*\||\s+\w)")]
    private static partial Regex LineEnd();

    /// <summary>Manche Modelle schicken die Zeichen des Codeblocks mit.</summary>
    [GeneratedRegex(@"^\s*```\w*[^\n]*\n(.*?)\n?```\s*$", RegexOptions.Singleline)]
    private static partial Regex Fence();

    [GeneratedRegex(@"!\[([^\]\n]*)\]\(\s*`{3,}[ \t]*(mermaid|svg)\b[^\n]*\n(.*?)\n?[ \t]*`{3,}\s*\)", RegexOptions.Singleline | RegexOptions.IgnoreCase, 2000)]
    private static partial Regex AsImage();
}

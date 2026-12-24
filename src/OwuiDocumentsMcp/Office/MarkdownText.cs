using System.Text.RegularExpressions;
using Markdig;
using Markdig.Extensions.EmphasisExtras;
using Markdig.Parsers;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;

namespace OwuiDocumentsMcp.Office;

/// <summary>Markdown, wie Sprachmodelle es schreiben: mit Tabellen, Durchgestrichenem, Aufgabenlisten und Links.</summary>
internal static partial class MarkdownText
{
    private static readonly MarkdownPipeline Pipeline = new MarkdownPipelineBuilder()
        .UsePipeTables().UseEmphasisExtras(EmphasisExtraOptions.Strikethrough).UseTaskLists().UseAutoLinks().Build();

    /// <summary>Für einzelne Zeilen auf Folien, wo Zeichen am Anfang keine Überschrift, Liste oder Tabelle bedeuten.</summary>
    private static readonly MarkdownPipeline LinePipeline = SingleLines();

    private static MarkdownPipeline SingleLines()
    {
        var builder = new MarkdownPipelineBuilder().UseEmphasisExtras(EmphasisExtraOptions.Strikethrough).UseAutoLinks();
        builder.BlockParsers.Clear();
        builder.BlockParsers.Add(new LineParser());
        return builder.Build();
    }

    /// <summary>Lässt Zeilen wie "[Quelle]: https://…" stehen, die Markdown sonst als Linkziel verschluckt.</summary>
    private sealed class LineParser : ParagraphBlockParser
    {
        public override bool Close(BlockProcessor processor, Block block) => true;
    }

    public static MarkdownDocument Parse(string text) => Parse(text, Pipeline);

    /// <summary>Eine einzelne Zeile mit Auszeichnungen wie **fett**.</summary>
    public static ContainerInline? ParseLine(string text) =>
        Parse(text.Trim(), LinePipeline).OfType<ParagraphBlock>().FirstOrDefault()?.Inline;

    private static MarkdownDocument Parse(string text, MarkdownPipeline pipeline)
    {
        try
        {
            return Markdown.Parse(text, pipeline);
        }
        catch (ArgumentException error)
        {
            throw new DocumentException("The Markdown text is nested too deeply.", error);
        }
    }

    /// <summary>Ziele aller Bilder in einem Text.</summary>
    public static IEnumerable<string> ImageReferences(string text) =>
        Parse(text).Descendants<LinkInline>().Where(link => link.IsImage).Select(link => link.Url ?? "");

    /// <summary>Text ohne Auszeichnung.</summary>
    public static string Plain(ContainerInline? inline) =>
        inline is null
            ? ""
            : string.Concat(inline.Descendants().Select(node => node switch
            {
                LiteralInline literal => literal.Content.ToString(),
                CodeInline code => code.Content,
                HtmlEntityInline entity => entity.Transcoded.ToString(),
                LineBreakInline => " ",
                _ => "",
            }));

    public static bool IsPageBreak(string text) => PageBreak().IsMatch(text);

    public static bool IsTableOfContents(string text) => Toc().IsMatch(text);

    /// <summary>Nur solche Ziele werden zu Links. Alles andere bliebe in Office ohne Funktion oder wäre riskant.</summary>
    public static bool IsLinkTarget(string? url) =>
        url is not null && Uri.TryCreate(url, UriKind.Absolute, out var uri) && (uri.Scheme is "http" or "https" or "mailto");

    /// <summary>
    /// Zeichen, die in Markdown etwas bedeuten, standen im alten Text oft einfach so da, etwa in "datei_name". Übernimmt
    /// der neue Text sie unverändert, bedeuten sie auch dort nichts.
    /// </summary>
    /// <param name="text">Der neue Text.</param>
    /// <param name="texts">Alte Texte ohne Auszeichnung.</param>
    public static string KeepSigns(string text, IEnumerable<string> texts)
    {
        var words = texts.SelectMany(old => old.Split([' ', '\t', '\n', '\u00A0', '|'], StringSplitOptions.RemoveEmptyEntries))
            .Where(word => word.Length < 200 && SpecialSign().IsMatch(word) && (word.Any(char.IsLetterOrDigit) || word is ['<', _, ..] or "`" || word.Contains('_', StringComparison.Ordinal)))
            .Distinct().OrderDescending(StringComparer.Ordinal).Take(3000).ToList();
        if (words.Count > 0)
        {
            var known = new Regex(string.Join('|', words.Select(Regex.Escape)), RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
            // Das Ziel eines Links bleibt, wie es ist.
            text = LinkTarget().Replace(text, match => match.Groups[1].Success ? match.Value : known.Replace(match.Value, word => SpecialSign().Replace(word.Value, sign =>
                sign.Value.EndsWith("//", StringComparison.Ordinal) ? "\\" + sign.Value : sign.Value.Length > 1 ? sign.Value[..^1] + "\\" + sign.Value[^1] : "\\" + sign.Value)));
        }

        return text;
    }

    [GeneratedRegex(@"[\\`*_\[\]<>~&]|://|\bwww\.|\bmailto:")]
    private static partial Regex SpecialSign();

    [GeneratedRegex(@"(\]\((?:<[^<>\n]*>|[^()\s]*)\))|(?:(?!\]\().)+", RegexOptions.Singleline)]
    private static partial Regex LinkTarget();

    [GeneratedRegex(@"^\s*(\[\[?\s*page\s?break\s*\]?\]|\\(newpage|pagebreak)|<!--\s*page\s?break\s*-->)\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex PageBreak();

    [GeneratedRegex(@"^\s*\[\[?\s*toc\s*\]?\]\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex Toc();
}

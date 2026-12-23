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

    [GeneratedRegex(@"^\s*(\[\[?\s*page\s?break\s*\]?\]|\\(newpage|pagebreak)|<!--\s*page\s?break\s*-->)\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex PageBreak();

    [GeneratedRegex(@"^\s*\[\[?\s*toc\s*\]?\]\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex Toc();
}

using System.ComponentModel;

namespace OwuiDocumentsMcp.Tools;

// Die Argumente der zehn Werkzeuge. Namen und Beschreibungen liest das Sprachmodell.

internal sealed class ListTemplatesInput;

internal sealed class InspectDocumentInput
{
    [Description(Describe.File)]
    public required string File { get; init; }
}

internal sealed class ReadXlsxInput
{
    [Description(Describe.File)]
    public required string File { get; init; }

    [Description("Sheet name. The first sheet if left out")]
    public string? Sheet { get; init; }

    [Description("Cells such as A1:F50 or columns such as B:D. Everything if left out")]
    public string? Range { get; init; }

    [Description("Also show number formats, colors and bold")]
    public bool ShowFormats { get; init; }
}

internal sealed class ReadDocxInput
{
    [Description(Describe.File)]
    public required string File { get; init; }

    [Description("Number of the first block, see the outline")]
    public int StartBlock { get; init; } = 1;

    [Description("How many blocks. To the end if left out")]
    public int? BlockCount { get; init; }
}

internal sealed class ReadPptxInput
{
    [Description(Describe.File)]
    public required string File { get; init; }

    [Description("Such as '3' or '2-5'. All if left out")]
    [SelectionText]
    public string? Slides { get; init; }
}

internal sealed class ViewSlidesInput
{
    [Description(Describe.File)]
    public required string File { get; init; }

    [Description("Such as '3' or '2-5'. The first ones if left out")]
    [SelectionText]
    public string? Slides { get; init; }
}

internal sealed class ViewImagesInput
{
    [Description(Describe.File)]
    public required string File { get; init; }

    [Description("Names from the read tools, such as image3.png. The first ones if left out")]
    public List<string>? Images { get; init; }
}

internal sealed class CreateDocxInput
{
    [Description(Describe.FileName)]
    public required string Filename { get; init; }

    [Description("The text as Markdown: headings, lists, tables, **bold**, links, quotes, code, images as ![description](file id). "
        + "```mermaid and ```svg blocks become pictures. [[TOC]] inserts a table of contents, [[PAGEBREAK]] a new page. "
        + "A footnote is [^1] in the text plus a line '[^1]: its text'. One '# ' at the start is the document title")]
    public string? Content { get; init; }

    [Description("New text in the middle of the template file. Everything else in it stays as it is")]
    public List<InsertInput>? Insert { get; init; }

    [Description(Describe.Template)]
    public string? Template { get; init; }

    [AnyValue]
    [Description(Describe.Values)]
    public Dictionary<string, object?>? Values { get; init; }

    [Description(Describe.Replace)]
    public Dictionary<string, string>? Replace { get; init; }

    [Description("New version of existing paragraphs or tables. Formatting, comments and unchanged words stay")]
    public List<ReplaceBlocksInput>? ReplaceBlocks { get; init; }

    [Description("Blocks to delete, such as '4' or '7-9,12', as shown by read_docx for the template file")]
    [SelectionText]
    public string? DeleteBlocks { get; init; }

    [Description("Existing blocks to move to another place")]
    public List<MoveBlocksInput>? MoveBlocks { get; init; }

    [Description("Change cells, add or delete rows of existing tables")]
    public List<TableChangeInput>? ChangeTables { get; init; }

    [Description("New text for existing footnotes and endnotes: their mark from read_docx, '2' for [^2] or 'e3' for [^e3], and the text. The marks count as Word does, by the place in the text. Unchanged words keep their look")]
    public Dictionary<string, string>? ChangeFootnotes { get; init; }

    [Description("Change the look of existing text")]
    public List<FormatInput>? Format { get; init; }

    [Description(Describe.ReplaceImages)]
    public Dictionary<string, string>? ReplaceImages { get; init; }

    [Description("Change the numbers, categories, series or title of existing charts")]
    public List<ChartChangeInput>? ChangeCharts { get; init; }

    [Description("Change the text of existing SmartArt graphics, or add and remove boxes")]
    public List<SmartArtChangeInput>? ChangeSmartart { get; init; }

    [Description("true marks all changes to the existing text as tracked changes, which the user accepts or rejects in Word. "
        + "false writes them directly. Ask the user if it is unclear. If left out, the setting of the file applies")]
    public bool? TrackChanges { get; init; }

    [Description("Accepts tracked changes that are already in the template file, shown by read_docx as [+…+] and [-…-]: 'all', or their blocks such as '4' or '7-9'")]
    [SelectionText]
    public string? AcceptChanges { get; init; }

    [Description("Rejects tracked changes, same format. One call can do both: 'all' in one of the two covers every block the other does not name")]
    [SelectionText]
    public string? RejectChanges { get; init; }

    [Description("Comments in the margin of the document, for remarks, questions and reasons")]
    public List<CommentInput>? Comments { get; init; }

    [Description("Keep the existing text of the template. Decided automatically if left out")]
    public bool? KeepTemplateContent { get; init; }

    [Description("Title in the file properties")]
    public string? Title { get; init; }
}

internal sealed class InsertInput
{
    [Description("Number of the block it follows, as shown by read_docx for the template file. 0 for the very beginning")]
    public required int AfterBlock { get; init; }

    [Description("Markdown like `content`. Heading levels as in the document, e.g. '## ' for Heading 2")]
    public required string Content { get; init; }
}

internal sealed class ReplaceBlocksInput
{
    [Description("Such as '4' or '7-9', as shown by read_docx for the template file")]
    [SelectionText]
    public required string Blocks { get; init; }

    [Description("The complete new version as Markdown like `content`. Keep [image: …], [^1] and {REF …} from read_docx to keep these images, notes and fields. "
        + "A line '[^1]: text' below changes the text of that note, a new mark with such a line adds a footnote")]
    public required string Content { get; init; }
}

internal sealed class MoveBlocksInput
{
    [Description("Such as '4' or '7-9', as shown by read_docx for the template file")]
    [SelectionText]
    public required string Blocks { get; init; }

    [Description("Number of the block they follow then. 0 for the very beginning")]
    public required int AfterBlock { get; init; }
}

internal sealed class CommentInput
{
    [Description("The comment as plain text")]
    public required string Text { get; init; }

    [Description("Number of the block it belongs to, as shown by read_docx for the template file")]
    public int? Block { get; init; }

    [Description("The exact words it is about. The whole block if left out. For text that this call adds, pass `quote` without `block`")]
    public string? Quote { get; init; }

    [Description("Number of an existing comment to answer. No block or quote needed then")]
    public int? ReplyTo { get; init; }
}

internal sealed class CreateXlsxInput
{
    [Description(Describe.FileName)]
    public required string Filename { get; init; }

    [Description("Sheets to add, or existing sheets of the template to change. All addresses mean the template file as you read it, also when "
        + "rows or columns are inserted or deleted in the same call")]
    public List<SheetInput>? Sheets { get; init; }

    [Description("Names of sheets of the template to delete")]
    public List<string>? DeleteSheets { get; init; }

    [Description("Sheet names in their new order")]
    public List<string>? SheetOrder { get; init; }

    [Description(Describe.Template)]
    public string? Template { get; init; }

    [AnyValue]
    [Description(Describe.Values)]
    public Dictionary<string, object?>? Values { get; init; }
}

internal sealed class CreatePptxInput
{
    [Description(Describe.FileName)]
    public required string Filename { get; init; }

    [Description("New slides in order")]
    public List<SlideInput>? Slides { get; init; }

    [Description(Describe.Template)]
    public string? Template { get; init; }

    [AnyValue]
    [Description(Describe.Values)]
    public Dictionary<string, object?>? Values { get; init; }

    [Description(Describe.Replace)]
    public Dictionary<string, string>? Replace { get; init; }

    [Description("Change colors, fonts and background of the whole presentation. Everything that uses the design follows, also charts and tables. "
        + "Keep the design of a template from list_templates unless the user asks for another one")]
    public DesignInput? Design { get; init; }

    [Description("New presentations are 16:9. With `template` it converts the whole file, only if the user asks for it. Pictures keep their proportions, `warnings` name what to rearrange")]
    [Choices("16:9", "4:3")]
    public string? SlideSize { get; init; }

    [Description("Change the position, size, text, colors, font, chart data or table cells of existing shapes, or delete them")]
    public List<ShapeChangeInput>? ChangeShapes { get; init; }

    [Description("New elements on existing slides. Each entry adds one text box, drawn shape, table, chart, image or diagram")]
    public List<ShapeAddInput>? AddShapes { get; init; }

    [Description("Own backgrounds for single existing slides. For all slides use design.background")]
    public List<BackgroundChangeInput>? ChangeBackgrounds { get; init; }

    [Description("Duplicate existing slides with everything on them")]
    public List<SlideCopyInput>? CopySlides { get; init; }

    [Description(Describe.ReplaceImages)]
    public Dictionary<string, string>? ReplaceImages { get; init; }

    [Description("Existing slides to delete, such as '4' or '2,5-7'. All slide numbers mean the template file as it is now")]
    [SelectionText]
    public string? DeleteSlides { get; init; }

    [Description("New order of the existing slides, e.g. '1,3,2,4-9'. Names every slide that stays")]
    [SelectionText]
    public string? SlideOrder { get; init; }

    [Description("Keep the existing slides of the template. Decided automatically if left out")]
    public bool? KeepTemplateSlides { get; init; }

    [Description("true also stores the presentation as PDF, only if the user wants one. To export a finished presentation pass only filename, template and pdf")]
    public bool Pdf { get; init; }

    [Description("Title in the file properties")]
    public string? Title { get; init; }
}

/// <summary>Beschreibungen, die mehrere Werkzeuge teilen.</summary>
internal static class Describe
{
    public const string File = "Id of an uploaded or created file, or the name of a template from list_templates";

    public const string FileName = "Name of the new file, e.g. 'Angebot Müller'";

    public const string Template = "Template name from list_templates, or the id of a file to fill, extend or edit";

    public const string Values = "Values for the {{placeholders}} and content controls of the template, e.g. {'customer': {'name': 'ACME'}, "
        + "'items': [{'name': 'A', 'price': 10}]}. A list of objects repeats the table row that holds {{items.name}}";

    public const string ReplaceImages = "Other pictures in place of existing ones, e.g. {'image3.png': 'file id'}. Names as shown by the read tools. "
        + "Instead of a file id also Mermaid or SVG code. An empty text deletes the picture";

    public const string Replace = "Exact text to replace in the template file, e.g. {'old wording': 'new wording'}";
}

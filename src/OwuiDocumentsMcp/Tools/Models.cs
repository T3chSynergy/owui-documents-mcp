using System.ComponentModel;

namespace OwuiDocumentsMcp.Tools;

// Die Eingaben der Werkzeuge. Bewusst flach gehalten, weil auch kleine Modelle sie ausfüllen. Aus den Namen und
// Beschreibungen entsteht das Schema für das Modell, deshalb sind sie englisch. Zellwerte (object?) sind Text, Zahl,
// Wahrheitswert oder null.

/// <summary>Begrenzt einen Text auf feste Möglichkeiten.</summary>
[AttributeUsage(AttributeTargets.Property)]
internal sealed class ChoicesAttribute(params string[] values) : Attribute
{
    public string[] Values { get; } = values;
}

internal sealed class ShapeChangeInput
{
    [Description("Number of the slide in the template file")]
    public required int Slide { get; init; }

    [Description("Name of the shape as shown by read_pptx, or its id if the name appears twice")]
    public required string Shape { get; init; }

    public bool? Delete { get; init; }

    [Description("New distance from the left edge in cm. What is left out stays")]
    public double? Left { get; init; }

    [Description("In cm")]
    public double? Top { get; init; }

    [Description("In cm")]
    public double? Width { get; init; }

    [Description("In cm")]
    public double? Height { get; init; }

    [Description("The complete new text, one line per paragraph as in read_pptx. Formatting stays")]
    public string? Text { get; init; }

    [Description("In points, for all text of the shape")]
    public double? FontSize { get; init; }
}

internal sealed class FormatInput
{
    [Description("Blocks to format, such as '4' or '7-9', as shown by read_docx for the template file")]
    public string? Blocks { get; init; }

    [Description("Format only these words, within `blocks` or in the whole document")]
    public string? Text { get; init; }

    [Description("Name of a style of the document, e.g. 'Heading 2'. Prefer it to single formats")]
    public string? Style { get; init; }

    public bool? Bold { get; init; }

    public bool? Italic { get; init; }

    public bool? Underline { get; init; }

    public bool? Strikethrough { get; init; }

    [Description("Hex such as 'C00000', or a name such as red")]
    public string? Color { get; init; }

    [Description("Marker color behind the text")]
    [Choices("none", "yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black")]
    public string? Highlight { get; init; }

    public string? Font { get; init; }

    [Description("In points")]
    public double? FontSize { get; init; }

    [Choices("left", "center", "right", "justify")]
    public string? Align { get; init; }
}

internal sealed class TableChangeInput
{
    [Description("Number of the table block, as shown by read_docx")]
    public required int Block { get; init; }

    [Description("New text by cell, e.g. {'B3': '120 €'}. Column letter and row number, the first row is 1")]
    public Dictionary<string, string>? Cells { get; init; }

    [Description("New rows, each a list of cell values. They look like the rows around them")]
    public List<List<object?>>? AddRows { get; init; }

    [Description("Row that `add_rows` follow. The last one if left out")]
    public int? AfterRow { get; init; }

    [Description("Rows to delete, such as '4' or '6-8'")]
    public string? DeleteRows { get; init; }
}

internal sealed class SheetChart
{
    [Choices("column", "stacked_column", "bar", "line", "area", "pie", "doughnut", "scatter")]
    public required string Type { get; init; }

    [Description("Range of the labels without header, e.g. A2:A13")]
    public required string Categories { get; init; }

    [Description("One range per series including its header cell, which names the series, e.g. ['B1:B13']")]
    public required List<string> Values { get; init; }

    public string? Title { get; init; }

    [Description("Top left cell of the chart, e.g. H2")]
    public string? Position { get; init; }
}

internal sealed class SheetInput
{
    [Description("Sheet name. An existing sheet of the template is changed, otherwise a new one is added")]
    public required string Name { get; init; }

    [Description("Block of cells, row by row. Numbers as numbers, dates as '2026-01-31', formulas as strings starting with "
        + "'=' with English function names and commas, e.g. '=SUM(B2:B9)'. null leaves a cell alone")]
    public List<List<object?>>? Rows { get; init; }

    [Description("Top left cell for `rows`")]
    public string Start { get; init; } = "A1";

    [Description("Single cells, e.g. {'B12': '=SUM(B2:B11)', 'A12': 'Total'}. null empties a cell")]
    public Dictionary<string, object?>? Cells { get; init; }

    [Description("New sheets only: format the first of `rows` as header and freeze it")]
    public bool Header { get; init; } = true;

    [Description("Turn `rows` into an Excel table with filter. The first row holds the column names")]
    public bool AsTable { get; init; }

    [Description("Excel formats by column or range, e.g. {'C': '#,##0.00 €', 'D2:D9': '0.0%'}")]
    public Dictionary<string, string>? NumberFormats { get; init; }

    [Description("Look by range, e.g. {'A12:D12': 'total'}")]
    [Choices("header", "title", "total", "input", "note", "bold")]
    public Dictionary<string, string>? Styles { get; init; }

    [Description("Widths in characters, e.g. {'A': 30}")]
    public Dictionary<string, double>? ColumnWidths { get; init; }

    public List<SheetChart>? Charts { get; init; }
}

internal sealed class SlideChart
{
    [Choices("column", "stacked_column", "bar", "line", "area", "pie", "doughnut")]
    public required string Type { get; init; }

    public required List<string> Categories { get; init; }

    [Description("Values by series name, e.g. {'2025': [1, 2, 3]}")]
    public required Dictionary<string, List<double?>> Series { get; init; }

    public string? Title { get; init; }

    [Description("Excel format of the data labels, e.g. '0%'")]
    public string? NumberFormat { get; init; }
}

internal sealed class SlideInput
{
    public string? Title { get; init; }

    [Description("For title and section slides")]
    public string? Subtitle { get; init; }

    [Description("Body text. One line per point, '- ' for bullets, two more spaces per level, **bold**")]
    public string? Content { get; init; }

    [Description("Second column, same format as content")]
    public string? ContentRight { get; init; }

    [Description("Rows of a table, the first row is the header")]
    public List<List<object?>>? Table { get; init; }

    public SlideChart? Chart { get; init; }

    [Description("File id of an uploaded or generated image")]
    public string? Image { get; init; }

    [Description("Mermaid or SVG code, drawn as a picture. Use chart for numbers")]
    public string? Diagram { get; init; }

    [Description("Speaker notes")]
    public string? Notes { get; init; }

    [Description("Existing slide this one follows. 0 for the very beginning, the end if left out")]
    public int? AfterSlide { get; init; }

    [Description("Layout name from inspect_document. Chosen automatically if left out")]
    public string? Layout { get; init; }

    [Description("Text for special placeholders of the layout, by idx or name from inspect_document")]
    public Dictionary<string, string>? Placeholders { get; init; }
}

using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.Options;
using ModelContextProtocol.Server;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.OpenWebUi;
using OwuiDocumentsMcp.Templates;

namespace OwuiDocumentsMcp.Tools;

/// <summary>Die zehn Werkzeuge: holen die Datei aus Open WebUI, lassen sie bearbeiten und legen das Ergebnis dort ab.</summary>
internal sealed class DocumentTools(
    OpenWebUiClient openWebUi, TemplateStore templates, IOptions<DocumentsOptions> options, IHttpContextAccessor http, ILogger<DocumentTools> log) : IDisposable
{
    /// <summary>Hinweise für das Modell. Open WebUI stellt sie dem Gespräch voran.</summary>
    public const string Instructions =
        """
        Tools for real Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files.

        Reading: pass the id from the attached_files block as `file`. Start with inspect_document. It shows what plain text hides, such as formulas, styles, layouts, comments and template placeholders. Then read parts with read_xlsx, read_docx or read_pptx. Prefer these tools over text search when structure, formulas or formatting matter.

        Creating: create_docx, create_xlsx and create_pptx store a new file and return its id. The original is never changed. To edit a file, pass its id as `template` and change only what the user asked for.

        Changing a Word document of the user: with track_changes=true every change stays visible and can be accepted or rejected in Word. Follow what the user said. Use it when others review the document or changes are already tracked in it. If it is unclear what the user wants, ask before creating the file. Remarks, questions and reasons belong in `comments`, not in the text.

        Pictures: read results show them as [image: name, size, image3.png]. If you have vision and the picture matters, look at it with view_images. Into Word and PowerPoint files go generated or uploaded images by their file id, and diagrams as Mermaid or SVG code. For a canvas or artifact pass its content as Mermaid or SVG, a screenshot of it has no file id.

        Templates: `template` takes a name from list_templates or the id of a file from the user. When the user mentions a template, house style or a recurring document type, call list_templates first. Inspect a template before filling it, and pass every placeholder in `values`. Never invent missing facts, ask the user for them.

        Redesigning a presentation: change its colors, fonts and background with `design`, single slides with change_backgrounds, and shapes with fill and font_color. Prefer design colors such as accent1, they keep charts, tables and shapes consistent. Keep titles, footers and slide numbers as the elements they are, and never draw text into a picture, nobody can edit it there. Never recolor or hide a logo. Leave the design of a house template as it is unless the user explicitly asks for another one.

        Afterwards: check the returned warnings and formula_errors and correct the file if needed. If you have vision, look at a new or changed presentation with view_slides and correct slides where text is cut off, overlaps or looks unbalanced, for example with change_shapes. Then show it: call display_file with the returned file_id as path if that tool exists, otherwise give the user the returned link.
        """;

    private static readonly JsonSerializerOptions Readable = new() { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    private readonly DocumentsOptions _options = options.Value;
    private readonly SemaphoreSlim _free = new(options.Value.MaxParallelDocuments);

    public void Dispose() => _free.Dispose();

    public IEnumerable<McpServerTool> All() =>
    [
        Tool<ListTemplatesInput>(
            "list_templates",
            "List templates",
            "List the templates that are prepared on the server, with their purpose and the values they need.",
            ListTemplatesAsync),
        Tool<InspectDocumentInput>(
            "inspect_document",
            "Inspect document",
            """
            Show how a Word, Excel or PowerPoint file is built. Always the first step with a file or template.

            Excel: sheets, first rows, all formulas, tables, names, charts, rules, comments, errors.
            Word: outline, styles, headers and footers, page setup, comments, tracked changes, notes.
            PowerPoint: slides, layouts and their placeholders.
            All: {{placeholders}} that can be filled.
            """,
            async (input, token, cancel) =>
            {
                var source = await OpenAsync(token, input.File, isTemplate: false, cancel);
                return await RunAsync(() => DocumentService.Inspect(source, _options.MaxOutputCharacters), cancel);
            }),
        Tool<ReadXlsxInput>(
            "read_xlsx",
            "Read Excel file",
            "Read cells of an Excel file with values, formulas and their results, for example 'C2: =A2*B2 → 20'.",
            (input, token, cancel) => ReadAsync(input.File, token, file => DocumentService.ReadXlsx(file, input, _options.MaxOutputCharacters), cancel)),
        Tool<ReadDocxInput>(
            "read_docx",
            "Read Word file",
            "Read a Word file block by block with styles, lists, tables, chart data, SmartArt, links, fields, images, footnotes, endnotes, comments and tracked changes.",
            (input, token, cancel) => ReadAsync(input.File, token, file => DocumentService.ReadDocx(file, input, _options.MaxOutputCharacters), cancel)),
        Tool<ReadPptxInput>(
            "read_pptx",
            "Read PowerPoint file",
            "Read slides of a PowerPoint file: every shape with position and text, tables, chart data, SmartArt, notes and comments.",
            (input, token, cancel) => ReadAsync(input.File, token, file => DocumentService.ReadPptx(file, input, _options.MaxOutputCharacters), cancel)),
        Tool<ViewImagesInput>(
            "view_images",
            "View images",
            $"""
            Look at pictures inside a Word, Excel or PowerPoint file, such as screenshots, photos and diagrams. Needs a model with vision.

            The read tools show the name of each image, such as image3.png. At most {DocumentService.MaxImages} per call.
            """,
            (input, token, cancel) => ReadAsync(input.File, token, file => DocumentService.ViewImages(file, input), cancel)),
        Tool<ViewSlidesInput>(
            "view_slides",
            "View slides",
            $"""
            Look at slides of a PowerPoint file as pictures, to check a presentation you created or to see how a template looks. Needs a model with vision.

            Also names problems such as text that does not fit into its box. At most {DocumentService.MaxImages} slides per call.
            """,
            (input, token, cancel) => ReadAsync(input.File, token, file => DocumentService.ViewSlides(file, input), cancel)),
        Tool<CreateDocxInput>(
            "create_docx",
            "Create Word file",
            """
            Create a Word file from Markdown, from a template, or as an edited copy of an existing file.

            With a template its styles, headers, footers and page setup are used. `content` goes to {{content}} in the template, or to its end.

            To edit an existing document, pass it as `template` and read the place with read_docx first. `insert` adds text between blocks, `replace_blocks` rewrites blocks, `delete_blocks` and `move_blocks` remove or move them, `change_tables` changes cells and rows, `change_footnotes` rewrites footnotes and endnotes, `change_charts` and `change_smartart` change charts and SmartArt, `format` changes the look, and `replace` changes words everywhere. All block numbers and note marks in a call mean the file as read_docx shows it. `track_changes` marks everything for review in Word. `accept_changes` and `reject_changes` settle tracked changes that are already in the file. `comments` adds comments or answers existing ones. All the rest of the document stays untouched.
            """,
            async (input, token, cancel) =>
            {
                var source = await TemplateAsync(token, input.Template, cancel);
                // Auch mehrzeilige Werte für Platzhalter dürfen Markdown mit Bildern sein.
                var texts = (input.Values?.Values.OfType<string>().Where(text => text.Contains('\n', StringComparison.Ordinal)) ?? [])
                    .Concat(input.Insert?.Select(insert => insert.Content) ?? []).Concat(input.ReplaceBlocks?.Select(replacement => replacement.Content) ?? [])
                    .Concat(input.ChangeFootnotes?.Select(note => note.Value) ?? []).Append(input.Content ?? "");
                var images = await ImagesAsync(token, texts.SelectMany(MarkdownText.ImageReferences).Concat(NewPictures(input.ReplaceImages)), cancel);
                var result = await RunAsync(() => DocumentService.CreateDocx(input, source, images, _options), cancel);
                return await StoreAsync(token, input.Filename, OfficeKind.Docx, result, cancel);
            }),
        Tool<CreateXlsxInput>(
            "create_xlsx",
            "Create Excel file",
            """
            Create an Excel file with formulas, tables and charts, from a template, or as an edited copy.

            Use formulas for everything that can be calculated. They are checked and calculated. With a template all its formats, charts and formulas stay, new rows below a table extend it, and formulas move along.

            To edit an existing workbook, pass it as `template` and read the place with read_xlsx first. In `sheets`, name an existing sheet to change its cells, to insert or delete rows and columns, or to rename it. `delete_sheets` and `sheet_order` arrange the sheets. Formulas, charts, tables and rules follow everywhere. The result names formulas that lost cells they need, correct those. All the rest stays untouched.
            """,
            async (input, token, cancel) =>
            {
                var source = await TemplateAsync(token, input.Template, cancel);
                var result = await RunAsync(() => DocumentService.CreateXlsx(input, source), cancel);
                return await StoreAsync(token, input.Filename, OfficeKind.Xlsx, result, cancel);
            }),
        Tool<CreatePptxInput>(
            "create_pptx",
            "Create PowerPoint file",
            """
            Create a PowerPoint file with text, tables, native charts, images and diagrams, from a template, or as an edited copy.

            `design` sets colors, fonts and background of the whole presentation. The first slide with only title and subtitle becomes the title slide. Use at most two of content, content_right, table, chart, image and diagram per slide, and about six short points of text.

            To edit an existing presentation, pass it as `template` and read it with read_pptx first. `slides` with `after_slide` adds slides, `delete_slides` and `slide_order` arrange them, `copy_slides` duplicates them, for example to repeat a well-made slide with other content. `change_shapes` moves, resizes, colors, rewrites or deletes single shapes and changes chart data, table cells and SmartArt boxes in place. `add_shapes` puts a new text box, card, line, arrow, table, chart, image or diagram on an existing slide. `replace` changes words everywhere. All slide numbers in a call mean the file as read_pptx shows it. All the rest stays untouched.

            `slide_size` with `template` converts an existing presentation to 16:9 or 4:3. Do it in a call of its own, look at every slide of the new file with view_slides, and then rearrange crowded slides with change_shapes.

            `pdf` exports as PDF. Do it last, when the presentation is checked and finished. Word and Excel files cannot be exported.
            """,
            async (input, token, cancel) =>
            {
                var source = await TemplateAsync(token, input.Template, cancel);
                var pictures = (input.Slides?.Select(slide => slide.Image) ?? []).Concat(input.AddShapes?.Select(shape => shape.Image) ?? [])
                    .Append(input.Design?.Background?.Image).Concat(input.Slides?.Select(slide => slide.Background?.Image) ?? []).Concat(input.ChangeBackgrounds?.Select(background => background.Image) ?? [])
                    .OfType<string>().Where(image => image.Trim().Length > 0).Concat(NewPictures(input.ReplaceImages));
                var images = await ImagesAsync(token, pictures, cancel);
                var result = await RunAsync(() => DocumentService.CreatePptx(input, source, images, _options), cancel);
                return await StoreAsync(token, input.Filename, OfficeKind.Pptx, result, cancel);
            }),
    ];

    /// <summary>Jedes Werkzeug prüft zuerst die Anmeldung, auch wenn es nur Vorlagen auflistet.</summary>
    private DocumentTool<TInput> Tool<TInput>(string name, string title, string description, Func<TInput, string, CancellationToken, Task<Reply>> run) =>
        new(name, title, description, http, log, async (input, authorization, cancel) =>
            await run(input, await openWebUi.AuthenticateAsync(authorization, cancel), cancel));

    /// <summary>Rechnet außerhalb der Anfrage-Threads und nur an wenigen Dokumenten zugleich, weil große Dateien viel Speicher brauchen.</summary>
    private async Task<T> RunAsync<T>(Func<T> work, CancellationToken cancel)
    {
        await _free.WaitAsync(cancel);
        try
        {
            return await Task.Run(work, cancel);
        }
        finally
        {
            _free.Release();
        }
    }

    private Task<Reply> ListTemplatesAsync(ListTemplatesInput input, string token, CancellationToken cancel)
    {
        var found = templates.All();
        return Task.FromResult<Reply>(found.Count == 0
            ? "No templates are prepared on the server. A file from the user can serve as template instead."
            : string.Join('\n', ["Pass the name as `template`. inspect_document shows the details of one.", "", .. found.SelectMany(DocumentService.Describe)]));
    }

    private async Task<Reply> ReadAsync(string reference, string token, Func<OfficeFile, Reply> read, CancellationToken cancel)
    {
        var source = await OpenAsync(token, reference, isTemplate: false, cancel);
        return await RunAsync(() => read(source.File), cancel);
    }

    private async Task<Source?> TemplateAsync(string token, string? reference, CancellationToken cancel) =>
        string.IsNullOrWhiteSpace(reference) ? null : await OpenAsync(token, reference, isTemplate: true, cancel);

    private async Task<Source> OpenAsync(string token, string reference, bool isTemplate, CancellationToken cancel)
    {
        var id = OpenWebUiClient.FileIdIn(reference);
        var template = id is null ? templates.Find(reference) : null;
        if (template is not null && !isTemplate)
        {
            // Beim Lesen geht eine eigene Datei der Person mit genau diesem Namen vor.
            try
            {
                id = await openWebUi.FindByNameAsync(token, reference, cancel);
                template = null;
            }
            catch (DocumentException)
            {
                id = null;
            }
        }

        if (template is not null)
        {
            var file = await RunAsync(() => OfficeFile.Open(Path.GetFileName(template.Path), ReadTemplate(template), _options.MaxUnpackedBytes), cancel);
            return new Source(file, template);
        }

        var remote = await openWebUi.DownloadAsync(token, id ?? await openWebUi.FindByNameAsync(token, reference, cancel), cancel);
        return new Source(await RunAsync(() => OfficeFile.Open(remote.Name, remote.Data, _options.MaxUnpackedBytes), cancel));
    }

    private byte[] ReadTemplate(Template template)
    {
        try
        {
            // Word sperrt eine geöffnete Vorlage gegen Schreiben. Lesen geht trotzdem, wenn wir das zulassen.
            using var stream = new FileStream(template.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
#pragma warning disable CA1848 // Seltener Fehler, kein vorbereiteter Eintrag nötig
            log.LogError(2005, error, "Die Vorlage {Path} ist nicht lesbar", template.Path);
#pragma warning restore CA1848
            throw new DocumentException($"The template {template.Name} cannot be read right now. An admin should check the server log.", error);
        }
    }

    /// <summary>Die Dateien in replace_images. Text über mehrere Zeilen oder mit Klammern ist ein Diagramm.</summary>
    private static IEnumerable<string> NewPictures(Dictionary<string, string>? replacements) =>
        replacements?.Values.Where(value => value.Trim().Length > 0 && !Diagram.IsCode(value)) ?? [];

    private async Task<Dictionary<string, byte[]>> ImagesAsync(string token, IEnumerable<string> references, CancellationToken cancel)
    {
        var images = new Dictionary<string, byte[]>();
        foreach (var reference in references.Distinct())
        {
            var id = OpenWebUiClient.FileIdIn(reference) ?? throw new DocumentException(
                $"'{reference}' is not the id of an uploaded image. Images from the web cannot be loaded. "
                + "Use the id of an attached or generated image, or leave the image out.");
            var file = await openWebUi.DownloadAsync(token, id, cancel);
            images[reference] = await RunAsync(() => PictureConverter.ForDocument(file.Data), cancel);
        }

        return images;
    }

    private async Task<string> StoreAsync(string token, string filename, OfficeKind kind, DocumentResult result, CancellationToken cancel)
    {
        async Task<JsonObject> Upload(byte[] data, string extension, string mimeType)
        {
            var name = OfficeFile.OutputName(filename, extension);
            var id = await openWebUi.UploadAsync(token, name, data, mimeType, cancel);
            return new JsonObject
            {
                ["file_id"] = id,
                ["filename"] = name,
                ["link"] = $"[{name.Replace('[', '(').Replace(']', ')')}]({openWebUi.Link(id)})",
            };
        }

        Task<JsonObject> UploadPdf() => Upload(result.Pdf!, "pdf", "application/pdf");

        var answer = result.IsPdfOnly ? await UploadPdf() : await Upload(result.Data, kind.Extension(), kind.MimeType());
        if (result.Pdf is not null && !result.IsPdfOnly)
        {
            answer["pdf"] = await UploadPdf();
        }

        var id = (string)answer["file_id"]!;
        foreach (var (key, value) in result.Details)
        {
            answer[key] = value?.DeepClone();
        }

        var check = kind == OfficeKind.Pptx && !result.IsPdfOnly ? $"If you have vision, check the look first with view_slides(file='{id}'). " : "";
        answer["next_step"] = $"{check}Show the file: display_file(path='{id}') if available, otherwise give the link.{(answer.ContainsKey("pdf") ? " Give the link of the PDF too. After a correction export it again." : "")}";
        return answer.ToJsonString(Readable);
    }
}

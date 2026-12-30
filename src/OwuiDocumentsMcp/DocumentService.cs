using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;
using OwuiDocumentsMcp.PowerPoint.Drawing;
using OwuiDocumentsMcp.Templates;
using OwuiDocumentsMcp.Tools;
using OwuiDocumentsMcp.Word;

namespace OwuiDocumentsMcp;

/// <summary>Die Datei, von der ein neues Dokument ausgeht. Template ist gesetzt, wenn sie aus dem Vorlagenordner kommt.</summary>
internal sealed record Source(OfficeFile File, Template? Template = null);

/// <summary>Eine fertige Datei mit Hinweisen für das Sprachmodell.</summary>
internal sealed class DocumentResult(byte[] data)
{
    public byte[] Data => data;

    /// <summary>Auf Wunsch dieselbe Präsentation als PDF.</summary>
    public byte[]? Pdf { get; set; }

    /// <summary>Ob nur ein PDF entstehen sollte. Data ist dann leer.</summary>
    public bool IsPdfOnly => Pdf is not null && data.Length == 0;

    public JsonObject Details { get; } = [];

    public void Note(string key, IEnumerable<string> texts)
    {
        var list = new JsonArray([.. texts.Select(text => (JsonNode)text)]);
        if (list.Count > 0)
        {
            Details[key] = list;
        }
    }
}

/// <summary>Was die Werkzeuge mit dem Inhalt einer Datei tun. Kennt weder Netzwerk noch MCP.</summary>
internal static class DocumentService
{
    /// <summary>So viele Bilder auf einmal. Jedes kostet das Modell Platz in seinem Kontext.</summary>
    public const int MaxImages = 6;

    // Lesen

    public static string Inspect(Source source, int limit)
    {
        var text = source.File.Kind switch
        {
            OfficeKind.Xlsx => new WorkbookView(WorkbookContent.Load(source.File)).Overview(),
            OfficeKind.Docx => new WordView(source.File).Overview(),
            _ => new PresentationView(source.File).Overview(),
        };
        text = source.Template is { } template ? string.Join('\n', [.. Describe(template), "", text]) : text;
        return text.Length <= limit ? text : text[..limit] + "\n[Cut. Read the parts with the read tools.]";
    }

    public static IEnumerable<string> Describe(Template template)
    {
        yield return $"Template {template.Name} ({template.Kind.Extension()}){(template.Title.Length > 0 ? $": {template.Title}" : "")}";
        if (template.Description.Length > 0)
        {
            yield return $"  {template.Description}";
        }

        if (template.Usage.Length > 0)
        {
            yield return $"  Usage: {template.Usage}";
        }

        if (template.Placeholders.Count > 0)
        {
            yield return "  Values to provide:";
            foreach (var (name, meaning) in template.Placeholders)
            {
                yield return $"    {name}: {meaning}";
            }
        }
    }

    public static string ReadXlsx(OfficeFile file, ReadXlsxInput input, int limit) =>
        new WorkbookView(WorkbookContent.Load(Expect(file, OfficeKind.Xlsx, "read"))).Read(input.Sheet, input.Range, input.ShowFormats, limit);

    public static string ReadDocx(OfficeFile file, ReadDocxInput input, int limit) =>
        new WordView(Expect(file, OfficeKind.Docx, "read")).Read(input.StartBlock, input.BlockCount, limit);

    public static string ReadPptx(OfficeFile file, ReadPptxInput input, int limit) =>
        new PresentationView(Expect(file, OfficeKind.Pptx, "read")).Read(input.Slides, limit);

    /// <summary>Bilder aus einer Datei, damit das Modell sie selbst erkennt.</summary>
    public static Reply ViewImages(OfficeFile file, ViewImagesInput input)
    {
        var all = Media.Parts(file.Package);
        if (all.Count == 0)
        {
            throw new DocumentException($"{file.Name} contains no images.");
        }

        var wanted = input.Images is { Count: > 0 } names ? [.. names.Select(Find).Distinct()] : all;
        var lines = new List<string>();
        var pictures = new List<Picture>();
        foreach (var part in wanted.Take(MaxImages))
        {
            var name = Path.GetFileName(part);
            try
            {
                pictures.Add(PictureConverter.ForModel(name, file.Package.Read(part)));
                lines.Add($"{pictures.Count}. {name}");
            }
            catch (DocumentException problem)
            {
                lines.Add($"- {name} cannot be shown: {problem.Message}");
            }
        }

        if (pictures.Count > 0)
        {
            lines.Insert(0, $"{pictures.Count} of {all.Count} images in {file.Name} follow in this order. If you cannot see them, this model has no vision. Say so and do not guess.");
        }

        var rest = wanted.Skip(MaxImages).Select(Path.GetFileName).ToList();
        if (rest.Count > 0)
        {
            lines.Add($"Not shown yet, pass the names in `images`: {string.Join(", ", rest.Take(50))}{(rest.Count > 50 ? $" and {rest.Count - 50} more" : "")}");
        }

        return new Reply(string.Join('\n', lines), pictures);

        string Find(string name) =>
            all.FirstOrDefault(part => Path.GetFileName(part).Equals(Path.GetFileName(name.Trim()), StringComparison.OrdinalIgnoreCase))
            ?? throw new DocumentException($"{file.Name} has no image '{name}'. It has: {string.Join(", ", all.Take(50).Select(Path.GetFileName))}");
    }

    /// <summary>Folien als Bild, damit das Modell sieht, ob alles passt und gut aussieht.</summary>
    public static Reply ViewSlides(OfficeFile file, ViewSlidesInput input)
    {
        var deck = new Presentation(Expect(file, OfficeKind.Pptx, "read").Package);
        var wanted = deck.Select(input.Slides);
        if (wanted.Count == 0)
        {
            throw new DocumentException($"{file.Name} has no slides.");
        }

        var lines = new List<string>();
        var pictures = new List<Picture>();
        using var painter = new SlidePainter(deck);
        foreach (var number in wanted.Distinct().Take(MaxImages))
        {
            try
            {
                var (picture, hints) = painter.Draw(number);
                pictures.Add(picture);
                lines.Add($"Slide {number}{(hints.Count > 0 ? $": {string.Join("; ", hints)}" : "")}");
            }
            catch (DocumentException problem) when (pictures.Count > 0)
            {
                lines.Add($"Slide {number} is missing: {problem.Message}");
                break;
            }
        }

        lines.Insert(0, $"{pictures.Count} of {deck.Slides.Count} slides in {file.Name} follow in this order. If you cannot see them, this model has no vision. Say so and do not guess.");
        lines.Add("This is a preview drawn without PowerPoint. Layout, colors, text, tables and charts are close to PowerPoint, effects and animations are missing.");
        if (painter.MissingFonts.Count > 0)
        {
            lines.Add($"Fonts not installed on this server: {string.Join(", ", painter.MissingFonts)}. A similar font is used here, so line breaks can differ in PowerPoint.");
        }

        var rest = wanted.Distinct().Skip(MaxImages).ToList();
        if (rest.Count > 0)
        {
            lines.Add($"Not shown yet: call again with slides='{(string.IsNullOrWhiteSpace(input.Slides) ? $"{rest[0]}-{rest[^1]}" : string.Join(',', rest))}'");
        }

        return new Reply(string.Join('\n', lines), pictures);
    }

    private static OfficeFile Expect(OfficeFile file, OfficeKind kind, string verb) =>
        file.Kind == kind
            ? file
            : throw new DocumentException($"{file.Name} is a {file.Kind.Title()}. Use {verb}_{file.Kind.Extension()} for it.");

    // Erstellen

    /// <summary>
    /// Ob der Inhalt der Ausgangsdatei bleibt. Hochgeladene Dateien werden meist bearbeitet und bleiben vollständig.
    /// Vorlagen vom Server sind Muster: Ohne Platzhalter ist ihr Inhalt nur Beispieltext.
    /// </summary>
    private static bool Keeps(Source source, bool? asked, bool hasPlaceholders) =>
        asked ?? (source.Template is null || (source.Template.KeepContent ?? hasPlaceholders));

    private static Package Prepare(Source source, OfficeKind kind)
    {
        var package = Expect(source.File, kind, "create").Package;
        package.RemoveMacros();
        return package;
    }

    private static void ReportFilling(DocumentResult result, Values values, Dictionary<string, int> replaced)
    {
        result.Note("placeholders_without_value", values.Unfilled);
        result.Note("values_without_placeholder", values.Unused);
        result.Note("text_not_found", replaced.Where(entry => entry.Value == 0).Select(entry => entry.Key));
    }

    private static void ExpectSource(Source? source, bool isNeeded, string message)
    {
        if (source is null && isNeeded)
        {
            throw new DocumentException(message);
        }
    }

    /// <summary>Derselbe Text in content und an einer Stelle stünde doppelt im Dokument: an der Stelle und noch einmal am Ende.</summary>
    private static void ExpectOnce(CreateDocxInput input)
    {
        static string Letters(string? text) => string.Concat((text ?? "").Where(char.IsLetterOrDigit)).ToLowerInvariant();
        var whole = Letters(input.Content);
        var places = (input.Insert ?? []).Select((insert, index) => (Name: $"insert[{index}]", Text: insert.Content))
            .Concat((input.ReplaceBlocks ?? []).Select((replacement, index) => (Name: $"replace_blocks[{index}]", Text: replacement.Content))).ToList();
        if (whole.Length > 0 && places.FindIndex(place => Letters(place.Text) == whole) is var twice and >= 0)
        {
            throw new DocumentException(
                $"{places[twice].Name}.content repeats `content`. `content` goes into the document as well, so this text would be in it twice. Leave out `content`.");
        }
    }

    /// <summary>Merkt sich, was mit ganzen Blöcken geschehen soll, solange ihre Nummern noch gelten.</summary>
    private static List<WordEditor.Arrival> Plan(CreateDocxInput input, BlockChanges changes)
    {
        var arrivals = (input.Insert ?? []).ConvertAll(insert => new WordEditor.Arrival(insert.AfterBlock, insert.Content));
        foreach (var (index, replacement) in (input.ReplaceBlocks ?? []).Index())
        {
            changes.PlanReplacement(replacement.Blocks, replacement.Content, $"replace_blocks[{index}]");
        }

        foreach (var (index, move) in (input.MoveBlocks ?? []).Index())
        {
            arrivals.Add(changes.PlanMove(move.Blocks, move.AfterBlock, $"move_blocks[{index}]"));
        }

        foreach (var (index, table) in (input.ChangeTables ?? []).Index())
        {
            changes.PlanTable(table, $"change_tables[{index}]");
        }

        if (!string.IsNullOrWhiteSpace(input.DeleteBlocks))
        {
            changes.PlanDeletion(input.DeleteBlocks);
        }

        return arrivals;
    }

    /// <summary>Das neue Bild: eine geladene Datei oder ein Diagramm. Ohne Angabe verschwindet das alte.</summary>
    private static byte[]? Picture(string value, IReadOnlyDictionary<string, byte[]> images, string language) =>
        string.IsNullOrWhiteSpace(value) ? null : images.GetValueOrDefault(value) ?? Diagram.Draw(value, language);

    public static DocumentResult CreateDocx(CreateDocxInput input, Source? source, IReadOnlyDictionary<string, byte[]> images, DocumentsOptions options)
    {
        var hasContent = !string.IsNullOrWhiteSpace(input.Content);
        var comments = input.Comments ?? [];
        var changesBlocks = input.Insert is { Count: > 0 } || input.ReplaceBlocks is { Count: > 0 } || input.MoveBlocks is { Count: > 0 }
            || input.ChangeTables is { Count: > 0 } || input.Format is { Count: > 0 } || !string.IsNullOrWhiteSpace(input.DeleteBlocks);
        var changesText = changesBlocks || input.Replace is { Count: > 0 } || input.ReplaceImages is { Count: > 0 } || input.ChangeFootnotes is { Count: > 0 };
        var changesGraphics = input.ChangeCharts is { Count: > 0 } || input.ChangeSmartart is { Count: > 0 };
        var reviews = !string.IsNullOrWhiteSpace(input.AcceptChanges) || !string.IsNullOrWhiteSpace(input.RejectChanges);
        if (!hasContent && !changesText && !changesGraphics && !reviews && comments.Count == 0 && input.Values is not { Count: > 0 })
        {
            throw new DocumentException("Pass `content` as Markdown, or together with `template` for example `insert`, `replace_blocks`, `delete_blocks`, `replace`, `comments` or `values`.");
        }

        ExpectSource(source, input.Values is { Count: > 0 } || input.Replace is { Count: > 0 }, "`values` and `replace` need a `template` in which they are filled in.");
        ExpectSource(source, changesText || changesGraphics, "Changes to existing text need a `template`, the file that is edited.");
        ExpectSource(source, reviews, "`accept_changes` and `reject_changes` need a `template`, the file with the tracked changes.");
        var namesPlaces = comments.Any(comment => comment.Block is not null || comment.ReplyTo is not null);
        ExpectSource(source, namesPlaces, "`block` and `reply_to` of a comment need a `template`, the file they refer to. Use `quote` for new text.");
        ExpectOnce(input);
        var editor = new WordEditor(source is null ? null : Prepare(source, OfficeKind.Docx), images, source?.Template?.Styles, options.Language, options.ReviewAuthor);
        var blocks = new BlockChanges(editor);
        var review = new ChangeReview(editor);
        var values = new Values(input.Values);
        var notes = new List<string>();
        var (keeps, marker, tracks) = (true, false, false);
        editor.Comments.Plan(comments.Select(comment => new NewComment(comment.Block, comment.Quote, comment.Text, comment.ReplyTo)), editor.Blocks);
        if (source is not null)
        {
            var (tokens, controls) = editor.Parts.Fillable();
            keeps = Keeps(source, input.KeepTemplateContent, tokens.Count + controls.Count > 0);
            var hadContent = editor.HasContent;
            if (changesBlocks || changesGraphics || namesPlaces || reviews)
            {
                if (input.KeepTemplateContent == false)
                {
                    throw new DocumentException("Changes to blocks, tracked changes and comments build on the existing text, so they do not go with keep_template_content=false.");
                }

                keeps = true;
                review.Plan(input.AcceptChanges, input.RejectChanges);
                editor.RememberTables();
                editor.Reserve(Plan(input, blocks));
            }

            if (!keeps && (hasContent || input.KeepTemplateContent == false))
            {
                editor.Clear();
                if (hadContent)
                {
                    notes.Add("The body of the template was replaced. keep_template_content=true keeps it.");
                }
            }

            marker = hasContent && editor.HasMarker("content");
            if (keeps && hasContent && hadContent && !marker)
            {
                notes.Add("The new content follows after the existing one. `insert` puts it elsewhere, keep_template_content=false replaces the existing text.");
            }

            if (marker)
            {
                values.Set("content", input.Content);
            }

            editor.Fill(values, marker ? "content" : null);
            var changes = keeps && (changesText || (hasContent && !marker));
            tracks = changes && (input.TrackChanges ?? Revisions.AreSwitchedOn(editor.Parts));
            if (tracks)
            {
                editor.TrackChanges();
                notes.Add($"The changes are tracked under the name '{options.ReviewAuthor}'. The user accepts or rejects them in Word on the Review tab."
                    + (input.TrackChanges is null ? " This is how the document is set up, track_changes=false leaves them unmarked." : "")
                    + (input.Values is { Count: > 0 } ? " Filled placeholders are not tracked." : ""));
            }
            else if (changes && input.TrackChanges is null && source.Template is null)
            {
                notes.Add("The changes are not marked. Say so, and offer a version with track_changes=true if the user may want to review them.");
            }
        }

        if (input.TrackChanges == true && !tracks && !changesGraphics)
        {
            notes.Add("track_changes had no effect, because no existing text was changed or extended.");
        }

        editor.Comments.Attach(isLast: false, blocks, tracks);

        var replaced = input.Replace is null ? [] : editor.Replace(input.Replace, blocks.Doomed.ToHashSet());
        foreach (var (name, value) in input.ReplaceImages ?? [])
        {
            new PictureChanges(editor).Replace(name, Picture(value, images, options.Language));
        }

        ChangeGraphics(input, editor, notes);
        // Vor den Blöcken: Wandert der Verweis einer Note an eine andere Stelle, nimmt er ihren neuen Text mit.
        var sameNotes = (input.ChangeFootnotes ?? []).Where(entry => !editor.Notes.Change(Notes.Tidy(entry.Key), entry.Value, "change_footnotes")).Select(entry => Notes.Tidy(entry.Key)).ToList();
        if (sameNotes.Count > 0)
        {
            editor.Warnings.Add($"change_footnotes: note {string.Join(", ", sameNotes)} already has this text, so nothing was changed there.");
        }

        blocks.Apply();
        if (hasContent && !marker)
        {
            editor.Append(input.Content!, wholeDocument: source is null || !keeps);
        }

        editor.Insert();
        if (changesBlocks)
        {
            editor.KeepTablesApart();
        }

        var formats = new FormatChanges(editor, blocks.Successors);
        foreach (var (index, format) in (input.Format ?? []).Index())
        {
            formats.Apply(format, $"format[{index}]");
        }

        editor.Comments.Attach(isLast: true, blocks, tracks);
        review.Apply();
        review.Report(notes, editor.Warnings);
        editor.Removal.CleanUp(review.HasRemovedText);
        editor.Notes.CleanUp();
        if (editor.Parts.NoteMarks.Moved(editor.Parts.Body) is { } moved)
        {
            notes.Add(moved);
        }

        if (source is not null && (hasContent || changesBlocks || review.HasResolved) && editor.RefreshFields())
        {
            notes.Add("Word asks on opening whether to update the fields. Tell the user to confirm, so that the table of contents and cross-references match the new text.");
        }

        formats.NotFound.ForEach(text => replaced.TryAdd(text, 0));
        var result = new DocumentResult(editor.Save(input.Title));
        ReportFilling(result, values, replaced);
        result.Note("notes", notes);
        result.Note("warnings", editor.Warnings.Distinct());
        return result;
    }

    /// <summary>Ändert die Daten von Diagrammen und die Felder von SmartArt.</summary>
    private static void ChangeGraphics(CreateDocxInput input, WordEditor editor, List<string> notes)
    {
        var (package, main) = (editor.Parts.Package, editor.Parts.Main);
        XElement Block(int number, string place) => editor.Blocks[Selection.Parse($"{number}", editor.Blocks.Count, $"{place}.block", "blocks")[0] - 1].Node;
        static T Pick<T>(List<T> found, int number, string kind, string place, int block) => number >= 1 && number <= found.Count
            ? found[number - 1]
            : throw new DocumentException($"{place}: block {block} has {(found.Count == 0 ? $"no {kind} that can be changed" : $"only {found.Count} of them")}.");

        foreach (var (index, change) in (input.ChangeCharts ?? []).Index())
        {
            var place = $"change_charts[{index}]";
            new ChartEditor(package, Pick([.. WordParts.Charts(package, main, Block(change.Block, place))], change.Chart, "chart", place, change.Block), place).Apply(change);
        }

        var isRearranged = false;
        foreach (var (index, change) in (input.ChangeSmartart ?? []).Index())
        {
            var place = $"change_smartart[{index}]";
            isRearranged |= Pick([.. SmartArt.All(package, main, Block(change.Block, place))], change.Number, "SmartArt", place, change.Block).Write(change.Text, editor.Language, $"{place}.text");
        }

        if (isRearranged)
        {
            editor.Warnings.Add("A SmartArt has other boxes now. Word arranges them when it opens the file. Previews cannot show this SmartArt until the file was saved in Word. Tell the user.");
        }

        if ((input.TrackChanges == true || editor.Revisions is not null) && (input.ChangeCharts is { Count: > 0 } || input.ChangeSmartart is { Count: > 0 }))
        {
            notes.Add("Word cannot track changes to charts and SmartArt. They were changed directly. Tell the user.");
        }
    }

    public static DocumentResult CreateXlsx(CreateXlsxInput input, Source? source)
    {
        var arranges = input.DeleteSheets is { Count: > 0 } || input.SheetOrder is { Count: > 0 };
        if (input.Sheets is not { Count: > 0 } && (source is null || (input.Values is not { Count: > 0 } && !arranges)))
        {
            throw new DocumentException(source is null && input.Values is { Count: > 0 }
                ? "`values` needs a `template` with {{placeholders}}. Put cell contents into `sheets`."
                : "Pass `sheets`, or `values` together with `template`.");
        }

        ExpectSource(source, input.Values is { Count: > 0 }, "`values` needs a `template` with {{placeholders}}. Put cell contents into `sheets`.");
        var book = new WorkbookEditor(source is null ? null : Prepare(source, OfficeKind.Xlsx));
        var values = new Values(input.Values);
        if (source is not null)
        {
            book.Fill(values);
        }

        book.Apply(input.Sheets ?? []);
        if (input.DeleteSheets is { Count: > 0 } deleted)
        {
            book.DeleteSheets(deleted);
        }

        if (input.SheetOrder is { Count: > 0 } order)
        {
            book.OrderSheets(order);
        }

        book.SyncHeaders();
        book.ReportLost();
        var (errors, notes) = (new List<string>(), new List<string>());
        if (book.FormulaCells().Any())
        {
            book.ForgetResults();
            if (book.ReachesOutside())
            {
                notes.Add("The formulas use other files or services, so results appear once Excel opens the file.");
            }
            else
            {
                (errors, var open) = Calculator.Run(book);
                if (open > 0)
                {
                    notes.Add($"{open} formulas were not calculated here. Excel calculates them when it opens the file.");
                }
            }
        }

        var result = new DocumentResult(book.Save());
        ReportFilling(result, values, []);
        result.Note("formula_errors", errors.Take(30));
        result.Note("notes", notes);
        result.Note("warnings", book.Warnings.Distinct().Take(20));
        return result;
    }

    public static DocumentResult CreatePptx(CreatePptxInput input, Source? source, IReadOnlyDictionary<string, byte[]> images, DocumentsOptions options)
    {
        var slides = input.Slides ?? [];
        var copies = input.CopySlides ?? [];
        var changesSlides = copies.Count > 0 || input.ChangeShapes is { Count: > 0 } || input.AddShapes is { Count: > 0 } || input.ReplaceImages is { Count: > 0 }
            || !string.IsNullOrWhiteSpace(input.DeleteSlides) || !string.IsNullOrWhiteSpace(input.SlideOrder) || slides.Exists(slide => slide.AfterSlide is not null)
            || input.ChangeBackgrounds is { Count: > 0 };
        var fills = input.Values is { Count: > 0 } || input.Replace is { Count: > 0 };
        if (slides.Count == 0 && !fills && !changesSlides && ((input.Design is null && input.SlideSize is null) || source is null))
        {
            if (input.Pdf && source is not null)
            {
                // Ohne Änderung wäre die neue Präsentation nur eine Kopie.
                var only = new DocumentResult([]);
                AddPdf(only, new Presentation(Prepare(source, OfficeKind.Pptx)), input.Title ?? source.File.Name);
                return only;
            }

            throw new DocumentException("Pass `slides`, or together with `template` for example `design`, `slide_size`, `change_shapes`, `add_shapes`, `copy_slides`, `delete_slides`, `slide_order`, `replace` or `values`. To export an existing presentation, pass `template` and `pdf`.");
        }

        ExpectSource(source, fills, "`values` and `replace` need a `template` in which they are filled in.");
        ExpectSource(source, changesSlides, "Changes to existing slides need a `template`, the file that is edited.");
        if (changesSlides && input.KeepTemplateSlides == false)
        {
            throw new DocumentException("Changes to existing slides do not go with keep_template_slides=false.");
        }

        var editor = new PresentationEditor(source is null ? null : Prepare(source, OfficeKind.Pptx), images, options.Language);
        var values = new Values(input.Values);
        var notes = new List<string>();
        Dictionary<string, int> replaced = [];
        if (source is not null)
        {
            var existing = editor.SlideCount;
            if (!changesSlides && !Keeps(source, input.KeepTemplateSlides, editor.HasPlaceholders) && (slides.Count > 0 || input.KeepTemplateSlides == false))
            {
                editor.Clear();
                if (existing > 0)
                {
                    notes.Add($"The {existing} slides of the template were left out. keep_template_slides=true keeps them.");
                }
            }
            else if (existing > 0 && slides.Exists(slide => slide.AfterSlide is null))
            {
                notes.Add($"New slides without after_slide follow after the {existing} existing ones. keep_template_slides=false drops those.");
            }
        }

        if (copies.FindIndex(copy => copy.Slide < 1 || copy.Slide > editor.SlideCount) is var wrong and >= 0)
        {
            throw new DocumentException($"copy_slides[{wrong}].slide: {copies[wrong].Slide} is out of range. There are {editor.SlideCount} slides.");
        }

        var places = SlideOrder.Plan(
            editor.SlideCount, input.DeleteSlides, input.SlideOrder, [.. slides.Select(slide => slide.AfterSlide), .. copies.Select(copy => copy.AfterSlide ?? copy.Slide)], slides.Count);
        if (input.SlideSize is { } size)
        {
            // Vor allen anderen Änderungen, damit sich deren Maße schon auf das neue Format beziehen.
            Resize(editor, size, source, old => places.FindIndex(place => place.Old == old) + 1 is var number and > 0 ? PresentationEditor.SlideState.LabelOf(number, old) : null, notes);
        }

        var arrangement = editor.Arrangement();
        var design = new DeckDesign(editor);
        var backgrounds = new Backgrounds(editor, design);
        var copied = new List<XElement>();
        var addedShapes = new List<string>();
        // Neue Farben können Text unlesbar machen, der eigene feste Farben hat oder auf einer farbigen Fläche steht.
        var recolors = input.Design is not null || input.ChangeBackgrounds is { Count: > 0 } || slides.Exists(slide => slide.Background is not null)
            || (input.ChangeShapes ?? []).Cast<ShapeLookInput>().Concat(input.AddShapes ?? []).Any(ShapeLook.IsGiven);
        var readable = recolors ? new ReadableCheck(editor.Deck) : null;
        if (source is not null)
        {
            using var painter = new SlidePainter(editor.Deck);
            // Andere Schriften können auf jeder Folie mehr Platz brauchen.
            var affected = input.Design is { HeadingFont: not null } or { BodyFont: not null } or { ReplaceFonts.Count: > 0 } ? Enumerable.Range(1, Math.Min(editor.SlideCount, 100)) : [];
            var overflow = new OverflowCheck(painter, editor.Deck, [.. (input.ChangeShapes ?? []).Select(change => change.Slide), .. (input.AddShapes ?? []).Select(shape => shape.Slide), .. affected]);
            if (input.Design is { } look)
            {
                ApplyDesign(design, backgrounds, look);
                if (source.Template is { } template)
                {
                    notes.Add($"The design of the prepared template \"{template.Name}\" was changed. If the user did not ask for that, create the file again without `design`.");
                }
            }

            foreach (var (index, change) in (input.ChangeBackgrounds ?? []).Index())
            {
                foreach (var slide in editor.Deck.Select(change.Slides))
                {
                    backgrounds.Apply(
                        editor.Deck.Slides[slide - 1], change, PresentationEditor.SlideState.LabelOf(places.FindIndex(found => found.Old == slide) + 1 is var now and > 0 ? now : slide, slide), $"change_backgrounds[{index}]");
                }
            }

            editor.Fill(values);
            replaced = input.Replace is null ? [] : editor.Replace(input.Replace);
            var shapes = new ShapeChanges(editor);
            var parts = editor.Deck.Slides;
            foreach (var (index, copy) in copies.Index())
            {
                var (part, entry) = editor.Copy(parts[copy.Slide - 1]);
                copied.Add(entry);
                foreach (var (number, change) in (copy.Changes ?? []).Index())
                {
                    shapes.Apply(change, part, places.IndexOf(new SlidePlace(null, slides.Count + index)) + 1, $"copy_slides[{index}].changes[{number}]");
                }
            }

            foreach (var (index, change) in (input.ChangeShapes ?? []).Index())
            {
                shapes.Apply(change, $"change_shapes[{index}]", places.FindIndex(found => found.Old == change.Slide) + 1);
            }

            foreach (var (name, value) in input.ReplaceImages ?? [])
            {
                new SlidePictures(editor).Replace(name, Picture(value, images, options.Language));
            }

            // Zuletzt, damit der freie Platz so gesucht wird, wie die Folie nach den übrigen Änderungen aussieht.
            var additions = new ShapeAdditions(editor, painter, design);
            var newShapes = input.AddShapes ?? [];
            foreach (var (index, shape) in newShapes.Index())
            {
                var number = places.FindIndex(found => found.Old == shape.Slide) + 1;
                if (shape.Slide >= 1 && shape.Slide <= parts.Count && number == 0)
                {
                    throw new DocumentException($"add_shapes[{index}].slide: this call deletes slide {shape.Slide}. All slide numbers mean the template file as it is now.");
                }

                // Was derselbe Aufruf danach noch ohne Stelle auf diese Folie setzt, braucht auch Platz.
                var later = newShapes.Skip(index + 1).Where(other => other.Slide == shape.Slide && (other.Left is null || other.Top is null)).ToList();
                addedShapes.Add(additions.Apply(shape, $"add_shapes[{index}]", number, later));
            }

            // Was view_slides zu den geänderten Folien sagen würde, steht gleich in der Antwort. Ein Modell ohne Augen erführe es sonst nie.
            foreach (var (slide, hint) in overflow.New())
            {
                var subject = hint.Split(" needs ")[0];
                if (places.FindIndex(found => found.Old == slide) + 1 is var number and > 0
                    && PresentationEditor.SlideState.LabelOf(number, slide) is var label
                    && !editor.Warnings.Exists(warning => warning.StartsWith($"{label}: {subject} ", StringComparison.Ordinal)))
                {
                    editor.Warnings.Add($"{label}: {hint}. Shorten the text, pass a smaller font_size or give the shape more room.");
                }
            }
        }

        if (source is null && input.Design is not null)
        {
            ApplyDesign(design, backgrounds, input.Design);
        }

        var added = new List<XElement>();
        foreach (var (index, slide) in slides.Index())
        {
            var number = places.IndexOf(new SlidePlace(null, index)) + 1;
            var (part, entry) = editor.Add(slide, number);
            added.Add(entry);
            if (slide.Background is { } background)
            {
                backgrounds.Apply(part, background, PresentationEditor.SlideState.LabelOf(number, null), $"slides[{index}].background");
            }
            else if (input.Design?.Background?.HideGraphics == true)
            {
                editor.Deck.Package.Tree(part).Set("showMasterSp", 0);
            }
        }

        arrangement.Apply(places, [.. added, .. copied]);
        // Ein Text aus dem Master stünde sonst für jede Folie einzeln da.
        foreach (var same in (readable?.New(places) ?? []).GroupBy(entry => entry.Texts, entry => PresentationEditor.SlideState.LabelOf(entry.Slide, places[entry.Slide - 1].Old)))
        {
            editor.Warnings.Add($"{string.Join(", ", same)}: hard to read is now {same.Key}. Pass another font_color or fill for these shapes with change_shapes, or other design.colors.");
        }

        var result = new DocumentResult(editor.Save(input.Title ?? (source is null ? slides[0].Title : null)));
        ReportFilling(result, values, replaced);
        if (input.Pdf)
        {
            try
            {
                AddPdf(result, editor.Deck, input.Title ?? OfficeFile.OutputName(input.Filename, OfficeKind.Pptx));
            }
            catch (DocumentException problem)
            {
                // Die Präsentation selbst ist fertig und soll nicht verloren gehen.
                editor.Warnings.Add($"The presentation is stored, but there is no PDF: {problem.Message}");
            }
        }

        result.Note("added_shapes", addedShapes);
        result.Note("notes", notes.Concat(editor.Notes).Distinct());
        result.Note("warnings", editor.Warnings.Distinct());
        return result;
    }

    /// <param name="editor">Die Präsentation.</param>
    /// <param name="format">16:9 oder 4:3.</param>
    /// <param name="source">Die Vorlage. Ohne sie ist die Präsentation neu und noch leer.</param>
    /// <param name="label">Wie Meldungen eine Folie nennen.</param>
    /// <param name="notes">Nimmt Hinweise auf.</param>
    private static void Resize(PresentationEditor editor, string format, Source? source, Func<int, string?> label, List<string> notes)
    {
        var (deck, wide) = (editor.Deck, format == "4:3" ? 4 / 3.0 : 16 / 9.0);
        if (Math.Abs((deck.Width / (double)deck.Height) - wide) < 0.02)
        {
            if (source is not null)
            {
                notes.Add($"The slides already are {format}, {Box.Cm(deck.Width)} × {Box.Cm(deck.Height)} cm.");
            }

            return;
        }

        var width = (long)Math.Round(deck.Height * wide);
        if (source is null)
        {
            new SlideResize(deck).Apply(width);
            return;
        }

        new ResizeCheck(editor).Apply(width, label);
        if (source.Template is { } template)
        {
            notes.Add($"The prepared template \"{template.Name}\" has another slide size. If the user did not ask for {format}, create the file again without `slide_size`.");
        }
    }

    private static void AddPdf(DocumentResult result, Presentation deck, string title)
    {
        const int most = 20;
        using var painter = new SlidePainter(deck);
        var pdf = painter.Pdf(title);
        result.Pdf = pdf.Data;
        var notes = new List<string> { "The PDF is drawn without PowerPoint. Layout, colors, text, tables and charts are close to PowerPoint, most effects are missing. Text can be searched." };
        if (pdf.MissingFonts.Count > 0)
        {
            notes.Add($"Fonts not installed on this server: {string.Join(", ", pdf.MissingFonts)}. The PDF uses a similar font, so line breaks can differ. Tell the user.");
        }

        if (pdf.Hidden.Count > 0)
        {
            notes.Add($"Hidden slides are not in the PDF: {string.Join(", ", pdf.Hidden)}.");
        }

        notes.AddRange(pdf.Hints.GroupBy(entry => entry.Hint, entry => entry.Slide).Take(most).Select(same => $"Slide {string.Join(", ", same)}: {same.Key}"));
        result.Note("pdf_notes", notes);
    }

    private static void ApplyDesign(DeckDesign design, Backgrounds backgrounds, DesignInput input)
    {
        design.Apply(input);
        // Wer nur die Hintergrundfarbe nennt, erwartet sie auch dort, wo der Master ein Bild oder eine feste Farbe hat.
        var color = input.Colors?.Keys.Any(name => DeckColor.Slot(name) == "bg1") == true;
        if (input.Background is { } background)
        {
            backgrounds.ApplyToAll(background, input.Colors?.Keys.Any(name => DeckColor.Slot(name) == "tx1") == true);
        }
        else if (color)
        {
            backgrounds.UseDesignColor();
        }
    }
}

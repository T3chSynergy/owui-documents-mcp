using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Word;

/// <summary>Tauscht Bilder in Text, Kopf- und Fußzeilen aus oder löscht sie. Größe und Umbruch bleiben.</summary>
internal sealed partial class PictureChanges(WordEditor editor)
{
    private static readonly XNamespace W = Ns.W;

    private readonly Package _package = editor.Parts.Package;

    /// <param name="name">Name aus read_docx, z. B. image3.png.</param>
    /// <param name="data">Das neue Bild. Ohne neues Bild verschwindet das alte.</param>
    public void Replace(string name, byte[]? data)
    {
        name = Path.GetFileName(name.Trim());
        var uses = editor.Parts.TextRoots().SelectMany(entry => Pictures.Uses(_package, entry.Part, entry.Root, name).Select(use => (entry.Part, Use: use))).ToList();
        if (uses.Count == 0)
        {
            var known = editor.Parts.TextRoots().SelectMany(entry => Media.NamesIn(_package, entry.Part, entry.Root)).Distinct().ToList();
            throw new DocumentException($"replace_images: the document shows no image '{name}'. " + (known.Count == 0 ? "It has none." : $"It has: {string.Join(", ", known.Take(50))}"));
        }

        // In derselben Zeichnung kann das Bild mehrmals stehen, als neue und als alte Fassung für frühere Word-Versionen.
        foreach (var group in uses.GroupBy(entry => entry.Use.Ancestors(W + "r").Last()).ToList())
        {
            var (run, part) = (group.Key, group.First().Part);
            var ids = group.Select(entry => Pictures.IdOf(entry.Use)!).Distinct().ToList();
            var item = group.First().Use.Ancestors().First(node => node.Parent == run);
            run = Runs.Isolate(editor.Parts, item);
            var isTracked = editor.Revisions is not null && part == editor.Parts.Main && !run.Ancestors(W + "del").Any();
            if (data is null)
            {
                Delete(run, isTracked);
            }
            else if (isTracked)
            {
                var copy = editor.Copy(run).Single();
                run.AddAfterSelf(copy);
                Change(copy, part, name, data);
                editor.Revisions!.MarkInserted([copy]);
                editor.Revisions.DeleteInline(run);
            }
            else
            {
                Change(run, part, name, data);
            }

            ids.ForEach(id => Pictures.DropIfUnused(_package, part, id));
        }

        _package.RemoveUnused();
    }

    private void Delete(XElement run, bool isTracked)
    {
        var paragraph = run.Ancestors(W + "p").First();
        var isAlone = paragraph.Parent == editor.Parts.Body
            && new ParagraphText(_package, editor.Parts.Main, paragraph, editor.Parts.NoteMarks).Units.All(unit => unit.Run == run || string.IsNullOrWhiteSpace(unit.Text));
        if (isAlone)
        {
            editor.Removal.Delete([paragraph]);
        }
        else if (isTracked)
        {
            editor.Revisions!.DeleteInline(run);
        }
        else
        {
            run.Remove();
        }
    }

    private void Change(XElement run, string part, string name, byte[] data)
    {
        var info = ImageInfo.Read(data);
        var id = Pictures.Add(_package, part, data, info);
        foreach (var use in Pictures.Uses(_package, part, run, name))
        {
            Pictures.Point(use, id);
            if (use.Name.LocalName == "blip")
            {
                Resize(use, info);
            }
            else if (use.Parent?.Get("style") is { } style)
            {
                use.Parent.Set("style", Resized(style, info));
            }
        }
    }

    private static void Resize(XElement blip, ImageInfo info)
    {
        var picture = blip.Ancestors(Ns.Pic + "pic").FirstOrDefault();
        var size = picture?.Element(Ns.Pic + "spPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext");
        var frame = blip.Ancestors().FirstOrDefault(node => node.Name == Ns.Wp + "inline" || node.Name == Ns.Wp + "anchor");
        var isAlone = picture is not null && picture.Parent?.Name == Ns.A + "graphicData";
        var (width, height) = isAlone && frame?.Element(Ns.Wp + "extent") is { } extent
            ? Pictures.Fit(info, extent.Long("cx", 1), extent.Long("cy", 1)) : Pictures.Fit(info, size.Long("cx", 1), size.Long("cy", 1));
        foreach (var box in new[] { size, isAlone ? frame?.Element(Ns.Wp + "extent") : null }.OfType<XElement>())
        {
            box.Set("cx", width);
            box.Set("cy", height);
        }

        if (isAlone)
        {
            frame?.Element(Ns.Wp + "docPr")?.Set("descr", null);
        }

        picture?.Element(Ns.Pic + "nvPicPr")?.Element(Ns.Pic + "cNvPr")?.Set("descr", null);
    }

    /// <summary>In älteren Dateien steht die Größe in einem Text wie "width:100pt;height:50pt".</summary>
    private static string Resized(string style, ImageInfo info)
    {
        const double EmuPerPoint = 12_700;

        var (width, height) = (Width().Match(style), Height().Match(style));
        if (!width.Success || !height.Success)
        {
            return style;
        }

        static long Emu(Match match) => (long)(double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) * EmuPerPoint);
        static string Points(long emu) => (emu / EmuPerPoint).ToString("0.##", CultureInfo.InvariantCulture);
        var fitted = Pictures.Fit(info, Math.Max(1, Emu(width)), Math.Max(1, Emu(height)));
        return Height().Replace(Width().Replace(style, $"width:{Points(fitted.Width)}pt"), $"height:{Points(fitted.Height)}pt");
    }

    [GeneratedRegex(@"(?<![-\w])width:([0-9]{1,5}(?:\.[0-9]+)?)pt")]
    private static partial Regex Width();

    [GeneratedRegex(@"(?<![-\w])height:([0-9]{1,5}(?:\.[0-9]+)?)pt")]
    private static partial Regex Height();
}

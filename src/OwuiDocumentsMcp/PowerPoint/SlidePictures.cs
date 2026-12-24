using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.PowerPoint;

/// <summary>Tauscht Bilder auf Folien, Layouts und Mastern aus oder löscht sie. Ihr Platz bleibt.</summary>
internal sealed class SlidePictures(PresentationEditor editor)
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace P = Ns.P;

    private Package Package => editor.Deck.Package;

    /// <param name="name">Name aus read_pptx, z. B. image3.png.</param>
    /// <param name="data">Das neue Bild. Ohne neues Bild verschwindet das alte.</param>
    public void Replace(string name, byte[]? data)
    {
        name = Path.GetFileName(name.Trim());
        var slides = editor.Deck.Slides;
        var parts = slides.Concat(editor.Deck.Layouts.Select(layout => layout.Part)).Concat(editor.Deck.Layouts.Select(layout => layout.Master)).Distinct().ToList();
        var uses = parts.SelectMany(part => Pictures.Uses(Package, part, Package.Tree(part), name).Select(use => (Part: part, Use: use))).ToList();
        if (uses.Count == 0)
        {
            var known = parts.SelectMany(part => Media.NamesIn(Package, part, Package.Tree(part))).Distinct().ToList();
            throw new DocumentException($"replace_images: no slide, layout or master shows an image '{name}'. " + (known.Count == 0 ? "There are none." : $"There are: {string.Join(", ", known.Take(50))}"));
        }

        foreach (var group in uses.GroupBy(entry => entry.Part))
        {
            var id = data is null ? "" : Pictures.Add(Package, group.Key, data, ImageInfo.Read(data));
            var old = group.Select(entry => Pictures.IdOf(entry.Use)!).Distinct().ToList();
            foreach (var use in group.Select(entry => entry.Use).Where(use => use.Ancestors().Last().Name.Namespace == P))
            {
                if (data is null)
                {
                    Delete(group.Key, use);
                }
                else
                {
                    Show(group.Key, use, id, ImageInfo.Read(data));
                }
            }

            old.ForEach(entry => Pictures.DropIfUnused(Package, group.Key, entry));
        }

        Package.RemoveUnused();
    }

    private static XElement? PictureOf(XElement use) => use.Name == A + "blip" && use.Parent?.Parent is { } node && node.Name == P + "pic" ? node : null;

    private void Show(string part, XElement use, string id, ImageInfo info)
    {
        Pictures.Point(use, id);
        if (PictureOf(use) is not { } picture)
        {
            return; // Als Füllung oder Hintergrund bedeckt das Bild weiter dieselbe Fläche.
        }

        var shape = new Shape(picture);
        picture.Descendants(P + "cNvPr").First().Set("descr", null);
        var box = editor.Deck.Position(shape, editor.Deck.LayoutOf(part));
        if (box is { Width: > 0, Height: > 0 })
        {
            var (width, height) = Pictures.Fit(info, box.Width, box.Height);
            ShapeChanges.Place(shape, new Box(box.Left + ((box.Width - width) / 2), box.Top + ((box.Height - height) / 2), width, height));
        }
    }

    private void Delete(string part, XElement use)
    {
        if (PictureOf(use) is { } picture)
        {
            var tree = Presentation.Tree(Package.Tree(part))!;
            new ShapeChanges(editor).Delete(part, tree, new Shape(picture));
        }
        else if (use.Ancestors(P + "bg").FirstOrDefault() is { } background)
        {
            background.Remove();
        }
        else if (use.Parent is { } fill && fill.Name == A + "blipFill")
        {
            fill.ReplaceWith(new XElement(A + "noFill"));
        }
        else if (use.Ancestors().FirstOrDefault(node => node.Name.LocalName is "buBlip" or "pict") is { } bullet)
        {
            bullet.Remove();
        }
    }
}

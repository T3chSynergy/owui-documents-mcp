using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>
/// Die Bilder einer Präsentation, für alle Folien nur einmal gelesen. In einem PDF steht ein Logo oder Hintergrund
/// dadurch auch nur einmal, statt auf jeder Seite neu.
/// </summary>
internal sealed class ImageCache(Package package) : IDisposable
{
    private const float EmuPerPoint = 12_700;

    /// <summary>Bilder werden nur so groß gelesen, wie eine Folie sie höchstens zeigt.</summary>
    private const int LongestImage = 2048;
    private const long MaxImagePixels = 60_000_000;

    private readonly Dictionary<string, (SKImage Image, SKSize Size)?> _images = [];
    private long _pixels;

    public void Dispose()
    {
        foreach (var image in _images.Values)
        {
            image?.Image.Dispose();
        }

        _images.Clear();
    }

    /// <summary>Ein Bild mit seiner natürlichen Größe in Punkt, oder null, wenn es sich nicht lesen lässt.</summary>
    public (SKImage Image, SKSize Size)? Load(string part)
    {
        if (_images.TryGetValue(part, out var known))
        {
            return known;
        }

        try
        {
            var data = package.Read(part);
            using var bitmap = PictureConverter.Load(data, LongestImage);
            var size = ImageInfo.TryRead(data) is { } info ? new SKSize(info.WidthEmu / EmuPerPoint, info.HeightEmu / EmuPerPoint) : new SKSize(bitmap.Width * 0.75f, bitmap.Height * 0.75f);
            if (_pixels > MaxImagePixels)
            {
                Dispose();
                _pixels = 0;
            }

            _pixels += (long)bitmap.Width * bitmap.Height;
            return _images[part] = (SKImage.FromBitmap(bitmap), size);
        }
        catch (DocumentException)
        {
            return _images[part] = null;
        }
    }
}

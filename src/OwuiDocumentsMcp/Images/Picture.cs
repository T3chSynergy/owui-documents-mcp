using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.Images;

/// <summary>Ein Bild, das sich das Modell ansieht.</summary>
internal sealed record Picture(string Name, string MimeType, byte[] Data);

/// <summary>Bringt Bilder in ein Format, das Office oder das Modell versteht.</summary>
internal static class PictureConverter
{
    /// <summary>Größer verkleinern die Anbieter der Modelle Bilder ohnehin.</summary>
    private const int LongestForModel = 2048;

    private const int MaxPixels = 60_000_000;
    private const int MaxPngBytes = 1024 * 1024;

    /// <summary>Office zeigt PNG, JPEG, GIF und BMP. Aus SVG und WebP wird ein PNG.</summary>
    public static byte[] ForDocument(byte[] data)
    {
        if (SvgImage.IsSvg(data))
        {
            return SvgImage.ToPng(data);
        }

        if (!IsWebP(data))
        {
            return data;
        }

        using var bitmap = Decode(data, int.MaxValue, out _, out _);
        using var png = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return png.ToArray();
    }

    /// <summary>
    /// PNG oder JPEG in vernünftiger Größe. Jedes Bild wird dafür einmal ganz gelesen, denn ein beschädigtes ließe beim
    /// Anbieter des Modells jede weitere Anfrage des Chats scheitern.
    /// </summary>
    public static Picture ForModel(string name, byte[] data)
    {
        if (SvgImage.IsSvg(data))
        {
            data = SvgImage.ToPng(data);
        }

        using var bitmap = Decode(data, LongestForModel, out var format, out var isUnchanged);
        var scale = Math.Min(1f, LongestForModel / (float)Math.Max(bitmap.Width, bitmap.Height));
        if (scale == 1 && isUnchanged && bitmap.AlphaType == SKAlphaType.Opaque && format is SKEncodedImageFormat.Png or SKEncodedImageFormat.Jpeg)
        {
            return new Picture(name, format == SKEncodedImageFormat.Png ? "image/png" : "image/jpeg", data);
        }

        // Durchsichtige Flächen sehen manche Modelle schwarz. Im Dokument liegt meist Weiß dahinter.
        var size = new SKImageInfo(Math.Max(1, (int)(bitmap.Width * scale)), Math.Max(1, (int)(bitmap.Height * scale)), SKColorType.Rgba8888, SKAlphaType.Opaque);
        using var surface = SKSurface.Create(size)!;
        surface.Canvas.Clear(SKColors.White);
        using (var image = SKImage.FromBitmap(bitmap))
        {
            surface.Canvas.DrawImage(image, new SKRect(0, 0, size.Width, size.Height), new SKSamplingOptions(SKFilterMode.Linear, SKMipmapMode.Linear));
        }

        return Encode(name, surface);
    }

    /// <summary>Ein Bild zum Zeichnen, höchstens etwa so groß wie angegeben.</summary>
    public static SKBitmap Load(byte[] data, int longest) => Decode(SvgImage.IsSvg(data) ? SvgImage.ToPng(data) : data, longest, out _, out _);

    /// <summary>PNG, bei Fotos JPEG, weil ein PNG dann mehrere MB groß würde.</summary>
    public static Picture Encode(string name, SKSurface surface)
    {
        using var pixels = surface.PeekPixels()!;
        using var png = pixels.Encode(SKEncodedImageFormat.Png, 100)!;
        if (png.Size <= MaxPngBytes)
        {
            return new Picture(name, "image/png", png.ToArray());
        }

        using var jpeg = pixels.Encode(SKEncodedImageFormat.Jpeg, 90)!;
        return new Picture(name, "image/jpeg", jpeg.ToArray());
    }

    private static bool IsWebP(ReadOnlySpan<byte> data) => data.Length > 12 && data.StartsWith("RIFF"u8) && data[8..12].SequenceEqual("WEBP"u8);

    private static SKBitmap Decode(byte[] data, int longest, out SKEncodedImageFormat format, out bool isUnchanged)
    {
        using var content = SKData.CreateCopy(data);
        using var codec = SKCodec.Create(content) ?? throw new DocumentException("Only PNG, JPEG, GIF, BMP, WebP and SVG can be read. Ask the user to save it as PNG.");
        // Große Fotos (JPEG) lassen sich gleich verkleinert lesen.
        var scale = Math.Min(1f, longest / (float)Math.Max(codec.Info.Width, codec.Info.Height));
        var size = codec.GetScaledDimensions(scale);
        if (size.Width <= 0 || size.Height <= 0 || (long)size.Width * size.Height > MaxPixels)
        {
            throw new DocumentException($"The image has too many pixels ({codec.Info.Width} × {codec.Info.Height}).");
        }

        var info = new SKImageInfo(size.Width, size.Height, SKColorType.Rgba8888, codec.Info.AlphaType == SKAlphaType.Opaque ? SKAlphaType.Opaque : SKAlphaType.Premul);
        var bitmap = new SKBitmap(info);
        var result = codec.GetPixels(info, bitmap.GetPixels());
        if (result is not (SKCodecResult.Success or SKCodecResult.IncompleteInput))
        {
            bitmap.Dispose();
            throw new DocumentException("The image is damaged.");
        }

        (format, isUnchanged) = (codec.EncodedFormat, result == SKCodecResult.Success && size.Width == codec.Info.Width && size.Height == codec.Info.Height);
        return bitmap;
    }
}

using System.Buffers.Binary;

namespace OwuiDocumentsMcp.Office;

/// <summary>Format und Größe eines Bildes, gelesen aus seinen ersten Bytes. Das Bild selbst wird nie dekodiert.</summary>
internal sealed record ImageInfo(string Extension, string MimeType, int Width, int Height, double DpiX, double DpiY)
{
    private const double EmuPerInch = 914_400;

    /// <summary>Natürliche Größe in der Office-Einheit EMU.</summary>
    public long WidthEmu => (long)(Width / DpiX * EmuPerInch);

    public long HeightEmu => (long)(Height / DpiY * EmuPerInch);

    public static ImageInfo Read(byte[] data) =>
        TryRead(data) ?? throw new DocumentException("Only PNG, JPEG, GIF, BMP, WebP and SVG images can be placed in a document.");

    /// <summary>Nichts, wenn das Format unbekannt oder die Datei beschädigt ist.</summary>
    public static ImageInfo? TryRead(byte[] data)
    {
        ImageInfo? found = null;
        try
        {
            found = Png(data) ?? Jpeg(data) ?? Gif(data) ?? Bmp(data);
        }
        catch (ArgumentOutOfRangeException)
        {
            // Die Datei ist abgeschnitten.
        }

        return found is { Width: > 0, Height: > 0 } ? found : null;
    }

    private static double Dpi(double value) => value is >= 20 and <= 2400 ? value : 96;

    private static ImageInfo? Png(ReadOnlySpan<byte> data)
    {
        if (!data.StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]))
        {
            return null;
        }

        var (width, height) = (Big32(data, 16), Big32(data, 20));
        double x = 96, y = 96;
        for (var position = 8; position + 12 <= data.Length;)
        {
            var length = Big32(data, position);
            var type = data.Slice(position + 4, 4);
            if (type.SequenceEqual("pHYs"u8) && data[position + 16] == 1)
            {
                x = Dpi(Big32(data, position + 8) * 0.0254);
                y = Dpi(Big32(data, position + 12) * 0.0254);
            }

            if (length < 0 || type.SequenceEqual("IDAT"u8))
            {
                break;
            }

            position += length + 12;
        }

        return new ImageInfo("png", "image/png", width, height, x, y);
    }

    private static ImageInfo? Jpeg(ReadOnlySpan<byte> data)
    {
        if (!data.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xD8, 0xFF]))
        {
            return null;
        }

        double x = 96, y = 96;
        for (var position = 2; position + 4 <= data.Length;)
        {
            if (data[position] != 0xFF)
            {
                return null;
            }

            var marker = data[position + 1];
            if (marker == 0xFF)
            {
                position++;
                continue;
            }

            var length = BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position + 2, 2));
            if (marker == 0xE0 && data.Slice(position + 4, 4).SequenceEqual("JFIF"u8) && data[position + 11] is 1 or 2)
            {
                var factor = data[position + 11] == 2 ? 2.54 : 1;
                x = Dpi(BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position + 12, 2)) * factor);
                y = Dpi(BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position + 14, 2)) * factor);
            }

            // SOF0 bis SOF15 enthalten die Größe, ausgenommen die Tabellen C4, C8 und CC.
            if (marker is >= 0xC0 and <= 0xCF and not (0xC4 or 0xC8 or 0xCC))
            {
                var height = BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position + 5, 2));
                var width = BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position + 7, 2));
                return new ImageInfo("jpg", "image/jpeg", width, height, x, y);
            }

            position += length + 2;
        }

        return null;
    }

    private static ImageInfo? Gif(ReadOnlySpan<byte> data) =>
        data.StartsWith("GIF8"u8)
            ? new ImageInfo(
                "gif",
                "image/gif",
                BinaryPrimitives.ReadUInt16LittleEndian(data.Slice(6, 2)),
                BinaryPrimitives.ReadUInt16LittleEndian(data.Slice(8, 2)),
                96,
                96)
            : null;

    private static ImageInfo? Bmp(ReadOnlySpan<byte> data) =>
        data.StartsWith("BM"u8)
            ? new ImageInfo(
                "bmp",
                "image/bmp",
                BinaryPrimitives.ReadInt32LittleEndian(data.Slice(18, 4)),
                Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(data.Slice(22, 4))),
                96,
                96)
            : null;

    private static int Big32(ReadOnlySpan<byte> data, int position) =>
        BinaryPrimitives.ReadInt32BigEndian(data.Slice(position, 4));
}

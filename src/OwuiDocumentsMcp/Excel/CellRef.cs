using System.Globalization;
using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Ein rechteckiger Zellbereich, alle Angaben einschließlich und ab 1 gezählt.</summary>
internal readonly record struct Area(int Top, int Left, int Bottom, int Right)
{
    public long Size => (Bottom - Top + 1L) * (Right - Left + 1L);

    public bool Contains(int row, int column) => row >= Top && row <= Bottom && column >= Left && column <= Right;

    public override string ToString()
    {
        var (first, last) = (CellRef.Address(Top, Left), CellRef.Address(Bottom, Right));
        return first == last ? first : $"{first}:{last}";
    }
}

/// <summary>Zelladressen wie B12 und Bereiche wie A1:C10.</summary>
internal static partial class CellRef
{
    public const int MaxRow = 1_048_576;
    public const int MaxColumn = 16_384;

    public static string ColumnName(int column)
    {
        var name = "";
        for (; column > 0; column = (column - 1) / 26)
        {
            name = (char)('A' + (column - 1) % 26) + name;
        }

        return name;
    }

    /// <summary>Nummer einer Spalte. Unzulässige Namen ergeben 0.</summary>
    public static int ColumnNumber(string name)
    {
        var number = 0;
        foreach (var letter in name)
        {
            var value = char.ToUpperInvariant(letter) - 'A' + 1;
            if (value is < 1 or > 26 || number > MaxColumn)
            {
                return 0;
            }

            number = number * 26 + value;
        }

        return number <= MaxColumn ? number : 0;
    }

    public static string Address(int row, int column) =>
        string.Create(CultureInfo.InvariantCulture, $"{ColumnName(column)}{row}");

    public static (int Row, int Column) Split(string address)
    {
        var match = Cell().Match(address.Trim());
        if (!match.Success)
        {
            throw new DocumentException($"'{address}' is not a cell address such as B12.");
        }

        var (row, column) = (int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture), ColumnNumber(match.Groups[1].Value));
        return row <= MaxRow && column > 0
            ? (row, column)
            : throw new DocumentException($"{address} lies outside of an Excel sheet.");
    }

    public static Area Bounds(string area)
    {
        var parts = area.Split(':');
        if (parts.Length > 2 || parts.Any(string.IsNullOrWhiteSpace))
        {
            throw new DocumentException($"'{area}' is not a range such as A1:C10.");
        }

        if (Columns().IsMatch(area.Trim()))
        {
            throw new DocumentException(
                $"'{area}' needs row numbers, for example {parts[0].Trim('$', ' ')}2:{parts[^1].Trim('$', ' ')}50.");
        }

        var (first, last) = (Split(parts[0]), Split(parts[^1]));
        return new Area(
            Math.Min(first.Row, last.Row),
            Math.Min(first.Column, last.Column),
            Math.Max(first.Row, last.Row),
            Math.Max(first.Column, last.Column));
    }

    /// <summary>Teil der Bereichsangabe nach dem Blattnamen, z. B. B2:B9 aus Umsatz!B2:B9.</summary>
    public static string WithoutSheet(string area) => area[(area.LastIndexOf('!') + 1)..];

    public static string QuotedSheet(string sheet) => $"'{sheet.Replace("'", "''", StringComparison.Ordinal)}'";

    [GeneratedRegex(@"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")]
    private static partial Regex Cell();

    [GeneratedRegex(@"^\$?[A-Za-z]{1,3}(:\$?[A-Za-z]{1,3})?$")]
    private static partial Regex Columns();
}

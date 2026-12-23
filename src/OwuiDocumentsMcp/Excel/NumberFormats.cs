using System.Globalization;
using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Zahlenformate von Excel und die Umrechnung zwischen Datum und Zahl.</summary>
internal static partial class NumberFormats
{
    /// <summary>Eingebaute Formate, die in der Datei nur als Nummer stehen.</summary>
    public static readonly IReadOnlyDictionary<int, string> BuiltIn = new Dictionary<int, string>
    {
        [0] = "General",
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [5] = "\"$\"#,##0_);(\"$\"#,##0)",
        [6] = "\"$\"#,##0_);[Red](\"$\"#,##0)",
        [7] = "\"$\"#,##0.00_);(\"$\"#,##0.00)",
        [8] = "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [12] = "# ?/?",
        [13] = "# ??/??",
        [14] = "mm-dd-yy",
        [15] = "d-mmm-yy",
        [16] = "d-mmm",
        [17] = "mmm-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "h:mm",
        [21] = "h:mm:ss",
        [22] = "m/d/yy h:mm",
        [37] = "#,##0_);(#,##0)",
        [38] = "#,##0_);[Red](#,##0)",
        [39] = "#,##0.00_);(#,##0.00)",
        [40] = "#,##0.00_);[Red](#,##0.00)",
        [41] = "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
        [42] = "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
        [43] = "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
        [44] = "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mmss.0",
        [48] = "##0.0E+0",
        [49] = "@",
    };

    public static bool IsDate(string code) => DateLetters().IsMatch(Literals().Replace(code.Split(';')[0], ""));

    private static bool IsDuration(string code) => Duration().IsMatch(code);

    /// <summary>Zeigt eine Zahl mit Datumsformat als Datum, Uhrzeit oder Dauer.</summary>
    public static string? ShowDate(double number, string code, bool date1904)
    {
        if (IsDuration(code))
        {
            var span = TimeSpan.FromSeconds(Math.Round(number * 86_400));
            return string.Create(CultureInfo.InvariantCulture, $"{(long)span.TotalHours}:{Math.Abs(span.Minutes):00}:{Math.Abs(span.Seconds):00}");
        }

        if (number is < 0 or > 2_958_465.99999)
        {
            return null;
        }

        if (number < 1 && !date1904)
        {
            return DateTime.MinValue.AddSeconds(Math.Round(number * 86_400)).ToString("HH:mm:ss", CultureInfo.InvariantCulture);
        }

        var start = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 30);
        // Excel zählt einen 29. Februar 1900 mit, den es nicht gab.
        var days = !date1904 && number < 60 ? number + 1 : number;
        var moment = start.AddDays(Math.Floor(days)).AddSeconds(Math.Round((days - Math.Floor(days)) * 86_400));
        return moment.ToString(moment.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
    }

    /// <summary>Datum im Format 2026-01-31 oder 2026-01-31T14:30, andere Texte ergeben null.</summary>
    public static (double Number, bool HasTime)? ParseDate(string text, bool date1904)
    {
        string[] formats =
            ["yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd HH:mm", "yyyy-MM-dd HH:mm:ss"];
        if (text.Length < 10
            || !DateTime.TryParseExact(text, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment)
            || moment < new DateTime(1904, 1, 1))
        {
            return null;
        }

        var start = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 30);
        return ((moment - start).TotalDays, text.Length > 10);
    }

    [GeneratedRegex("\"[^\"]*\"|\\\\.|_.|\\[(?!h|hh|m|mm|s|ss\\])[^\\]]*\\]", RegexOptions.IgnoreCase)]
    private static partial Regex Literals();

    [GeneratedRegex("[dmhysDMHYS]")]
    private static partial Regex DateLetters();

    [GeneratedRegex(@"\[(h+|m+|s+)\]", RegexOptions.IgnoreCase)]
    private static partial Regex Duration();
}

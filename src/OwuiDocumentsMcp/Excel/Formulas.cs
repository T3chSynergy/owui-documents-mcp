using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>Formeln prüfen, die ein Modell schreibt, sie lesbar zeigen und ihre Bezüge verschieben.</summary>
internal static partial class Formulas
{
    private const string Cell = @"(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})";

    /// <summary>
    /// Bringt eine Formel in die Form, in der Excel sie speichert (ohne "="). Eine Warnung ist möglich.
    /// </summary>
    /// <param name="formula">Formel, wie das Modell sie schreibt.</param>
    /// <param name="where">Ort für die Meldung, z. B. Umsatz!B7.</param>
    /// <param name="ownFunctions">Namen aus der Arbeitsmappe, die wie Funktionen aufgerufen werden dürfen.</param>
    public static (string Formula, string? Warning) Prepare(string formula, string where, ICollection<string>? ownFunctions = null)
    {
        List<FormulaToken> tokens;
        try
        {
            tokens = FormulaTokenizer.Split(formula);
        }
        catch (FormatException error)
        {
            throw new DocumentException($"{where}: '{formula}' is not a valid formula ({error.Message}).", error);
        }

        if (tokens.All(token => token.Part == FormulaPart.Space))
        {
            throw new DocumentException($"{where}: the formula is empty.");
        }

        if (!FormulaTokenizer.IsBalanced(tokens))
        {
            throw new DocumentException($"{where}: '{formula}' has unbalanced brackets.");
        }

        string? warning = null;
        var open = new Stack<FormulaPart>();
        var result = new List<string>();
        foreach (var token in tokens)
        {
            var value = token.Value;
            if (token.Opens)
            {
                open.Push(token.Part);
            }

            switch (token.Part)
            {
                case FormulaPart.Function:
                    var name = CheckFunction(value[..^1], where, ownFunctions);
                    value = ExcelFunctions.StoredName(name) + "(";
                    if (ExcelFunctions.Spilling.Contains(name))
                    {
                        warning = $"{where}: {name} returns several cells. Excel may show only the first one until the user "
                            + "confirms the formula once. Prefer ordinary formulas where possible.";
                    }

                    break;
                case FormulaPart.Close:
                    open.Pop();
                    break;
                case FormulaPart.RowSeparator when !open.Contains(FormulaPart.Array):
                    throw new DocumentException($"{where}: separate arguments with commas, not semicolons: '{formula}'");
                case FormulaPart.Error:
                    throw new DocumentException($"{where}: the formula contains the error value {value}.");
                case FormulaPart.Reference when value.StartsWith('['):
                    throw new DocumentException($"{where}: use cell addresses such as C2 instead of {value}.");
                case FormulaPart.Reference when OtherBook().Match(value) is { Success: true } book
                    && !book.Groups[1].Value.All(char.IsAsciiDigit):
                    throw new DocumentException($"{where}: a formula cannot refer to another file ({book.Groups[1].Value}).");
            }

            result.Add(ThisRow().Replace(value, "[[#This Row],[$1]]"));
        }

        var ranges = Operands(tokens);
        if (tokens.Index().Any(token => ranges.Contains(token.Index) && IsRange(token.Item.Value)))
        {
            warning ??= $"{where}: Excel uses only one cell of a range next to an operator, so '{formula}' does not cover the whole range. "
                + "Use SUMPRODUCT or one formula per row.";
        }

        if (DateText().IsMatch(formula))
        {
            warning ??= $"{where}: date patterns in TEXT depend on the language of Excel (German Excel expects TT.MM.JJJJ). "
                + "Prefer a cell with the date itself and `number_formats`.";
        }

        return (string.Concat(result), warning);
    }

    /// <summary>
    /// Stellen der Bezüge, mit denen ein Rechenzeichen arbeitet. Steht dort ein Bereich wie in A1:A9*2, nimmt Excel nur
    /// die Zelle aus der eigenen Zeile oder Spalte, außer in Funktionen aus <see cref="WorksOnArrays"/>.
    /// </summary>
    public static HashSet<int> Operands(IReadOnlyList<FormulaToken> tokens)
    {
        var found = new HashSet<int>();
        var open = new Stack<bool>();
        FormulaPart Neighbour(int at, int step)
        {
            do
            {
                at += step;
            }
            while (at >= 0 && at < tokens.Count && tokens[at].Part == FormulaPart.Space);
            return at >= 0 && at < tokens.Count ? tokens[at].Part : FormulaPart.Space;
        }

        for (var at = 0; at < tokens.Count; at++)
        {
            var token = tokens[at];
            if (token.Opens)
            {
                open.Push((open.TryPeek(out var outer) && outer)
                    || (token.Part == FormulaPart.Function && WorksOnArrays.Contains(Display(token.Value[..^1]))));
            }
            else if (token.Part == FormulaPart.Close)
            {
                open.TryPop(out _);
            }
            else if (token.Part == FormulaPart.Reference && !(open.TryPeek(out var inside) && inside)
                && (Neighbour(at, -1) is FormulaPart.Infix or FormulaPart.Prefix || Neighbour(at, 1) is FormulaPart.Infix or FormulaPart.Percent))
            {
                found.Add(at);
            }
        }

        return found;
    }

    /// <summary>Funktionen, die ihre Argumente Zelle für Zelle ausrechnen, z. B. SUMPRODUCT((A1:A9="x")*B1:B9).</summary>
    public static readonly HashSet<string> WorksOnArrays = new(["SUMPRODUCT", "MMULT", "MDETERM", "MINVERSE"], StringComparer.OrdinalIgnoreCase);

    /// <summary>Ob der Bezug mehr als eine Zelle umfasst.</summary>
    private static bool IsRange(string reference) =>
        Reference().Match(reference) is { Success: true } match && (match.Groups[7].Success || !match.Groups[3].Success);

    /// <summary>Ob die Zelle wirklich eine Formel hat. LibreOffice schreibt für unlesbare ein leeres Element.</summary>
    public static bool HasFormula(XElement cell) =>
        cell.Element(Ns.S + "f") is { } node && (node.Value.Length > 0 || node.Get("t") is "array" or "dataTable" or "shared");

    private static string CheckFunction(string written, string where, ICollection<string>? ownFunctions)
    {
        var name = Display(written).ToUpperInvariant();
        if (ExcelFunctions.Known.Contains(name) || ExcelFunctions.Outside.Contains(name))
        {
            if (ExcelFunctions.Outside.Contains(name))
            {
                throw new DocumentException($"{where}: {name} is not allowed because it contacts other systems.");
            }

            return ExcelFunctions.Lambdas.Contains(name)
                ? throw new DocumentException($"{where}: {name} cannot be written. Use helper cells instead.")
                : name;
        }

        if (ExcelFunctions.German.TryGetValue(name, out var english))
        {
            throw new DocumentException(
                $"{where}: formulas need English function names. Use {english} instead of {name}, with commas between "
                + "arguments. Excel shows them in the user's language.");
        }

        return ownFunctions?.Contains(written.ToLowerInvariant()) == true
            ? written
            : throw new DocumentException($"{where}: Excel has no function {name}.");
    }

    /// <summary>Die Formel, wie Excel sie anzeigt, ohne die Präfixe aus der Datei.</summary>
    public static string Display(string formula) => StoragePrefix().Replace(formula, "");

    /// <summary>Ob die Formel andere Dateien oder Dienste verwendet.</summary>
    public static bool ReachesOutside(string formula) =>
        OtherBook().IsMatch(formula)
        || FunctionCall().Matches(Display(formula)).Any(match => ExcelFunctions.Outside.Contains(match.Groups[1].Value));

    /// <summary>
    /// Eine Form ohne feste Position. Zwei Zellen haben genau dann dieselbe, wenn die eine die nach unten oder rechts
    /// ausgefüllte Kopie der anderen ist.
    /// </summary>
    public static string Pattern(string formula, int row, int column) =>
        MapReferences(formula, match =>
        {
            string Corner(int group)
            {
                var number = CellRef.ColumnNumber(match.Groups[group + 1].Value);
                var line = int.Parse(match.Groups[group + 3].Value, CultureInfo.InvariantCulture);
                var left = match.Groups[group].Length > 0 ? $"C{number}" : $"C[{number - column}]";
                return (match.Groups[group + 2].Length > 0 ? $"R{line}" : $"R[{line - row}]") + left;
            }

            string Edge(string end, bool isColumn)
            {
                var (kind, number, own) = isColumn ? ("C", CellRef.ColumnNumber(end.TrimStart('$')), column) : ("R", Line(end), row);
                return end.StartsWith('$') ? $"{kind}{number}" : $"{kind}[{number - own}]";
            }

            if (!match.Groups[3].Success)
            {
                return Ends(match, Edge);
            }

            var second = match.Groups[7].Success ? ":" + Corner(6) : "";
            return $"{match.Groups[1].Value}{Corner(2)}{second}{match.Groups["spill"].Value}";
        });

    /// <summary>Kopiert eine Formel um einen Versatz, wie das Ausfüllen in Excel.</summary>
    public static string Translate(string formula, int down, int right = 0) =>
        MapReferences(formula, match =>
        {
            string Corner(int group)
            {
                var (fixedColumn, fixedRow) = (match.Groups[group].Value, match.Groups[group + 2].Value);
                var column = CellRef.ColumnNumber(match.Groups[group + 1].Value) + (fixedColumn.Length > 0 ? 0 : right);
                var row = int.Parse(match.Groups[group + 3].Value, CultureInfo.InvariantCulture) + (fixedRow.Length > 0 ? 0 : down);
                return column is < 1 or > CellRef.MaxColumn || row is < 1 or > CellRef.MaxRow
                    ? "#REF!"
                    : string.Create(CultureInfo.InvariantCulture, $"{fixedColumn}{CellRef.ColumnName(column)}{fixedRow}{row}");
            }

            string Edge(string end, bool isColumn)
            {
                var number = isColumn ? CellRef.ColumnNumber(end.TrimStart('$')) : Line(end);
                number += end.StartsWith('$') ? 0 : isColumn ? right : down;
                return number < 1 || number > (isColumn ? CellRef.MaxColumn : CellRef.MaxRow)
                    ? "#REF!"
                    : Dollar(end) + (isColumn ? CellRef.ColumnName(number) : number.ToString(CultureInfo.InvariantCulture));
            }

            if (!match.Groups[3].Success)
            {
                return Ends(match, Edge);
            }

            var second = match.Groups[7].Success ? ":" + Corner(6) : "";
            return $"{match.Groups[1].Value}{Corner(2)}{second}{match.Groups["spill"].Value}";
        });

    /// <summary>
    /// Passt eine Formel im Blatt <paramref name="ownSheet"/> an, nachdem unter <paramref name="row"/> von
    /// <paramref name="sheet"/> Zeilen eingefügt wurden. Ein Bereich, der genau dort endet, wächst mit, denn die Zeile
    /// ist die wiederholte Zeile einer Vorlage, und eine Summe wie SUM(D10:D10) muss alle Zeilen erfassen.
    /// </summary>
    public static string InsertRows(string formula, string ownSheet, string sheet, int row, int count)
    {
        int Moved(int line) => line > row ? line + count : line;

        return MapReferences(formula, match =>
        {
            var prefix = match.Groups[1].Value;
            var target = prefix.Length > 0
                ? prefix[..^1].Trim('\'').Replace("''", "'", StringComparison.Ordinal)
                : ownSheet;
            if (match.Groups["cols"].Success || !target.Equals(sheet, StringComparison.OrdinalIgnoreCase))
            {
                return match.Value;
            }

            if (match.Groups["rows"].Success)
            {
                var lines = match.Groups["rows"].Value.Split(':');
                var (from, to) = (Line(lines[0]), Line(lines[1]));
                var last = to >= row && row >= from ? to + count : Moved(to);
                return string.Create(
                    CultureInfo.InvariantCulture, $"{prefix}{Dollar(lines[0])}{Moved(from)}:{Dollar(lines[1])}{last}");
            }

            var start = Line(match.Groups[5].Value);
            var text = string.Create(
                CultureInfo.InvariantCulture,
                $"{prefix}{match.Groups[2].Value}{match.Groups[3].Value}{match.Groups[4].Value}{Moved(start)}");
            if (match.Groups[7].Success)
            {
                var end = Line(match.Groups[9].Value);
                var last = end >= row && row >= start ? end + count : Moved(end);
                text += string.Create(
                    CultureInfo.InvariantCulture,
                    $":{match.Groups[6].Value}{match.Groups[7].Value}{match.Groups[8].Value}{last}");
            }

            return text + match.Groups["spill"].Value;
        });
    }

    /// <summary>Ein Bezug auf ganze Spalten oder Zeilen wie B:D, dessen Enden einzeln umgeschrieben werden.</summary>
    private static string Ends(Match match, Func<string, bool, string> change)
    {
        var isColumn = match.Groups["cols"].Success;
        var ends = (isColumn ? match.Groups["cols"] : match.Groups["rows"]).Value.Split(':');
        return $"{match.Groups[1].Value}{change(ends[0], isColumn)}:{change(ends[1], isColumn)}{match.Groups["spill"].Value}";
    }

    private static int Line(string text) => int.Parse(text.TrimStart('$'), CultureInfo.InvariantCulture);

    private static string Dollar(string text) => text.StartsWith('$') ? "$" : "";

    private static string MapReferences(string formula, MatchEvaluator change)
    {
        try
        {
            return string.Concat(FormulaTokenizer.Split(formula).Select(token =>
                token.Part == FormulaPart.Reference && Reference().Match(token.Value) is { Success: true } match
                    ? change(match)
                    : token.Value));
        }
        catch (FormatException)
        {
            return formula;
        }
    }

    /// <summary>Zerlegt einen Bezug: Gruppe 1 Blatt mit "!", 2 bis 5 erste Ecke, 6 bis 9 zweite Ecke.</summary>
    [GeneratedRegex(
        @"^((?:'(?:[^']|'')+'|[^'!]+)!)?(?:" + Cell + "(?::" + Cell + @")?"
        + @"|(?<rows>\$?[0-9]{1,7}:\$?[0-9]{1,7})|(?<cols>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}))(?<spill>\#?)$")]
    private static partial Regex Reference();

    /// <summary>Ein Bezug auf ein Blatt oder einen Bereich in dieser Datei, für die Berechnung.</summary>
    public static bool IsCellReference(string reference) => Reference().IsMatch(reference);

    /// <summary>Dateiname in [1]Blatt!A1 oder 'http://host/[mappe.xlsx]Blatt'!A1, aber nicht in Tabelle[Spalte].</summary>
    [GeneratedRegex(@"\[([^\[\]]+)\][^\[\]'!,()]*'?!")]
    private static partial Regex OtherBook();

    [GeneratedRegex(@"(?<![A-Za-z0-9_.])([A-Za-z][A-Za-z0-9.]*)\(")]
    private static partial Regex FunctionCall();

    /// <summary>Tabelle[@Spalte] heißt in der Datei Tabelle[[#This Row],[Spalte]].</summary>
    [GeneratedRegex(@"\[@\[?([^\[\]]+)\]?\]$")]
    private static partial Regex ThisRow();

    [GeneratedRegex("\\bTEXT\\(.*\"[^\"]*(dd|yy|tt|jj|mmm)[^\"]*\"", RegexOptions.IgnoreCase)]
    private static partial Regex DateText();

    [GeneratedRegex(@"_(xlfn|xlws|xlpm|xludf)\.", RegexOptions.IgnoreCase)]
    private static partial Regex StoragePrefix();
}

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

    /// <summary>Was in einer Formel steht, wenn es die Zelle, das Blatt oder die Tabelle nicht mehr gibt.</summary>
    public const string Lost = "#REF!";

    /// <summary>
    /// Passt die Bezüge einer Formel an, nachdem Zeilen oder Spalten eingefügt oder gelöscht wurden.
    /// </summary>
    /// <param name="formula">Die Formel ohne "=".</param>
    /// <param name="ownSheet">Das Blatt, in dem sie steht. Es gilt für Bezüge ohne Blattnamen.</param>
    /// <param name="shift">Die Änderung.</param>
    /// <param name="at">Die Zelle der Formel vor der Änderung, falls sie in einer steht.</param>
    public static string Shift(string formula, string ownSheet, LineShift shift, (int Row, int Column)? at = null)
    {
        // Eine Formel in der Zeile, neben der eingefügt wird, meint mit einem Bereich bis zu ihrer Zeile nur sich selbst,
        // etwa eine laufende Summe.
        var isOwnLine = shift.Sheet.Equals(ownSheet, StringComparison.OrdinalIgnoreCase)
            && at is var (atRow, atColumn) && (shift.IsColumn ? atColumn : atRow) == (shift.IsFirst ? shift.After + 1 : shift.After);
        return MapReferences(formula, match =>
        {
            var prefix = match.Groups[1].Value;
            var target = prefix.Length > 0 ? SheetName(prefix[..^1]) : ownSheet;
            if (match.Groups[shift.IsColumn ? "rows" : "cols"].Success || !target.Equals(shift.Sheet, StringComparison.OrdinalIgnoreCase))
            {
                return match.Value;
            }

            string? Both(int first, int second, bool isCell, Func<int, string> from, Func<int, string> to)
            {
                var growth = shift.IsRepeat ? isOwnLine && !isCell ? Growth.Never : Growth.Always : isOwnLine ? Growth.Never : Growth.Lists;
                return shift.Range(Math.Min(first, second), Math.Max(first, second), growth) is var (low, high)
                    ? first <= second ? $"{from(low)}:{to(high)}" : $"{from(high)}:{to(low)}"
                    : null;
            }

            string? text;
            if (match.Groups[shift.IsColumn ? "cols" : "rows"] is { Success: true } lines)
            {
                var ends = lines.Value.Split(':');
                int Number(string end) => shift.IsColumn ? CellRef.ColumnNumber(end.TrimStart('$')) : Line(end);
                string End(string old, int line) => Dollar(old) + (shift.IsColumn ? CellRef.ColumnName(line) : Digits(line));
                text = Both(Number(ends[0]), Number(ends[1]), isCell: false, line => End(ends[0], line), line => End(ends[1], line));
            }
            else
            {
                int Number(int group) => shift.IsColumn ? CellRef.ColumnNumber(match.Groups[group + 1].Value) : Line(match.Groups[group + 3].Value);
                string Corner(int group, int line) =>
                    match.Groups[group].Value + (shift.IsColumn ? CellRef.ColumnName(line) : match.Groups[group + 1].Value)
                    + match.Groups[group + 2].Value + (shift.IsColumn ? match.Groups[group + 3].Value : Digits(line));
                text = match.Groups[7].Success
                    ? Both(
                        Number(2),
                        Number(6),
                        match.Groups[3].Value == match.Groups[7].Value && match.Groups[5].Value == match.Groups[9].Value,
                        line => Corner(2, line),
                        line => Corner(6, line))
                    : shift.Move(Number(2)) is { } moved ? Corner(2, moved) : null;
            }

            return text is null ? Lost : prefix + text + match.Groups["spill"].Value;
        });
    }

    /// <summary>Ändert die Blattnamen in einer Formel. Bezüge auf ein Blatt, für das null herauskommt, gehen verloren.</summary>
    public static string MapSheets(string formula, Func<string, string?> change) =>
        MapTokens(formula, token =>
        {
            var cut = token.LastIndexOf('!');
            if (cut <= 0 || token[..cut].Contains('[', StringComparison.Ordinal))
            {
                return token;
            }

            var name = SheetName(token[..cut]);
            var changed = change(name);
            return changed == name ? token : changed is null ? Lost : $"{CellRef.QuotedSheet(changed)}{token[cut..]}";
        });

    /// <summary>
    /// Ändert die Spaltennamen in Bezügen wie Tabelle[Spalte]. Ist <paramref name="change"/> null, gibt es die Tabelle
    /// nicht mehr. Bezüge auf eine Spalte, für die null herauskommt, gehen verloren.
    /// </summary>
    public static string MapColumns(string formula, string table, Func<string, string?>? change) =>
        MapTokens(formula, token =>
        {
            if (!token.StartsWith(table, StringComparison.OrdinalIgnoreCase) || (token.Length > table.Length && token[table.Length] != '['))
            {
                return token;
            }

            if (change is null)
            {
                return Lost;
            }

            var isLost = false;
            var text = ColumnName().Replace(token[table.Length..], match =>
            {
                var name = Escaped().Replace(match.Groups[1].Value, "$1");
                var changed = change(name);
                isLost |= changed is null;
                return changed is null || changed == name ? match.Value : $"[{MustEscape().Replace(changed, "'$0")}]";
            });
            return isLost ? Lost : token[..table.Length] + text;
        });

    private static string SheetName(string prefix) => prefix.Trim('\'').Replace("''", "'", StringComparison.Ordinal);

    private static string Digits(int number) => number.ToString(CultureInfo.InvariantCulture);

    /// <summary>Ein Bezug auf ganze Spalten oder Zeilen wie B:D, dessen Enden einzeln umgeschrieben werden.</summary>
    private static string Ends(Match match, Func<string, bool, string> change)
    {
        var isColumn = match.Groups["cols"].Success;
        var ends = (isColumn ? match.Groups["cols"] : match.Groups["rows"]).Value.Split(':');
        return $"{match.Groups[1].Value}{change(ends[0], isColumn)}:{change(ends[1], isColumn)}{match.Groups["spill"].Value}";
    }

    private static int Line(string text) => int.Parse(text.TrimStart('$'), CultureInfo.InvariantCulture);

    private static string Dollar(string text) => text.StartsWith('$') ? "$" : "";

    private static string MapReferences(string formula, MatchEvaluator change) =>
        MapTokens(formula, token => Reference().Match(token) is { Success: true } match ? change(match) : token);

    private static string MapTokens(string formula, Func<string, string> change)
    {
        try
        {
            return string.Concat(FormulaTokenizer.Split(formula).Select(token => token.Part == FormulaPart.Reference ? change(token.Value) : token.Value));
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

    /// <summary>Ein Spaltenname in Tabelle[Spalte] oder Tabelle[[#This Row],[Spalte]]. Vor Sonderzeichen steht ein Apostroph.</summary>
    [GeneratedRegex(@"\[((?!\#)(?:[^\[\]']|'.)+)\]")]
    private static partial Regex ColumnName();

    [GeneratedRegex("'(.)", RegexOptions.Singleline)]
    private static partial Regex Escaped();

    [GeneratedRegex(@"[\[\]#'@]")]
    private static partial Regex MustEscape();

    /// <summary>Tabelle[@Spalte] heißt in der Datei Tabelle[[#This Row],[Spalte]].</summary>
    [GeneratedRegex(@"\[@\[?([^\[\]]+)\]?\]$")]
    private static partial Regex ThisRow();

    [GeneratedRegex("\\bTEXT\\(.*\"[^\"]*(dd|yy|tt|jj|mmm)[^\"]*\"", RegexOptions.IgnoreCase)]
    private static partial Regex DateText();

    [GeneratedRegex(@"_(xlfn|xlws|xlpm|xludf)\.", RegexOptions.IgnoreCase)]
    private static partial Regex StoragePrefix();
}

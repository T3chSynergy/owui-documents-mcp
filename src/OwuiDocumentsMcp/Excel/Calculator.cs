using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Excel;

/// <summary>
/// Berechnet die Formeln einer neuen Mappe, damit Vorschauen Ergebnisse zeigen und das Modell seine Fehler sofort
/// sieht. ClosedXML rechnet, kennt aber nicht alle Funktionen. Zellen, die davon abhängen, bleiben ohne Ergebnis, und
/// Excel berechnet sie beim Öffnen.
/// </summary>
internal sealed partial class Calculator
{
    // Der Aufwand von ClosedXML wächst mit dem Quadrat der Formeln. Größere Mappen berechnet erst Excel.
    private const int MaxFormulas = 20_000;
    private const int MaxCells = 500_000;
    private const long MaxVisits = 50_000_000;
    private const int MaxArray = 100_000;

    /// <summary>Funktionen, die ClosedXML 0.105 berechnet.</summary>
    private static readonly HashSet<string> Calculable = new("""
        ABS ACOS ACOSH ACOT ACOTH AND ARABIC ASC ASIN ASINH ATAN ATAN2 ATANH AVERAGE AVERAGEA BASE BINOM.DIST
        BINOMDIST CEILING CEILING.MATH CHAR CLEAN CODE COLUMN COLUMNS COMBIN COMBINA CONCAT CONCATENATE COS
        COSH COT COTH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS CSC CSCH DATE DATEDIF DATEVALUE DAY DAYS DAYS360
        DECIMAL DEGREES DEVSQ DOLLAR EDATE EOMONTH ERROR.TYPE EVEN EXACT EXP FACT FACTDOUBLE FALSE FIND FISHER
        FIXED FLOOR FLOOR.MATH FV GCD GEOMEAN HLOOKUP HOUR HYPERLINK IF IFERROR INDEX INT IPMT ISBLANK ISERR
        ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISOWEEKNUM ISREF ISTEXT LARGE LCM LEFT LEN LN
        LOG LOG10 LOWER MATCH MAX MAXA MDETERM MEDIAN MID MIN MINA MINUTE MINVERSE MMULT MOD MONTH MROUND
        MULTINOMIAL N NA NETWORKDAYS NOT NOW NUMBERVALUE ODD OR PI PMT POWER PRODUCT PROPER QUOTIENT RADIANS
        RAND RANDBETWEEN REPLACE REPT RIGHT ROMAN ROUND ROUNDDOWN ROUNDUP ROW ROWS SEARCH SEC SECH SECOND
        SERIESSUM SIGN SIN SINH SQRT SQRTPI STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUBSTITUTE SUBTOTAL SUM
        SUMIF SUMIFS SUMPRODUCT SUMSQ T TAN TANH TEXT TEXTJOIN TIME TIMEVALUE TODAY TRANSPOSE TRIM TRUE TRUNC
        TYPE UPPER VALUE VAR VAR.P VAR.S VARA VARP VARPA VLOOKUP WEEKDAY WEEKNUM WORKDAY YEAR YEARFRAC
        """.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);

    /// <summary>Funktionen, die ganze Bereiche annehmen. Alle anderen erwarten einzelne Werte.</summary>
    private static readonly HashSet<string> TakesRanges = new("""
        AND AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS COLUMN COLUMNS CONCAT COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS DEVSQ GCD GEOMEAN
        HLOOKUP INDEX ISREF LARGE LCM MATCH MAX MAXA MDETERM MEDIAN MIN MINA MINVERSE MMULT MULTINOMIAL NETWORKDAYS OR
        PRODUCT RANK RANK.EQ ROW ROWS SERIESSUM SMALL STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUBTOTAL SUM SUMIF SUMIFS
        SUMPRODUCT SUMSQ TEXTJOIN TRANSPOSE VAR VAR.P VAR.S VARA VARP VARPA VLOOKUP WORKDAY XLOOKUP XMATCH
        """.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);

    /// <summary>Funktionen, die einen ihrer Bereiche weiterreichen können.</summary>
    private static readonly HashSet<string> Chooses = new(["IF", "IFS", "IFERROR", "IFNA", "SWITCH", "CHOOSE"], StringComparer.OrdinalIgnoreCase);

    /// <summary>Funktionen, deren Ergebnis vom Beginn der Datumszählung abhängt. ClosedXML kennt nur 1900.</summary>
    private static readonly HashSet<string> UsesDates = new("""
        DATE DATEDIF DATEVALUE DAY DAYS360 EDATE EOMONTH ISOWEEKNUM MONTH NETWORKDAYS NOW TEXT TODAY WEEKDAY WEEKNUM WORKDAY YEAR
        YEARFRAC
        """.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);

    private readonly WorkbookEditor _book;
    private readonly List<SheetEditor> _sheets;
    private readonly Dictionary<string, Table> _tables = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(string Name, int Sheet), string> _names = [];
    private readonly List<Entry> _entries = [];
    private readonly List<string> _errors = [];

    private Calculator(WorkbookEditor book)
    {
        _book = book;
        _sheets = book.Sheets();
        foreach (var node in book.DefinedNameNodes)
        {
            _names[((node.Get("name") ?? "").ToLowerInvariant(), node.Int("localSheetId", -1))] = node.Value;
        }

        for (var index = 0; index < _sheets.Count; index++)
        {
            foreach (var node in _sheets[index].Tables())
            {
                var columns = node.Descendants(Ns.S + "tableColumn").Select(column => (column.Get("name") ?? "").Replace("_x000a_", "\n", StringComparison.OrdinalIgnoreCase));
                _tables[node.Get("displayName") ?? ""] = new Table(
                    index, CellRef.Bounds(node.Get("ref") ?? "A1"), node.Int("headerRowCount", 1), node.Int("totalsRowCount"), [.. columns]);
            }
        }
    }

    private sealed record Table(int Sheet, Area Area, int HeaderRows, int TotalRows, List<string> Columns);

    private sealed record Entry(int Sheet, int Row, int Column, XElement Cell)
    {
        public string Text { get; set; } = "";

        public List<(int Sheet, Area Area)> References { get; } = [];

        public bool IsOpen { get; set; }

        public XLCellValue Result { get; set; }
    }

    /// <summary>Ergebnis: Zellen mit Fehlern und die Zahl der Formeln, die erst Excel berechnet.</summary>
    public static (List<string> Errors, int Open) Run(WorkbookEditor book)
    {
        var calculator = new Calculator(book);
        calculator.Collect();
        if (calculator._entries.Count > MaxFormulas || calculator._sheets.Sum(sheet => sheet.Cells.Count) > MaxCells
            || calculator.Visits() > MaxVisits)
        {
            return (calculator._errors, calculator._entries.Count);
        }

        calculator.MarkCircles();
        try
        {
            calculator.Calculate();
        }
        catch (ArgumentException)
        {
            // ClosedXML nimmt manche Mappe nicht an, z. B. mit einer beschädigten Zahl. Dann rechnet erst Excel.
            calculator._entries.ForEach(entry => entry.IsOpen = true);
        }

        calculator.Store();
        return (calculator._errors, calculator._entries.Count(entry => entry.IsOpen));
    }

    /// <summary>Wie viele Zellen die Formeln zusammen lesen. Viele SUMIFS über lange Listen dauern sonst Minuten.</summary>
    private long Visits()
    {
        var used = _sheets.Select(sheet => sheet.Cells.Keys.Select(key => key.Row).Append(1).Max()).ToList();
        return _entries.SelectMany(entry => entry.References).Sum(reference =>
            Math.Min(reference.Area.Bottom - reference.Area.Top + 1L, used[reference.Sheet]) * Math.Min(reference.Area.Right - reference.Area.Left + 1L, 100));
    }

    private void Collect()
    {
        for (var index = 0; index < _sheets.Count; index++)
        {
            foreach (var ((row, column), cell) in _sheets[index].Cells)
            {
                if (Formulas.HasFormula(cell))
                {
                    var formula = cell.Element(Ns.S + "f")!;
                    var entry = new Entry(index, row, column, cell);
                    // Matrixformeln und Datentabellen füllen mehrere Zellen, das überlässt der Server Excel.
                    entry.IsOpen = formula.Get("t") is "array" or "dataTable" || !Translate(formula.Value, entry);
                    _entries.Add(entry);
                }
            }
        }
    }

    // Übersetzung in Formeln, die ClosedXML versteht

    /// <summary>Eine offene Klammer der Formel. FirstReference ist die Zahl der Bezüge, die davor stehen.</summary>
    private sealed record Frame(string? Function, List<string> Arguments, StringBuilder Current, int FirstReference = 0);

    private bool Translate(string formula, Entry entry)
    {
        try
        {
            entry.Text = Rewrite(formula, entry, depth: 0);
            return true;
        }
        catch (Exception error) when (error is NotSupportedException or FormatException or DocumentException)
        {
            return false;
        }
    }

    /// <exception cref="NotSupportedException">Die Formel enthält etwas, das hier nicht berechnet wird.</exception>
    private string Rewrite(string formula, Entry entry, int depth)
    {
        if (depth > 8)
        {
            throw new NotSupportedException();
        }

        var open = new Stack<Frame>();
        open.Push(new Frame(null, [], new StringBuilder()));
        var tokens = FormulaTokenizer.Split(formula);
        var operands = Formulas.Operands(tokens);
        foreach (var (at, token) in tokens.Index())
        {
            var frame = open.Peek();
            switch (token.Part)
            {
                case FormulaPart.Function:
                    open.Push(new Frame(Formulas.Display(token.Value[..^1]).ToUpperInvariant(), [], new StringBuilder(), entry.References.Count));
                    break;
                case FormulaPart.Group or FormulaPart.Array:
                    open.Push(new Frame(null, [], new StringBuilder(token.Value)));
                    break;
                case FormulaPart.Separator when frame.Function is not null:
                    frame.Arguments.Add(frame.Current.ToString());
                    frame.Current.Clear();
                    break;
                case FormulaPart.Close:
                    open.Pop();
                    if (frame.Function is null)
                    {
                        open.Peek().Current.Append(frame.Current).Append(token.Value);
                        break;
                    }

                    if (frame.Arguments.Count > 0 || frame.Current.ToString().Trim().Length > 0)
                    {
                        frame.Arguments.Add(frame.Current.ToString());
                    }

                    if (_book.Date1904 && UsesDates.Contains(frame.Function))
                    {
                        throw new NotSupportedException();
                    }

                    // Excel lässt in Teilergebnissen ausgeblendete Zeilen weg, ClosedXML nicht.
                    if (frame.Function == "SUBTOTAL" && entry.References.Skip(frame.FirstReference).Any(HasHiddenRows))
                    {
                        throw new NotSupportedException();
                    }

                    open.Peek().Current.Append(Position(frame, entry) ?? Call(frame.Function, frame.Arguments));
                    break;
                case FormulaPart.Reference:
                    if (at > 1 && tokens[at - 1].Part == FormulaPart.Space && tokens[at - 2].IsOperand)
                    {
                        // Das Leerzeichen bildet hier die Schnittmenge zweier Bereiche.
                        throw new NotSupportedException();
                    }

                    var isName = depth > 0 && tokens.Count == 1;
                    var reference = Reference(token.Value, entry, depth);
                    // Bei einem Namen entscheidet die Formel, die ihn verwendet.
                    frame.Current.Append(isName ? reference : OwnCell(reference, entry, open, operands.Contains(at)));
                    break;
                case FormulaPart.Space:
                    frame.Current.Append(' ');
                    break;
                default:
                    frame.Current.Append(token.Value);
                    break;
            }
        }

        return open.Pop().Current.ToString();
    }

    private bool HasHiddenRows((int Sheet, Area Area) reference) =>
        _sheets[reference.Sheet].Rows.Any(row => row.Key >= reference.Area.Top && row.Key <= reference.Area.Bottom && row.Value.Flag("hidden"));

    /// <summary>
    /// Wo Excel einen einzelnen Wert erwartet, nimmt es aus einem Bereich die Zelle der eigenen Zeile oder Spalte.
    /// ClosedXML rechnet stattdessen mit dem ganzen Bereich, was bei A:A&amp;B:B Minuten dauert und falsch ist.
    /// </summary>
    private static string OwnCell(string reference, Entry entry, Stack<Frame> open, bool isOperand)
    {
        if (!Formulas.IsCellReference(reference) || entry.References[^1] is not (var sheet, { Size: > 1 } area))
        {
            return reference;
        }

        var functions = open.Select(frame => frame.Function).OfType<string>().ToList();
        if (functions.Any(Formulas.WorksOnArrays.Contains))
        {
            return area.Size > MaxArray || functions.Any(Chooses.Contains) ? throw new NotSupportedException() : reference;
        }

        if (!isOperand && open.Peek().Function is { } function)
        {
            if (TakesRanges.Contains(function))
            {
                return reference;
            }

            if (Chooses.Contains(function))
            {
                throw new NotSupportedException();
            }
        }

        Area? own = area.Left == area.Right && entry.Row >= area.Top && entry.Row <= area.Bottom ? new Area(entry.Row, area.Left, entry.Row, area.Left)
            : area.Top == area.Bottom && entry.Column >= area.Left && entry.Column <= area.Right ? new Area(area.Top, entry.Column, area.Top, entry.Column)
            : null;
        if (own is not { } cell)
        {
            throw new NotSupportedException();
        }

        entry.References[^1] = (sheet, cell);
        return $"{reference[..(reference.LastIndexOf('!') + 1)]}{cell}";
    }

    /// <summary>
    /// ROWS(A$1:A5) und ähnliche fragen nur nach der Lage, nicht nach dem Inhalt. Als feste Zahl zählen sie nicht als
    /// Zirkelbezug, wenn sie wie bei laufenden Nummern die eigene Zelle nennen.
    /// </summary>
    private static string? Position(Frame frame, Entry entry)
    {
        if (frame.Arguments.Count != 1 || entry.References.Count != frame.FirstReference + 1 || !Formulas.IsCellReference(frame.Arguments[0].Trim()))
        {
            return null;
        }

        var area = entry.References[^1].Area;
        var (rows, columns) = (area.Bottom - area.Top + 1, area.Right - area.Left + 1);
        int? number = frame.Function switch
        {
            "ROW" when rows == 1 => area.Top,
            "COLUMN" when columns == 1 => area.Left,
            "ROWS" => rows,
            "COLUMNS" => columns,
            _ => null,
        };
        if (number is not null)
        {
            entry.References.RemoveAt(frame.FirstReference);
        }

        return number?.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>Drückt häufige Funktionen, die ClosedXML fehlen, durch vorhandene aus.</summary>
    private static string Call(string name, List<string> a)
    {
        const string IsNumber = "\">-1E+300\"";
        static bool Is(string text, string value) => text.Trim() == value;

        switch (name)
        {
            // Ohne den Faktor rundet ClosedXML Werte wie 1,005 ab, die Excel aufrundet. Er ändert nur die 15. Stelle.
            case "ROUND" when a.Count == 2:
                return $"ROUND(({a[0]})*1.000000000000001,{a[1]})";
            // Seltene Formate deutet ClosedXML anders als Excel.
            case "TEXT" when a.Count != 2 || !UsualFormat().IsMatch(a[1].Trim()):
                throw new NotSupportedException();
            case "IFNA" when a.Count == 2:
                return $"IF(ISNA({a[0]}),{a[1]},{a[0]})";
            case "IFS" when a.Count >= 2 && a.Count % 2 == 0:
                return Enumerable.Range(0, a.Count / 2).Reverse().Aggregate("NA()", (rest, i) => $"IF({a[2 * i]},{a[2 * i + 1]},{rest})");
            case "SWITCH" when a.Count >= 3:
                var fallback = a.Count % 2 == 0 ? a[^1] : "NA()";
                return Enumerable.Range(0, (a.Count - 1) / 2).Reverse()
                    .Aggregate(fallback, (rest, i) => $"IF(({a[0]})=({a[2 * i + 1]}),{a[2 * i + 2]},{rest})");
            case "CHOOSE" when a.Count >= 2:
                return Enumerable.Range(1, a.Count - 1).Reverse().Aggregate("(\"\"*1)", (rest, i) => $"IF(INT({a[0]})={i},{a[i]},{rest})");
            case "AVERAGEIF" when a.Count is 2 or 3:
                return $"(SUMIF({a[0]},{a[1]},{a[a.Count == 3 ? 2 : 0]})/COUNTIFS({a[0]},{a[1]},{(a.Count == 3 ? a[2] : a[0])},{IsNumber}))";
            case "AVERAGEIFS" when a.Count >= 3:
                var conditions = string.Join(',', a.Skip(1));
                return $"(SUMIFS({a[0]},{conditions})/COUNTIFS({conditions},{a[0]},{IsNumber}))";
            case "XLOOKUP" when a.Count is 3 or 4 or 5 && (a.Count < 5 || Is(a[4], "0")) && IsLine(a[2]):
                var place = $"MATCH({a[0]},{a[1]},0)";
                return a.Count > 3 && a[3].Trim().Length > 0
                    ? $"IF(ISNA({place}),{a[3]},INDEX({a[2]},{place}))"
                    : $"INDEX({a[2]},{place})";
            case "XMATCH" when a.Count == 2 || (a.Count == 3 && Is(a[2], "0")):
                return $"MATCH({a[0]},{a[1]},0)";
            case "RANK" or "RANK.EQ" when a.Count < 2 || !Formulas.IsCellReference(a[1].Trim()):
                throw new NotSupportedException();
            case "RANK" or "RANK.EQ" when a.Count == 2 || (a.Count == 3 && Is(a[2], "0")):
                return $"(COUNTIF({a[1]},\">\"&({a[0]}))+1)";
            case "RANK" or "RANK.EQ" when a.Count == 3 && Is(a[2], "1"):
                return $"(COUNTIF({a[1]},\"<\"&({a[0]}))+1)";
            case "SMALL" when a.Count == 2:
                return $"LARGE({a[0]},COUNT({a[0]})+1-({a[1]}))";
        }

        return Calculable.Contains(name) ? $"{name}({string.Join(',', a)})" : throw new NotSupportedException(name);
    }

    private static bool IsLine(string reference)
    {
        if (!Formulas.IsCellReference(reference.Trim()))
        {
            return false;
        }

        var area = CellRef.Bounds(CellRef.WithoutSheet(reference.Trim()));
        return area.Left == area.Right || area.Top == area.Bottom;
    }

    private string Reference(string text, Entry entry, int depth)
    {
        if (text.EndsWith('#'))
        {
            throw new NotSupportedException();
        }

        if (Formulas.IsCellReference(text))
        {
            var sheet = entry.Sheet;
            if (text.LastIndexOf('!') is var cut and > 0)
            {
                var name = text[..cut].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
                sheet = _sheets.FindIndex(known => known.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
                if (sheet < 0)
                {
                    _errors.Add($"{Place(entry)}: there is no sheet '{name}', used in {Shown(entry)}");
                    throw new NotSupportedException();
                }
            }

            entry.References.Add((sheet, Whole(CellRef.WithoutSheet(text).Replace("$", "", StringComparison.Ordinal))));
            return text;
        }

        if (StructuredReference().Match(text) is { Success: true } match && _tables.TryGetValue(match.Groups[1].Value, out var table))
        {
            return TableArea(table, match.Groups[2].Value, entry);
        }

        if (_tables.TryGetValue(text, out table))
        {
            return TableArea(table, "", entry);
        }

        var key = text.ToLowerInvariant();
        if (!_names.TryGetValue((key, entry.Sheet), out var content) && !_names.TryGetValue((key, -1), out content))
        {
            if (StructuredReference().IsMatch(text) || NameOnly().IsMatch(text))
            {
                _errors.Add($"{Place(entry)}: the workbook has no name or table '{text}', used in {Shown(entry)}");
            }

            throw new NotSupportedException();
        }

        var inner = Rewrite(content, entry, depth + 1);
        return Formulas.IsCellReference(inner) ? inner : $"({inner})";
    }

    /// <summary>Der Bereich eines Bezugs, auch für ganze Zeilen (2:5) und Spalten (B:D).</summary>
    private static Area Whole(string reference)
    {
        var ends = reference.Split(':');
        return ends.All(end => end.All(char.IsAsciiLetter))
            ? new Area(1, CellRef.ColumnNumber(ends[0]), CellRef.MaxRow, CellRef.ColumnNumber(ends[^1]))
            : ends.All(end => end.All(char.IsAsciiDigit))
                ? new Area(int.Parse(ends[0], CultureInfo.InvariantCulture), 1, int.Parse(ends[^1], CultureInfo.InvariantCulture), CellRef.MaxColumn)
                : CellRef.Bounds(reference);
    }

    /// <summary>Übersetzt Tabelle[Spalte] und Tabelle[[#This Row],[Spalte]] in einen gewöhnlichen Bereich.</summary>
    private string TableArea(Table table, string inner, Entry entry)
    {
        var items = inner.StartsWith('[')
            ? [.. BracketItem().Matches(inner).Select(match => match.Groups[1].Value)]
            : inner.Length > 0 ? new List<string> { inner } : [];
        items = [.. items.Select(item => EscapedSign().Replace(item, "$1"))];
        var columns = items.Where(item => !item.StartsWith('#')).Select(item => table.Columns.FindIndex(name => name.Equals(item, StringComparison.OrdinalIgnoreCase))).ToList();
        var parts = items.Where(item => item.StartsWith('#')).ToList();
        if (columns.Contains(-1) || columns.Count > 2 || parts.Count > 1)
        {
            throw new NotSupportedException();
        }

        var area = table.Area;
        var (first, last) = (area.Top + table.HeaderRows, area.Bottom - table.TotalRows);
        var (top, bottom) = parts.FirstOrDefault()?.ToUpperInvariant() switch
        {
            null or "#DATA" => (first, last),
            "#ALL" => (area.Top, area.Bottom),
            "#HEADERS" => (area.Top, area.Top),
            "#TOTALS" when table.TotalRows > 0 => (area.Bottom, area.Bottom),
            "#THIS ROW" when entry.Sheet == table.Sheet && entry.Row >= first && entry.Row <= last => (entry.Row, entry.Row),
            _ => throw new NotSupportedException(),
        };
        var found = columns.Count == 0
            ? new Area(top, area.Left, bottom, area.Right)
            : new Area(top, area.Left + columns.Min(), bottom, area.Left + columns.Max());
        entry.References.Add((table.Sheet, found));
        return $"{CellRef.QuotedSheet(_sheets[table.Sheet].Name)}!{found}";
    }

    // Berechnung

    /// <summary>
    /// Findet Zirkelbezüge (starke Zusammenhangskomponenten nach Tarjan). ClosedXML bräche bei einem einzigen die
    /// Berechnung der ganzen Mappe ab. Ohne Rekursion, weil Ketten von Formeln Tausende Zellen lang sein können.
    /// </summary>
    private void MarkCircles()
    {
        var columns = _entries.Index().GroupBy(known => (known.Item.Sheet, known.Item.Column))
            .ToDictionary(group => group.Key, group => group.OrderBy(known => known.Item.Row).Select(known => (known.Item.Row, known.Index)).ToArray());
        IEnumerable<int> Precedents(int number)
        {
            foreach (var (sheet, area) in _entries[number].References)
            {
                // Bei ganzen Zeilen ist es kürzer, die belegten Spalten durchzugehen.
                var width = area.Right - area.Left + 1;
                var found = width <= columns.Count
                    ? Enumerable.Range(area.Left, width).Select(column => columns.GetValueOrDefault((sheet, column))).OfType<(int Row, int Index)[]>()
                    : columns.Where(entry => entry.Key.Sheet == sheet && entry.Key.Column >= area.Left && entry.Key.Column <= area.Right).Select(entry => entry.Value);
                foreach (var cells in found)
                {
                    var start = Array.BinarySearch(cells, (area.Top, -1));
                    for (var at = start < 0 ? ~start : start; at < cells.Length && cells[at].Row <= area.Bottom; at++)
                    {
                        yield return cells[at].Index;
                    }
                }
            }
        }

        var (order, low, waiting) = (new int[_entries.Count], new int[_entries.Count], new bool[_entries.Count]);
        var (counter, component) = (0, new Stack<int>());
        var path = new Stack<(int Number, IEnumerator<int> Next)>();
        void Enter(int number)
        {
            order[number] = low[number] = ++counter;
            waiting[number] = true;
            component.Push(number);
            path.Push((number, Precedents(number).GetEnumerator()));
        }

        for (var start = 0; start < _entries.Count; start++)
        {
            if (order[start] > 0)
            {
                continue;
            }

            Enter(start);
            while (path.TryPeek(out var step))
            {
                var number = step.Number;
                if (step.Next.MoveNext())
                {
                    var next = step.Next.Current;
                    if (order[next] == 0)
                    {
                        Enter(next);
                    }
                    else if (waiting[next])
                    {
                        low[number] = Math.Min(low[number], order[next]);
                    }

                    continue;
                }

                path.Pop();
                if (path.TryPeek(out var parent))
                {
                    low[parent.Number] = Math.Min(low[parent.Number], low[number]);
                }

                if (low[number] == order[number])
                {
                    Close(number);
                }
            }
        }

        void Close(int first)
        {
            var members = new List<int>();
            do
            {
                members.Add(component.Pop());
                waiting[members[^1]] = false;
            }
            while (members[^1] != first);

            if (members.Count > 1 || Precedents(first).Contains(first))
            {
                foreach (var entry in members.Select(number => _entries[number]))
                {
                    entry.IsOpen = true;
                    _errors.Add($"{Place(entry)}: circular reference in {Shown(entry)}");
                }
            }
        }
    }

    private void Calculate()
    {
        using var workbook = new XLWorkbook();
        var sheets = _sheets.Select(sheet => workbook.AddWorksheet(sheet.Name)).ToList();
        for (var index = 0; index < _sheets.Count; index++)
        {
            foreach (var ((row, column), cell) in _sheets[index].Cells)
            {
                if (!Formulas.HasFormula(cell) && Constant(cell) is { } value)
                {
                    sheets[index].Cell(row, column).Value = value;
                }
            }
        }

        Spread();
        foreach (var entry in _entries.Where(entry => !entry.IsOpen))
        {
            try
            {
                sheets[entry.Sheet].Cell(entry.Row, entry.Column).FormulaA1 = entry.Text;
            }
            catch (Exception)
            {
                entry.IsOpen = true;
            }
        }

        Spread();
        foreach (var entry in _entries.Where(entry => !entry.IsOpen))
        {
            try
            {
                entry.Result = sheets[entry.Sheet].Cell(entry.Row, entry.Column).Value;
                entry.IsOpen = entry.Result.IsError && entry.Result.GetError() == XLError.NameNotRecognized;
            }
            catch (Exception)
            {
                // ClosedXML wirft bei allem, was es nicht kann.
                entry.IsOpen = true;
            }
        }

        Spread();
    }

    /// <summary>Was von einer nicht berechneten Zelle abhängt, gilt ebenfalls als nicht berechnet.</summary>
    private void Spread()
    {
        var open = _entries.Where(entry => entry.IsOpen).ToList();
        while (open.Count > 0)
        {
            var bySheet = open.ToLookup(entry => entry.Sheet, entry => (entry.Row, entry.Column));
            var positions = open.Select(entry => (entry.Sheet, entry.Row, entry.Column)).ToHashSet();
            open = [.. _entries.Where(entry => !entry.IsOpen && entry.References.Any(reference => reference.Area.Size < 50
                ? Positions(reference.Area).Any(key => positions.Contains((reference.Sheet, key.Row, key.Column)))
                : bySheet[reference.Sheet].Any(key => reference.Area.Contains(key.Row, key.Column))))];
            open.ForEach(entry => entry.IsOpen = true);
        }
    }

    private static IEnumerable<(int Row, int Column)> Positions(Area area) =>
        from row in Enumerable.Range(area.Top, area.Bottom - area.Top + 1)
        from column in Enumerable.Range(area.Left, area.Right - area.Left + 1)
        select (row, column);

    private XLCellValue? Constant(XElement cell)
    {
        var raw = cell.Element(Ns.S + "v")?.Value;
        if (cell.Get("t") == "s")
        {
            return raw is not null && _book.SharedString(raw) is { } entry ? WorkbookContent.TextOf(entry) : null;
        }

        var inline = cell.Element(Ns.S + "is") is { } node ? WorkbookContent.TextOf(node) : null;
        return WorkbookContent.Value(cell.Get("t"), raw, inline, []) switch
        {
            string { Length: <= 32_767 } text => text,
            double number => number,
            bool flag => flag,
            CellError error when XLErrors.TryGetValue(error.Code, out var known) => known,
            _ => null,
        };
    }

    private static readonly Dictionary<string, XLError> XLErrors = new()
    {
        ["#NULL!"] = XLError.NullValue,
        ["#DIV/0!"] = XLError.DivisionByZero,
        ["#VALUE!"] = XLError.IncompatibleValue,
        ["#REF!"] = XLError.CellReference,
        ["#NAME?"] = XLError.NameNotRecognized,
        ["#NUM!"] = XLError.NumberInvalid,
        ["#N/A"] = XLError.NoValueAvailable,
    };

    private void Store()
    {
        foreach (var entry in _entries.Where(entry => !entry.IsOpen))
        {
            var (type, text) = entry.Result.Type switch
            {
                XLDataType.Boolean => ("b", entry.Result.GetBoolean() ? "1" : "0"),
                XLDataType.Text => ("str", Xml.Clean(entry.Result.GetText())),
                XLDataType.Error => ("e", XLErrors.First(known => known.Value == entry.Result.GetError()).Key),
                XLDataType.Blank => (null, "0"),
                _ => (null, entry.Result.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture)),
            };
            if (type == "e")
            {
                _errors.Add($"{Place(entry)}: {text} from {Shown(entry)}");
            }

            entry.Cell.Set("t", type);
            entry.Cell.Element(Ns.S + "f")!.AddAfterSelf(new XElement(Ns.S + "v", text));
        }
    }

    private string Place(Entry entry) => $"{_sheets[entry.Sheet].Name}!{CellRef.Address(entry.Row, entry.Column)}";

    private static string Shown(Entry entry) => "=" + Formulas.Display(entry.Cell.Element(Ns.S + "f")!.Value);

    /// <summary>Zahlen wie "#,##0.00 €" und Daten wie "DD.MM.YYYY".</summary>
    [GeneratedRegex("""^"(([$€] ?)?(#,##)?#*0+(\.[0#]+)?( ?[%€$])?|[dmyhs.: /-]+)"$""", RegexOptions.IgnoreCase)]
    private static partial Regex UsualFormat();

    [GeneratedRegex(@"^([^\[\]!']+)\[(.*)\]$", RegexOptions.Singleline)]
    private static partial Regex StructuredReference();

    [GeneratedRegex(@"\[((?:[^\[\]']|'.)*)\]", RegexOptions.Singleline)]
    private static partial Regex BracketItem();

    [GeneratedRegex(@"^[\p{L}_][\p{L}\p{Nd}_.]*$")]
    private static partial Regex NameOnly();

    [GeneratedRegex("'(.)", RegexOptions.Singleline)]
    private static partial Regex EscapedSign();
}

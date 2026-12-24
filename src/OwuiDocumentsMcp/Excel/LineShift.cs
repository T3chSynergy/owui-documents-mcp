namespace OwuiDocumentsMcp.Excel;

/// <summary>Ob ein Bereich mitwächst, wenn direkt hinter seinem Ende etwas eingefügt wird.</summary>
internal enum Growth
{
    Never,

    /// <summary>Nur Bereiche über mehrere Zeilen oder Spalten, etwa die Summe über eine Liste.</summary>
    Lists,
    Always,
}

/// <summary>
/// Rechnet Zeilen oder Spalten eines Blattes um, nachdem welche eingefügt oder gelöscht wurden. Alle Nummern sind die vor
/// der Änderung.
/// </summary>
internal sealed class LineShift
{
    private readonly List<(int From, int To)> _deleted = [];

    private LineShift(string sheet, bool isColumn) => (Sheet, IsColumn) = (sheet, isColumn);

    public string Sheet { get; }

    public bool IsColumn { get; }

    /// <summary>Die Zeile oder Spalte, hinter der eingefügt wird.</summary>
    public int After { get; private init; } = -1;

    /// <summary>Wie viele eingefügt werden. 0 beim Löschen.</summary>
    public int Count { get; private init; }

    /// <summary>Eine Vorlagenzeile wird vervielfacht. Jeder Bereich, der sie enthält, muss auch die Kopien erfassen.</summary>
    public bool IsRepeat { get; private init; }

    /// <summary>
    /// Das Neue gehört zu dem, was dahinter kommt, etwa die erste Zeile unter einer Kopfzeile. Dann wachsen Bereiche, die
    /// dort beginnen, nach vorn.
    /// </summary>
    public bool IsFirst { get; private init; }

    /// <summary>Zusammenhängende gelöschte Zeilen oder Spalten, von oben nach unten.</summary>
    public IReadOnlyList<(int From, int To)> Deleted => _deleted;

    private int Max => IsColumn ? CellRef.MaxColumn : CellRef.MaxRow;

    public static LineShift Insert(string sheet, bool isColumn, int after, int count, bool isRepeat = false, bool isFirst = false) =>
        new(sheet, isColumn) { After = after, Count = count, IsRepeat = isRepeat, IsFirst = isFirst };

    public static LineShift Delete(string sheet, bool isColumn, IEnumerable<int> lines)
    {
        var shift = new LineShift(sheet, isColumn);
        foreach (var line in lines.Order())
        {
            if (shift._deleted.Count > 0 && shift._deleted[^1] is var (from, to) && line <= to + 1)
            {
                shift._deleted[^1] = (from, line);
            }
            else
            {
                shift._deleted.Add((line, line));
            }
        }

        return shift;
    }

    /// <summary>Die Nummer nach der Änderung oder null, wenn die Zeile oder Spalte gelöscht wird.</summary>
    public int? Move(int line)
    {
        if (Count > 0)
        {
            return line > After ? line + Count : line;
        }

        var before = 0;
        foreach (var (from, to) in _deleted)
        {
            if (line < from)
            {
                break;
            }

            if (line <= to)
            {
                return null;
            }

            before += to - from + 1;
        }

        return line - before;
    }

    /// <summary>Wie <see cref="Move"/>, bei einer gelöschten Zeile oder Spalte aber die nächste dahinter.</summary>
    public int MoveOrNext(int line) => Move(Next(line)) ?? line;

    /// <summary>Der Bereich nach der Änderung oder null, wenn nichts von ihm bleibt.</summary>
    public (int From, int To)? Range(int from, int to, Growth growth)
    {
        if (Count > 0)
        {
            var canGrow = growth == Growth.Always || (growth == Growth.Lists && from < to);
            var first = canGrow && IsFirst && from == After + 1 ? from : Move(from)!.Value;
            var last = canGrow && !IsFirst && to == After ? to + Count : Move(to)!.Value;
            return (Math.Min(Max, first), Math.Min(Max, last));
        }

        var (top, bottom) = (Next(from), Previous(to));
        return top > bottom ? null : (Move(top)!.Value, to == Max ? Max : Move(bottom)!.Value);
    }

    /// <summary>Ob alle Zeilen oder Spalten des Bereichs gelöscht werden.</summary>
    public bool DeletesAll(int from, int to) => Count == 0 && Next(from) > to;

    /// <summary>Ob mindestens eine Zeile oder Spalte des Bereichs gelöscht wird.</summary>
    public bool DeletesAny(int from, int to) => _deleted.Exists(block => block.From <= to && block.To >= from);

    /// <summary>Ob zwischen zwei Zeilen oder Spalten des Bereichs etwas eingefügt wird.</summary>
    public bool Splits(int from, int to) => Count > 0 && After >= from && After < to;

    private int Next(int line)
    {
        foreach (var (from, to) in _deleted)
        {
            if (line >= from && line <= to)
            {
                return to + 1;
            }
        }

        return line;
    }

    private int Previous(int line)
    {
        foreach (var (from, to) in _deleted)
        {
            if (line >= from && line <= to)
            {
                return from - 1;
            }
        }

        return line;
    }
}

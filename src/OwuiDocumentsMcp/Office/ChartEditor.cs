using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;
using OwuiDocumentsMcp.Tools;

namespace OwuiDocumentsMcp.Office;

/// <summary>
/// Ändert die Daten eines vorhandenen Diagramms in Word oder PowerPoint. Sie stehen doppelt in der Datei: als Kopie im
/// Diagramm und in einer eingebetteten Arbeitsmappe, die Office über "Daten bearbeiten" öffnet.
/// </summary>
internal sealed class ChartEditor
{
    private const int MaxPoints = 5_000;
    private static readonly XNamespace C = Ns.C;

    private readonly Package _package;
    private readonly string _part;
    private readonly string _place;
    private readonly XElement _chart;
    private readonly List<XElement> _all;

    public ChartEditor(Package package, string part, string place)
    {
        (_package, _part, _place) = (package, part, place);
        _chart = package.Tree(part);
        _all = [.. ChartReader.Plots(_chart).SelectMany(plot => plot.Node.Elements(C + "ser"))];
    }

    public void Apply(ChartDataInput input)
    {
        if (input.Categories is null && input.Series is null && input.DeleteSeries is null && input.RenameSeries is null && input.Title is null)
        {
            throw new DocumentException($"{_place} changes nothing. Pass title, categories, series, delete_series or rename_series.");
        }

        if (_all.Count == 0)
        {
            throw new DocumentException($"{_place}: this chart has no data series that can be changed.");
        }

        if (input.Title is { } title)
        {
            SetTitle(Xml.Clean(title.Trim()));
        }

        if (input.Categories is null && input.Series is null && input.DeleteSeries is null && input.RenameSeries is null)
        {
            return;
        }

        if (_package.Relation(_part, _chart.Element(C + "externalData")?.Get(Ns.R + "id")) is { IsExternal: true })
        {
            throw new DocumentException($"{_place}: this chart takes its data from another Excel file. Change the numbers there, or paste the chart with embedded data.");
        }

        var plan = Plan(input);
        try
        {
            ChangeWorkbook(plan);
        }
        catch (DocumentException)
        {
            // Manche Diagramme haben keine lesbare Arbeitsmappe oder verteilen ihre Daten darin. Sie bekommen eine neue.
            plan.Sheet = null;
        }

        if (plan.Sheet is null && HasOwnLabels)
        {
            throw new DocumentException($"{_place}: the data of this chart is laid out in a way that can only be changed in Office.");
        }

        ChangeChart(plan);
        if (plan.Sheet is null)
        {
            NewWorkbook(plan);
        }
    }

    // Was sich ändert

    private sealed class Series
    {
        public required string Name { get; set; }

        public string? NewName { get; set; }

        /// <summary>Der Knoten im Diagramm. Neue Reihen bekommen ihn erst beim Schreiben.</summary>
        public XElement? Node { get; set; }

        /// <summary>Die neuen Werte oder null, wenn die alten bleiben.</summary>
        public List<double?>? Values { get; set; }

        public bool IsDeleted { get; set; }

        /// <summary>Spalte in der Arbeitsmappe, bei Daten in Zeilen die Zeile.</summary>
        public int Line { get; set; }

        /// <summary>Ob der Name anderswo steht als über den Werten. Der Bezug dorthin bleibt.</summary>
        public bool HasNameElsewhere { get; set; }
    }

    private sealed class Changes
    {
        public required List<Series> Series { get; init; }

        public required List<string>? Categories { get; init; }

        /// <summary>Anzahl der Rubriken nach der Änderung.</summary>
        public required int Count { get; init; }

        /// <summary>Blattname mit "!" vor den Bezügen. Null, wenn das Diagramm eine neue Arbeitsmappe braucht.</summary>
        public string? Sheet { get; set; }

        /// <summary>Ob jede Reihe in einer Spalte steht, wie es üblich ist.</summary>
        public bool IsByColumn { get; set; } = true;

        public int First { get; set; }

        /// <summary>Zeile oder Spalte mit den Namen der Reihen.</summary>
        public int Header { get; set; }

        public int? CategoryLine { get; set; }
    }

    private Changes Plan(ChartDataInput input)
    {
        var series = _all.ConvertAll(node => new Series { Name = ChartReader.SeriesName(node), Node = node });
        Series? Known(string name) =>
            series.Find(entry => entry.Name == name) ?? series.Find(entry => entry.Name.Trim().Equals(name.Trim(), StringComparison.OrdinalIgnoreCase));
        Series Find(string name, string argument) => Known(name)
            ?? throw new DocumentException($"{_place}.{argument}: the chart has no series '{name}'. It has: {string.Join(", ", series.Where(entry => entry.Node is not null).Select(entry => $"'{entry.Name}'"))}.");

        foreach (var name in input.DeleteSeries ?? [])
        {
            Find(name, "delete_series").IsDeleted = true;
        }

        foreach (var (name, changed) in input.RenameSeries ?? [])
        {
            Find(name, "rename_series").NewName = Xml.Clean(changed);
        }

        var before = _all.Max(CountOf);
        var count = input.Categories?.Count ?? before;
        if (count is 0 or > MaxPoints)
        {
            throw new DocumentException($"{_place}: a chart needs between 1 and {MaxPoints} categories.");
        }

        foreach (var (name, values) in input.Series ?? [])
        {
            if (values.Count != count)
            {
                throw new DocumentException($"{_place}: series '{name}' has {values.Count} values for {count} categories."
                    + (input.Categories is null ? " Pass `categories` too if their number changes." : ""));
            }

            // Der neue Name darf auch schon gelten, wenn im selben Aufruf umbenannt wird.
            if ((Known(name) ?? series.Find(entry => entry.NewName == name)) is { } known)
            {
                known.Values = values;
            }
            else
            {
                series.Add(new Series { Name = Xml.Clean(name), Values = values });
            }
        }

        var left = series.FindAll(entry => !entry.IsDeleted);
        if (left.Count == 0)
        {
            throw new DocumentException($"{_place}: a chart needs at least one series.");
        }

        if (count != before && left.Find(entry => entry.Values is null) is { } missing)
        {
            throw new DocumentException($"{_place}: the chart had {before} categories and now gets {count}. Pass the values of every series, '{missing.Name}' is missing.");
        }

        if (HasOwnLabels && (count != before || input.Categories is not null || series.Exists(entry => entry.Node is null || entry.IsDeleted)))
        {
            throw new DocumentException($"{_place}: every series of this chart has its own x values or sizes. Only the values and names of existing series can be changed.");
        }

        if (_all.Exists(node => node.Parent!.Name.LocalName == "stockChart") && series.Exists(entry => entry.Node is null || entry.IsDeleted))
        {
            throw new DocumentException($"{_place}: a stock chart needs exactly its series for open, high, low and close. Change their values only.");
        }

        if (input.Categories is { } categories && _all.Exists(node => node.Element(C + "xVal") is not null))
        {
            if (categories.Find(text => ToNumber(text) is null) is { } wrong)
            {
                throw new DocumentException($"{_place}: this chart needs numbers as x values, '{wrong}' is none.");
            }
        }

        if (input.Categories is not null && _all.Exists(node => node.Descendants(C + "multiLvlStrRef").Any()))
        {
            throw new DocumentException($"{_place}: the categories of this chart have several levels. Only its values can be changed.");
        }

        return new Changes { Series = series, Categories = input.Categories?.ConvertAll(Xml.Clean), Count = count };
    }

    /// <summary>In Punkt- und Blasendiagrammen kann jede Reihe eigene x-Werte und Größen haben.</summary>
    private bool HasOwnLabels => _all.Exists(node => node.Element(C + "bubbleSize") is not null)
        || _all.Select(node => node.Element(C + "xVal")).Where(node => node is not null).Select(node => node!.Descendants(C + "f").FirstOrDefault()?.Value ?? "").Distinct().Count() > 1;

    private static int CountOf(XElement series) => ChartReader.Points(series.Element(C + "val") ?? series.Element(C + "yVal")).Count;

    private static double? ToNumber(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : NumberFormats.ParseDate(text, date1904: false)?.Number;

    // Die Arbeitsmappe

    private static XElement? CategoriesOf(XElement series) => series.Element(C + "cat") ?? series.Element(C + "xVal");

    private static XElement? ValuesOf(XElement series) => series.Element(C + "val") ?? series.Element(C + "yVal");

    private static (string Sheet, Area Area)? Place(XElement? source)
    {
        var text = source?.Descendants(C + "f").FirstOrDefault()?.Value ?? "";
        var cut = text.LastIndexOf('!');
        if (cut < 1 || text.AsSpan().ContainsAny("(,["))
        {
            return null;
        }

        try
        {
            return (text[..(cut + 1)], CellRef.Bounds(text[(cut + 1)..]));
        }
        catch (DocumentException)
        {
            return null;
        }
    }

    private void ChangeWorkbook(Changes plan)
    {
        if (_package.Relation(_part, _chart.Element(C + "externalData")?.Get(Ns.R + "id")) is not { IsExternal: false } relation || !_package.Contains(relation.Target))
        {
            return;
        }

        var places = plan.Series.Where(entry => entry.Node is not null).Select(entry => (Entry: entry, Values: Place(ValuesOf(entry.Node!)), Name: Place(entry.Node!.Element(C + "tx")))).ToList();
        if (places.Exists(place => place.Values is null) || places[0].Values is not var (sheetName, area))
        {
            return;
        }

        // Bei nur einer Rubrik verrät erst die Zelle mit dem Namen, wo die Reihe weitergeht.
        var isByColumn = area.Left == area.Right && (area.Top < area.Bottom || places[0].Name is not { } head || head.Area.Left == area.Left);
        (int From, int To) Along(Area of) => isByColumn ? (of.Top, of.Bottom) : (of.Left, of.Right);
        (int From, int To) Across(Area of) => isByColumn ? (of.Left, of.Right) : (of.Top, of.Bottom);
        var (first, last) = Along(area);
        var labels = Place(CategoriesOf(plan.Series[0].Node!));
        var hasSimpleLabels = !HasOwnLabels && labels is { } found && found.Sheet == sheetName && Along(found.Area) == (first, last);
        if (places.Exists(place => place.Values!.Value.Sheet != sheetName || Along(place.Values.Value.Area) != (first, last) || Across(place.Values.Value.Area) is var (from, to) && from != to)
            || places.Select(place => Across(place.Values!.Value.Area).From).Distinct().Count() < places.Count
            || (last - first + 1 != plan.Count || plan.Categories is not null) && !hasSimpleLabels
            || places.Exists(place => place.Entry.NewName is not null && place.Name is null))
        {
            return;
        }

        var book = new WorkbookEditor(Package.Load(_package.Read(relation.Target)));
        var name = sheetName[..^1].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
        if (book.Sheets().Find(known => known.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is not { } sheet)
        {
            return;
        }

        var count = last - first + 1;
        if (plan.Count > count)
        {
            sheet.InsertEmpty(isColumn: !isByColumn, last, plan.Count - count);
        }
        else if (plan.Count < count)
        {
            sheet.Delete(isColumn: !isByColumn, Enumerable.Range(first + plan.Count, count - plan.Count));
        }

        void Write(int along, int across, object? value) => sheet.Set(isByColumn ? along : across, isByColumn ? across : along, value);
        // Manchmal passen Diagramm und Arbeitsmappe nicht zusammen. Dann gilt, was im Diagramm zu sehen ist.
        void Align(int across, XElement? source, bool isText)
        {
            foreach (var (shown, index) in ChartReader.Points(source).Take(count).Select((shown, index) => (shown ?? "", index)))
            {
                var stored = sheet.TextAt(isByColumn ? first + index : across, isByColumn ? across : first + index);
                if (stored != shown && (ToNumber(stored) is not { } old || ToNumber(shown) is not { } now || Math.Abs(old - now) > 1e-9 * Math.Max(1, Math.Abs(now))))
                {
                    Write(first + index, across, shown.Length == 0 ? null : !isText && ToNumber(shown) is { } number ? number : "'" + shown);
                }
            }
        }

        plan.CategoryLine = hasSimpleLabels ? Across(labels!.Value.Area).From : null;
        if (plan.Categories is null && plan.CategoryLine is { } known && CategoriesOf(_all[0])!.Element(C + "multiLvlStrRef") is null)
        {
            Align(known, CategoriesOf(_all[0]), CategoriesOf(_all[0])!.Element(C + "strRef") is not null);
        }

        foreach (var (category, index) in (plan.Categories ?? []).Select((category, index) => (category, index)))
        {
            Write(first + index, plan.CategoryLine!.Value, HasNumbers(plan) ? ToNumber(category) : "'" + category);
        }

        var header = places.Select(place => place.Name).FirstOrDefault(place => place is not null) is { } title && title.Sheet == sheetName ? Along(title.Area).From : first - 1;
        if (header < 1)
        {
            return;
        }

        foreach (var (entry, values, own) in places)
        {
            entry.Line = Across(values!.Value.Area).From;
            entry.HasNameElsewhere = own is { } cell && (cell.Sheet != sheetName || Along(cell.Area) != (header, header) || Across(cell.Area) != (entry.Line, entry.Line));
        }

        if (plan.Series.Exists(entry => entry.HasNameElsewhere && (entry.NewName is not null || plan.Series.Exists(other => other.IsDeleted || other.Node is null))))
        {
            return;
        }

        foreach (var entry in plan.Series.Where(entry => entry.Node is null))
        {
            var end = plan.Series.Max(other => other.Line);
            sheet.InsertEmpty(isColumn: isByColumn, end, 1);
            entry.Line = end + 1;
        }

        foreach (var entry in plan.Series.Where(entry => !entry.IsDeleted))
        {
            if (entry.Node is null || entry.NewName is not null)
            {
                Write(header, entry.Line, "'" + (entry.NewName ?? entry.Name));
            }

            if (entry.Values is null)
            {
                Align(entry.Line, ValuesOf(entry.Node!), isText: false);
            }

            foreach (var (value, index) in (entry.Values ?? []).Select((value, index) => (value, index)))
            {
                Write(first + index, entry.Line, value);
            }
        }

        var gone = plan.Series.Where(entry => entry.IsDeleted).Select(entry => entry.Line).ToList();
        if (gone.Count > 0)
        {
            sheet.Delete(isColumn: isByColumn, gone);
            int Moved(int line) => line - gone.Count(other => other < line);
            plan.Series.ForEach(entry => entry.Line = Moved(entry.Line));
            plan.CategoryLine = plan.CategoryLine is { } line ? Moved(line) : null;
        }

        book.SyncHeaders();
        Store(relation, book.Save());
        (plan.Sheet, plan.IsByColumn, plan.First, plan.Header) = (sheetName, isByColumn, first, header);
    }

    /// <summary>Kopierte Diagramme teilen sich manchmal eine Arbeitsmappe. Das andere soll seine Zahlen behalten.</summary>
    private void Store(Relation relation, byte[] data)
    {
        var isShared = _package.Names.Any(name => name != _part && !name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)
            && _package.Relations(name).Any(other => !other.IsExternal && other.Target.Equals(relation.Target, StringComparison.OrdinalIgnoreCase)));
        if (!isShared)
        {
            _package.Write(relation.Target, data);
            return;
        }

        var extension = Path.GetExtension(relation.Target);
        var part = _package.FreeName($"{relation.Target[..(relation.Target.LastIndexOf('/') + 1)]}Microsoft_Excel_Worksheet{{0}}{extension}");
        _package.Add(part, data, _package.ContentType(relation.Target) ?? OfficeKind.Xlsx.MimeType());
        _package.DropRelation(_part, relation.Id);
        _chart.Element(C + "externalData")!.Set(Ns.R + "id", _package.Relate(_part, "package", part));
    }

    /// <summary>Legt die Daten des Diagramms in einer neuen Arbeitsmappe ab.</summary>
    private void NewWorkbook(Changes plan)
    {
        var series = plan.Series.FindAll(entry => !entry.IsDeleted);
        var labels = ChartReader.Points(CategoriesOf(series[0].Node!));
        var isNumeric = CategoriesOf(series[0].Node!)?.Element(C + "numRef") is not null;
        var values = series.ConvertAll(entry => ChartReader.Points(ValuesOf(entry.Node!)));
        object? Label(string text) => isNumeric && ToNumber(text) is { } number ? number : "'" + text;
        List<List<object?>> rows = [[null, .. series.Select(entry => "'" + ChartReader.SeriesName(entry.Node!))]];
        for (var index = 0; index < plan.Count; index++)
        {
            rows.Add([Label(labels.ElementAtOrDefault(index) ?? $"{index + 1}"), .. values.Select(points => points.ElementAtOrDefault(index) is { } text ? (object?)ToNumber(text) : null)]);
        }

        var workbook = new WorkbookEditor(null);
        workbook.Apply([new SheetInput { Name = "Sheet1", Rows = rows, Header = false }]);
        (plan.Sheet, plan.IsByColumn, plan.First, plan.Header, plan.CategoryLine) = ("Sheet1!", true, 2, 1, 1);
        for (var index = 0; index < series.Count; index++)
        {
            (series[index].Line, series[index].HasNameElsewhere) = (index + 2, false);
        }

        WriteReferences(plan);
        var folder = _part[..(_part.IndexOf('/', StringComparison.Ordinal) + 1)];
        var part = _package.FreeName($"{folder}embeddings/Microsoft_Excel_Worksheet{{0}}.xlsx");
        _package.Add(part, workbook.Save(), OfficeKind.Xlsx.MimeType());
        if (_chart.Element(C + "externalData") is { } old)
        {
            _package.DropRelation(_part, old.Get(Ns.R + "id") ?? "");
            old.Remove();
        }

        _chart.Place(
            new XElement(
                C + "externalData",
                new XAttribute(Ns.R + "id", _package.Relate(_part, "package", part)),
                new XElement(C + "autoUpdate", new XAttribute("val", 0))),
            Order);
        _chart.Declare("r", Ns.R);
        _package.RemoveUnused();
    }

    // Das Diagramm

    private bool HasNumbers(Changes plan) =>
        CategoriesOf(_all[0]) is { } labels && (labels.Name.LocalName == "xVal" || labels.Element(C + "numRef") is not null || labels.Element(C + "numLit") is not null)
        && plan.Categories!.TrueForAll(text => ToNumber(text) is not null);

    private void ChangeChart(Changes plan)
    {
        foreach (var entry in plan.Series.Where(entry => entry.Node is null))
        {
            entry.Node = NewSeries(plan.Series.Last(other => other.Node is not null).Node!);
            ChartReader.SetTexts(entry.Node.Element(C + "tx")!, [entry.Name]);
        }

        foreach (var entry in plan.Series.Where(entry => entry.IsDeleted))
        {
            Remove(entry.Node!);
        }

        foreach (var entry in plan.Series.Where(entry => !entry.IsDeleted))
        {
            var node = entry.Node!;
            if (entry.NewName is { } name)
            {
                if (node.Element(C + "tx") is null)
                {
                    node.Place(new XElement(C + "tx"), SeriesOrder);
                }

                ChartReader.SetTexts(node.Element(C + "tx")!, [name]);
            }

            if (plan.Categories is { } categories)
            {
                if (CategoriesOf(node) is null)
                {
                    node.Place(new XElement(C + "cat"), SeriesOrder);
                }

                if (HasNumbers(plan))
                {
                    ChartReader.SetNumbers(CategoriesOf(node)!, categories.ConvertAll(ToNumber));
                }
                else
                {
                    ChartReader.SetTexts(CategoriesOf(node)!, categories);
                }
            }

            if (entry.Values is { } values)
            {
                ChartReader.SetNumbers(ValuesOf(node)!, values);
            }

            // Eigene Farben und Beschriftungen einzelner Punkte, die es nicht mehr gibt
            node.Elements(C + "dPt").Concat(node.Elements(C + "dLbls").Elements(C + "dLbl"))
                .Where(point => point.Element(C + "idx").Int("val") >= plan.Count).Remove();
        }

        if (plan.Sheet is not null)
        {
            WriteReferences(plan);
        }
    }

    private static void WriteReferences(Changes plan)
    {
        string Reference(int along, int across, int count)
        {
            string Cell(int line) => plan.IsByColumn
                ? string.Create(CultureInfo.InvariantCulture, $"${CellRef.ColumnName(across)}${line}")
                : string.Create(CultureInfo.InvariantCulture, $"${CellRef.ColumnName(line)}${across}");
            return plan.Sheet + (count == 1 ? Cell(along) : $"{Cell(along)}:{Cell(along + count - 1)}");
        }

        foreach (var entry in plan.Series.Where(entry => !entry.IsDeleted))
        {
            var node = entry.Node!;
            if (!entry.HasNameElsewhere && node.Element(C + "tx")?.Descendants(C + "f").FirstOrDefault() is { } name)
            {
                name.Value = Reference(plan.Header, entry.Line, 1);
            }

            if (plan.CategoryLine is { } labels && CategoriesOf(node)?.Element(C + "multiLvlStrRef") is null && CategoriesOf(node)?.Descendants(C + "f").FirstOrDefault() is { } source)
            {
                source.Value = Reference(plan.First, labels, plan.Count);
            }

            if (ValuesOf(node)?.Descendants(C + "f").FirstOrDefault() is { } values)
            {
                values.Value = Reference(plan.First, entry.Line, plan.Count);
            }
        }
    }

    /// <summary>Eine weitere Reihe in der Art der letzten. Ihre Farbe wählt Office.</summary>
    private XElement NewSeries(XElement last)
    {
        var copy = new XElement(last);
        copy.Elements().Where(node => node.Name.LocalName is "spPr" or "dPt" or "errBars" or "trendline" or "extLst" or "pictureOptions").Remove();
        copy.Elements(C + "marker").Elements(C + "spPr").Remove();
        copy.Elements(C + "dLbls").Elements(C + "dLbl").Remove();
        var known = _chart.Descendants(C + "ser").ToList();
        foreach (var name in new[] { "idx", "order" })
        {
            copy.Element(C + name)?.Set("val", known.Max(node => node.Element(C + name).Int("val")) + 1);
        }

        if (copy.Element(C + "tx") is null)
        {
            copy.Place(new XElement(C + "tx"), SeriesOrder);
        }

        last.AddAfterSelf(copy);
        return copy;
    }

    private static void Remove(XElement series)
    {
        var plot = series.Parent!;
        series.Remove();
        if (plot.Elements(C + "ser").Any())
        {
            return;
        }

        // In einem Kombidiagramm verschwindet mit der letzten Linie auch deren eigene Achse.
        var area = plot.Parent!;
        var axes = plot.Elements(C + "axId").Select(node => node.Get("val")).ToHashSet();
        plot.Remove();
        axes.ExceptWith(area.Elements().Where(node => node.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)).Elements(C + "axId").Select(node => node.Get("val")));
        area.Elements().Where(node => node.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && axes.Contains(node.Element(C + "axId")?.Get("val"))).Remove();
    }

    private void SetTitle(string title)
    {
        var chart = _chart.Element(C + "chart")!;
        var node = chart.Element(C + "title");
        if (title.Length == 0)
        {
            node?.Remove();
        }
        else if (node?.Element(C + "tx")?.Element(C + "rich") is { } rich && rich.Descendants(Ns.A + "t").FirstOrDefault() is { } text)
        {
            text.Value = title;
            rich.Elements(Ns.A + "p").Where(paragraph => !paragraph.Descendants().Contains(text)).Remove();
            rich.Descendants(Ns.A + "r").Where(run => run.Element(Ns.A + "t") != text).Remove();
        }
        else
        {
            if (node is null)
            {
                chart.AddFirst(node = new XElement(C + "title", new XElement(C + "overlay", new XAttribute("val", 0))));
            }

            node.Element(C + "tx")?.Remove();
            var look = node.Element(C + "txPr")?.Element(Ns.A + "p")?.Element(Ns.A + "pPr");
            node.AddFirst(new XElement(
                C + "tx",
                new XElement(C + "rich", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "p", look is null ? null : new XElement(look), new XElement(Ns.A + "r", new XElement(Ns.A + "t", title))))));
        }

        if (chart.Element(C + "autoTitleDeleted") is { } deleted)
        {
            deleted.Set("val", title.Length == 0 ? 1 : 0);
        }
        else if (title.Length == 0)
        {
            chart.AddFirst(new XElement(C + "autoTitleDeleted", new XAttribute("val", 1)));
        }
    }

    private static readonly string[] Order =
        ["date1904", "lang", "roundedCorners", "AlternateContent", "style", "clrMapOvr", "pivotSource", "protection", "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"];

    private static readonly string[] SeriesOrder =
    [
        "idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "xVal", "val",
        "yVal", "smooth", "shape", "bubbleSize", "bubble3D", "extLst",
    ];
}

using System.Text.Json;
using System.Text.Json.Nodes;
using ClosedXML.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Zeilen, Spalten und Blätter vorhandener Arbeitsmappen einfügen, löschen, umbenennen und ordnen.</summary>
public sealed class ExcelEditTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    /// <summary>Eine Kostenaufstellung mit laufendem Saldo und Diagramm, eine Tabelle und ein Blatt, das beide verwendet.</summary>
    private async Task<string> CostsAsync()
    {
        var (answer, _) = await server.CreateAsync("create_xlsx", JsonNode.Parse("""
            {
              "filename": "alt",
              "sheets": [
                {"name": "Kosten 2026", "header": false,
                 "rows": [["Kosten"], ["Position", "Menge", "Preis", "Summe", "Saldo"], ["A", 1, 10, "=B3*C3", "=D3"], ["B", 2, 20, "=B4*C4", "=E3+D4"],
                          ["C", 3, 30, "=B5*C5", "=E4+D5"], ["D", 4, 40, "=B6*C6", "=E5+D6"], ["Gesamt", null, null, "=SUM(D3:D6)"]],
                 "charts": [{"type": "column", "categories": "A3:A6", "values": ["D2:D6"], "position": "G2"}]},
                {"name": "Daten", "rows": [["Monat", "Umsatz", "Kosten"], ["Jan", 100, 50], ["Feb", 200, 70], ["Mrz", 300, 90]], "as_table": true,
                 "cells": {"E1": "=SUM(Daten_1[Umsatz])", "E2": "=SUM(B2:B4)"}},
                {"name": "Übersicht", "cells": {"A1": "='Kosten 2026'!D7", "A2": "=SUM('Kosten 2026'!D3:D6)", "A3": "=Daten!B3", "A4": "='Kosten 2026'!D5", "A5": "=SUM(Daten_1[Kosten])"}}
              ]
            }
            """)!);
        return (string)answer["file_id"]!;
    }

    private async Task<(JsonNode Answer, XLWorkbook Book, byte[] Data)> EditAsync(string template, string changes)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", template);
        var (answer, data) = await server.CreateAsync("create_xlsx", call);
        return (answer, new XLWorkbook(new MemoryStream(data)), data);
    }

    private static string Line(IXLWorksheet sheet, int row, int columns) => string.Join(
        " | ", Enumerable.Range(1, columns).Select(column => sheet.Cell(row, column)).Select(cell => cell.HasFormula ? "=" + cell.FormulaA1 : cell.GetString()));

    [Fact]
    public async Task Lines_come_and_go_and_references_follow()
    {
        // Alle Nummern meinen die Datei, wie das Modell sie gelesen hat.
        var (answer, book, data) = await EditAsync(await CostsAsync(), """
            {
              "sheets": [
                {"name": "Kosten 2026", "new_name": "Kosten", "delete_rows": "5",
                 "insert_rows": [{"after_row": 4, "rows": [{"A": "neu", "B": 5, "C": 50}]}, {"after_row": 2, "rows": [{"A": "erste", "B": 1, "C": 1}]}],
                 "insert_columns": [{"after_column": "C", "columns": [{"2": "Rabatt", "3": 0.1}]}]},
                {"name": "Daten", "delete_columns": "C",
                 "insert_rows": [{"after_row": 4, "rows": [{"A": "Apr", "B": 400}]}],
                 "insert_columns": [{"after_column": "A", "columns": [{"1": "Region", "2": "Nord"}]}]}
              ],
              "sheet_order": ["Übersicht", "Kosten 2026"]
            }
            """);
        Assert.Equal(["Übersicht", "Kosten", "Daten"], book.Worksheets.Select(sheet => sheet.Name));

        // Neue Zeilen führen Formeln fort, auch den laufenden Saldo über die gelöschte Zeile hinweg.
        var costs = book.Worksheet("Kosten");
        Assert.Equal(
            [
                "Position | Menge | Preis | Rabatt | Summe | Saldo", "erste | 1 | 1 | 0.1 | =B3*C3 | =E3", "A | 1 | 10 |  | =B4*C4 | =E4", "B | 2 | 20 |  | =B5*C5 | =F4+E5",
                "neu | 5 | 50 |  | =B6*C6 | =F5+E6", "D | 4 | 40 |  | =B7*C7 | =F6+E7", "Gesamt |  |  |  | =SUM(E3:E7) | ",
            ],
            Enumerable.Range(2, 7).Select(row => Line(costs, row, 6)));
        Assert.Equal(461, costs.Cell("E8").CachedValue.GetNumber());
        var package = Package.Load(data);
        var chart = package.Tree(package.Names.Single(name => name.StartsWith("xl/charts/chart", StringComparison.Ordinal)));
        Assert.Equal(["'Kosten'!$E$2", "'Kosten'!$A$3:$A$7", "'Kosten'!$E$3:$E$7"], chart.Descendants(Ns.C + "f").Select(node => node.Value));

        // Die Tabelle wächst mit, und Bezüge auf sie nennen weiter ihre Spalten.
        var table = book.Worksheet("Daten").Tables.Single();
        Assert.Equal(("A1:C5", "Monat Region Umsatz"), ($"{table.RangeAddress}", string.Join(' ', table.Fields.Select(field => field.Name))));
        Assert.Equal((1000, "SUM(C2:C5)"), (book.Worksheet("Daten").Cell("E1").CachedValue.GetNumber(), book.Worksheet("Daten").Cell("E2").FormulaA1));

        // Was auf Gelöschtes zeigte, ist verloren. Das erfährt das Modell in einer Meldung.
        var summary = book.Worksheet("Übersicht");
        Assert.Equal(["'Kosten'!E8", "SUM('Kosten'!E3:E7)", "Daten!C3", "#REF!", "SUM(#REF!)"], Enumerable.Range(1, 5).Select(row => summary.Cell(row, 1).FormulaA1));
        Assert.Contains("The deleted cells were still used by Übersicht!A4, Übersicht!A5.", (string?)Assert.Single(answer["warnings"]!.AsArray()), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Everything_attached_to_cells_moves_with_them()
    {
        using var source = new XLWorkbook();
        var sheet = source.AddWorksheet("S");
        for (var row = 1; row <= 10; row++)
        {
            sheet.Cell(row, 1).Value = row;
            sheet.Row(row).Height = 10 + row;
        }

        sheet.Range("B2:C4").Merge();
        sheet.Range("B6:C6").Merge();
        sheet.Range("A1:A10").AddConditionalFormat().WhenGreaterThan("=$A$8").Fill.BackgroundColor = XLColor.Red;
        sheet.Range("A3:A5").CreateDataValidation().WholeNumber.LessThan("$A$9");
        sheet.Cell("A6").CreateComment().AddText("weg");
        sheet.Cell("A9").CreateComment().AddText("bleibt");
        sheet.Cell("A10").SetHyperlink(new XLHyperlink("S!A8"));
        sheet.PageSetup.PrintAreas.Add("A1:C10");
        source.DefinedNames.Add("Bereich", "S!$A$2:$A$9");
        source.DefinedNames.Add("Weg", "S!$A$6");
        using var stream = new MemoryStream();
        source.SaveAs(stream);

        var (_, book, data) = await EditAsync(server.OpenWebUi.Put("a", "s.xlsx", stream.ToArray()), """
            {"sheets": [{"name": "S", "insert_rows": [{"after_row": 3, "rows": [{"A": 3.5}, {}]}], "delete_rows": "2,6"}]}
            """);
        var result = book.Worksheet("S");
        Assert.Equal("1 3 3.5  4 5 7 8 9 10", string.Join(' ', Enumerable.Range(1, 10).Select(row => result.Cell(row, 1).GetString())));
        Assert.Equal([11, 13, 13, 13, 14, 15, 17, 18, 19, 20], Enumerable.Range(1, 10).Select(row => result.Row(row).Height));
        Assert.Equal("B2:C5", Assert.Single(result.MergedRanges).RangeAddress.ToString());
        Assert.Equal(("A1:A10", "$A$8"), (result.ConditionalFormats.Single().Range.RangeAddress.ToString(), result.ConditionalFormats.Single().Values[1].Value));
        Assert.Equal(("A2:A6", "$A$9"), (result.DataValidations.Single().Ranges.Single().RangeAddress.ToString(), result.DataValidations.Single().MinValue));
        Assert.Equal("bleibt", result.Cell("A9").GetComment().Text);
        Assert.Single(Package.Load(data).Tree("xl/comments1.xml").Descendants(Ns.S + "comment"));
        Assert.Equal("S!A8", result.Cell("A10").GetHyperlink().InternalAddress);
        Assert.Equal("S!$A$2:$A$9", book.DefinedName("Bereich")!.RefersTo);
        Assert.Equal("#REF!", book.DefinedName("Weg")!.RefersTo);
        Assert.Equal("$A$1:$C$10", result.PageSetup.PrintAreas.Single().RangeAddress.ToString());
    }

    [Fact]
    public async Task Repeated_rows_keep_sums_across_their_own_columns()
    {
        using var source = new XLWorkbook();
        var sheet = source.AddWorksheet("S");
        sheet.Cell("A2").Value = "{{pos.a}}";
        sheet.Cell("B2").Value = "{{pos.b}}";
        sheet.Cell("C2").FormulaA1 = "SUM(A2:B2)";
        sheet.Cell("C3").FormulaA1 = "SUM(C2:C2)";
        using var stream = new MemoryStream();
        source.SaveAs(stream);
        var (_, book, _) = await EditAsync(server.OpenWebUi.Put("a", "s.xlsx", stream.ToArray()), """{"values": {"pos": [{"a": 1, "b": 2}, {"a": 3, "b": 4}, {"a": 5, "b": 6}]}}""");
        Assert.Equal(["SUM(A2:B2)", "SUM(A3:B3)", "SUM(A4:B4)", "SUM(C2:C4)"], Enumerable.Range(2, 4).Select(row => book.Worksheet("S").Cell(row, 3).FormulaA1));
        Assert.Equal(21, book.Worksheet("S").Cell("C5").CachedValue.GetNumber());
    }

    [Fact]
    public async Task Sheets_are_deleted_and_renamed()
    {
        var file = await CostsAsync();
        var (answer, book, _) = await EditAsync(file, """{"delete_sheets": ["Daten"], "sheets": [{"name": "Kosten 2026", "new_name": "It's 2027"}]}""");
        Assert.Equal(["It's 2027", "Übersicht"], book.Worksheets.Select(sheet => sheet.Name));
        Assert.Equal(
            ["'It''s 2027'!D7", "SUM('It''s 2027'!D3:D6)", "#REF!", "'It''s 2027'!D5", "SUM(#REF!)"],
            Enumerable.Range(1, 5).Select(row => book.Worksheet("Übersicht").Cell(row, 1).FormulaA1));
        Assert.Contains("Übersicht!A3, Übersicht!A5", (string?)Assert.Single(answer["warnings"]!.AsArray()), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Renamed_headers_reach_the_table()
    {
        var (_, book, _) = await EditAsync(await CostsAsync(), """{"sheets": [{"name": "Daten", "cells": {"B1": "Erlös [€]"}}]}""");
        Assert.Equal("Erlös [€]", book.Worksheet("Daten").Tables.Single().Field(1).Name);
        Assert.Equal("SUM(Daten_1[Erlös '[€']])", book.Worksheet("Daten").Cell("E1").FormulaA1);
        Assert.Equal(600, book.Worksheet("Daten").Cell("E1").CachedValue.GetNumber());
    }

    [Theory]
    [InlineData("""{"sheets": [{"name": "Daten", "delete_rows": "1"}]}""", "row 1 is the header of the table Daten_1. To delete the table, delete all of its rows 1-4.")]
    [InlineData("""{"sheets": [{"name": "Daten", "delete_rows": "2-4"}]}""", "needs at least one row of data")]
    [InlineData("""{"sheets": [{"name": "Daten", "delete_columns": "Q"}]}""", "column Q in delete_columns is empty. The last used one is E.")]
    [InlineData("""{"sheets": [{"name": "Daten", "delete_columns": "2"}]}""", "'2' in delete_columns is not a column")]
    [InlineData("""{"sheets": [{"name": "Kosten 2026", "cells": {"A5": "neu"}, "delete_rows": "5"}]}""", "'A5' in cells is in row 5, which this call deletes")]
    [InlineData("""{"sheets": [{"name": "Kosten 2026", "insert_rows": [{"after_row": 3, "rows": [{"C": 7}]}], "delete_columns": "C"}]}""", "'C' in insert_rows is in column C, which this call deletes")]
    [InlineData("""{"sheets": [{"name": "Daten", "new_name": "Übersicht"}]}""", "there is already a sheet 'Übersicht'")]
    [InlineData("""{"sheets": [{"name": "Daten", "new_name": "a/b"}]}""", "is not a valid sheet name")]
    [InlineData("""{"delete_sheets": ["Kosten 2026", "Daten", "Übersicht"]}""", "at least one visible sheet")]
    [InlineData("""{"delete_sheets": ["Dates"]}""", "there is no sheet 'Dates'. Sheets: Kosten 2026, Daten, Übersicht.")]
    public async Task Impossible_edits_are_explained(string changes, string hint)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", await CostsAsync());
        await server.RefuseAsync("create_xlsx", JsonSerializer.Deserialize<JsonElement>(call), hint);
    }

    [Fact]
    public async Task All_rows_of_a_table_delete_it()
    {
        var (_, book, _) = await EditAsync(await CostsAsync(), """{"sheets": [{"name": "Daten", "delete_rows": "1-4"}]}""");
        Assert.Empty(book.Worksheet("Daten").Tables);
        Assert.Equal("SUM(#REF!)", book.Worksheet("Übersicht").Cell("A5").FormulaA1);
    }
}

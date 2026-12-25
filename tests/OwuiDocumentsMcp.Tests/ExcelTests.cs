using System.Text;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using ClosedXML.Excel;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

public sealed class ExcelTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static byte[] Workbook(Action<XLWorkbook> fill)
    {
        using var book = new XLWorkbook();
        fill(book);
        using var stream = new MemoryStream();
        book.SaveAs(stream);
        return stream.ToArray();
    }

    private static XLWorkbook Open(byte[] data) => new(new MemoryStream(data));

    private static void Rich(XLWorkbook book)
    {
        var sheet = book.AddWorksheet("Daten");
        foreach (var (index, name) in new[] { "Artikel", "Menge", "Preis", "Summe" }.Index())
        {
            sheet.Cell(1, index + 1).Value = name;
        }

        for (var row = 2; row < 6; row++)
        {
            sheet.Cell(row, 1).Value = $"A{row}";
            sheet.Cell(row, 2).Value = row;
            sheet.Cell(row, 3).Value = 1.5;
            sheet.Cell(row, 4).FormulaA1 = $"B{row}*C{row}";
        }

        sheet.Range("A1:D5").CreateTable("Artikel");
        sheet.Cell("D6").FormulaA1 = "SUM(D2:D5)";
        sheet.Cell("C3").Style.NumberFormat.Format = "0.00";
        sheet.Cell("A2").CreateComment().AddText("Bitte prüfen");
        sheet.Range("A8:D8").Merge();
        sheet.Range("E2:E5").CreateDataValidation().List("\"ja,nein\"");
        book.DefinedNames.Add("Gesamt", "Daten!$D$6");
        book.AddWorksheet("Geheim").Visibility = XLWorksheetVisibility.Hidden;
    }

    private static object Sheet(string name, object cells) => new { name, cells };

    [Theory]
    [InlineData(5, 3, "All rows:")]
    [InlineData(12, 3, "First rows (7 more rows follow, read_xlsx shows them):")]
    [InlineData(2, 30, "First rows (4 more columns follow, read_xlsx shows them):")]
    [InlineData(40, 28, "First rows (35 more rows and 2 more columns follow, read_xlsx shows them):")]
    public async Task Inspect_says_how_much_of_a_sheet_it_shows(int rows, int columns, string label)
    {
        var file = server.OpenWebUi.Put("a", "lang.xlsx", Workbook(book =>
        {
            var sheet = book.AddWorksheet("Daten");
            sheet.Cell(1, 1).Value = "Anfang";
            sheet.Cell(rows, columns).Value = "Ende";
        }));
        var text = await server.ReadAsync("inspect_document", new { file });
        Assert.Contains($"\n{label}\n", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Inspect_shows_what_text_hides()
    {
        var text = await server.ReadAsync("inspect_document", new { file = server.OpenWebUi.Put("a", "b.xlsx", Workbook(Rich)) });
        string[] expected =
        [
            "D2:D5: =B2*C2", "D6: =SUM(D2:D5)", "Table Artikel in A1:D5", "Merged cells: A8:D8", "E2:E5 list",
            "Gesamt = Daten!$D$6", "A2 'Bitte prüfen'", "\"Geheim\" (hidden)",
        ];
        Assert.All(expected, part => Assert.Contains(part, text, StringComparison.Ordinal));
    }

    [Fact]
    public async Task Long_sheets_are_read_in_parts()
    {
        using var small = new ServerFixture { Settings = { ["Documents:MaxOutputCharacters"] = "1000" } };
        var file = small.OpenWebUi.Put("a", "b.xlsx", Workbook(book =>
        {
            var sheet = book.AddWorksheet("Tabelle1");
            for (var row = 1; row < 200; row++)
            {
                sheet.Cell(row, 1).Value = row;
                sheet.Cell(row, 2).FormulaA1 = $"A{row}*2";
            }

            sheet.Cell("A1").Style.NumberFormat.Format = "0.0%";
        }));
        Assert.Contains("A1: 1 {0.0%} | B1: =A1*2", await small.ReadAsync("read_xlsx", new { file, range = "A1:B2", show_formats = true }), StringComparison.Ordinal);
        var text = await small.ReadAsync("read_xlsx", new { file });
        Assert.Contains("Continue with range='A", text, StringComparison.Ordinal);
        Assert.InRange(text.Length, 500, 1300);
        Assert.Contains("B5: =A5*2", await small.ReadAsync("read_xlsx", new { file, range = "B:B" }), StringComparison.Ordinal);
        await small.RefuseAsync("read_xlsx", new { file, sheet = "Nope" }, "Sheets: Tabelle1");
    }

    [Fact]
    public async Task Workbook_from_scratch()
    {
        var (answer, data) = await server.CreateAsync("create_xlsx", JsonNode.Parse("""
            {
              "filename": "Umsatz.xlsx",
              "sheets": [
                {
                  "name": "Umsatz",
                  "rows": [["Monat", "Betrag", "Am", "Id"], ["Jan", 10.5, "2026-01-31", "'007"], ["Feb", 20, null, true]],
                  "cells": {"A4": "Summe", "B4": "=SUM(B2:B3)"},
                  "styles": {"A4:B4": "total"},
                  "number_formats": {"B": "#,##0.00 \"€\""},
                  "charts": [
                    {"type": "column", "categories": "A2:A3", "values": ["B1:B3"], "title": "U"},
                    {"type": "scatter", "categories": "B2:B3", "values": ["B1:B3"]},
                    {"type": "pie", "categories": "A2:A3", "values": ["B1:B3"]}
                  ]
                },
                {"name": "Tabelle", "rows": [["a", "b"], [1, 2]], "as_table": true, "column_widths": {"A": 33}}
              ]
            }
            """)!);
        Assert.Equal("Umsatz.xlsx", (string?)answer["filename"]);
        using var book = Open(data);
        Assert.Equal(["Umsatz", "Tabelle"], book.Worksheets.Select(sheet => sheet.Name));
        var sheet = book.Worksheet("Umsatz");
        Assert.Equal(new DateTime(2026, 1, 31), sheet.Cell("C2").GetDateTime());
        Assert.Equal("007", sheet.Cell("D2").Value);
        Assert.Equal(true, sheet.Cell("D3").Value);
        Assert.Equal(("SUM(B2:B3)", 30.5), (sheet.Cell("B4").FormulaA1, sheet.Cell("B4").CachedValue.GetNumber()));
        Assert.True(sheet.Cell("B4").Style.Font.Bold);
        Assert.Equal("#,##0.00 \"€\"", sheet.Cell("B2").Style.NumberFormat.Format);
        Assert.Equal(1, sheet.SheetView.SplitRow);
        Assert.Equal("A1:B2", book.Worksheet("Tabelle").Tables.Single().RangeAddress.ToString());
        Assert.Equal(33, book.Worksheet("Tabelle").Column("A").Width, 1.0);
        var text = await server.ReadAsync("inspect_document", new { file = (string)answer["file_id"]! });
        Assert.Contains("column chart at", text, StringComparison.Ordinal);
        Assert.Contains("scatter chart at", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Formulas_are_calculated_and_errors_reported()
    {
        var (answer, data) = await server.CreateAsync("create_xlsx", new
        {
            filename = "x",
            sheets = new[] { Sheet("S", new { A1 = 2, A2 = "=A1*21", A3 = "=1/0", A4 = "=\"a\"&A1", A5 = "=A1>1", A6 = "=B1", B1 = "=A6", A7 = "=A6+1", A8 = "=ROWS(A$1:A8)" }) },
        });
        using var book = Open(data);
        var sheet = book.Worksheet("S");
        Assert.Equal(42, sheet.Cell("A2").CachedValue.GetNumber());
        Assert.Equal(XLError.DivisionByZero, sheet.Cell("A3").CachedValue.GetError());
        Assert.Equal("a2", sheet.Cell("A4").CachedValue.GetText());
        Assert.True(sheet.Cell("A5").CachedValue.GetBoolean());
        Assert.Equal(8, sheet.Cell("A8").CachedValue.GetNumber());
        Assert.True(sheet.Cell("A7").CachedValue.IsBlank);
        Assert.Equal(
            ["S!A3: #DIV/0! from =1/0", "S!A6: circular reference in =B1", "S!B1: circular reference in =A6"],
            answer["formula_errors"]!.AsArray().Select(error => (string)error!).Order());
    }

    [Fact]
    public async Task Formulas_only_excel_can_calculate_are_named()
    {
        var (answer, data) = await server.CreateAsync("create_xlsx", new
        {
            filename = "x",
            sheets = new[] { Sheet("S", new { A1 = 2, A2 = "=OFFSET(A1,0,0)", A3 = "=A2+1", A4 = "=A1+1" }) },
        });
        Assert.StartsWith("2 formulas were not calculated here", (string?)answer["notes"]![0], StringComparison.Ordinal);
        using var book = Open(data);
        Assert.Equal(3, book.Worksheet("S").Cell("A4").CachedValue.GetNumber());
        Assert.True(book.Worksheet("S").Cell("A3").CachedValue.IsBlank);
    }

    [Fact]
    public async Task Rows_repeat_and_everything_below_moves()
    {
        var template = Workbook(book =>
        {
            var sheet = book.AddWorksheet("Angebot");
            sheet.Cell("A1").Value = "Nr. {{nr}} für {{kunde.name}}";
            sheet.Cell("A1").Style.Font.Bold = true;
            sheet.Cell("A3").Value = "{{pos.#}}";
            sheet.Cell("B3").Value = "{{pos.menge}}";
            sheet.Cell("C3").Value = "{{pos.preis}}";
            sheet.Cell("D3").FormulaA1 = "B3*C3";
            sheet.Cell("C3").Style.NumberFormat.Format = "0.00";
            sheet.Cell("D4").FormulaA1 = "SUM(D3:D3)";
            sheet.Cell("D5").FormulaA1 = "D4*0.19";
            sheet.Cell("D5").CreateComment().AddText("Steuer");
            sheet.Range("A7:D7").Merge();
            sheet.Range("D3:D3").AddConditionalFormat().WhenGreaterThan("=$D$4").Fill.BackgroundColor = XLColor.Red;
            book.AddWorksheet("Kopie").Cell("A1").FormulaA1 = "Angebot!D5";
            book.DefinedNames.Add("Steuer", "Angebot!$D$5");
        });
        // Das Diagramm fügt der Server selbst hinzu, ClosedXML kann keine anlegen.
        var (withChart, _) = await server.CreateAsync("create_xlsx", new
        {
            filename = "Vorlage",
            template = server.OpenWebUi.Put("a", "vorlage.xlsx", template),
            sheets = new[] { new { name = "Angebot", charts = new[] { new { type = "bar", categories = "A3:A3", values = new[] { "D2:D3" }, position = "F10" } } } },
        });
        var (answer, data) = await server.CreateAsync("create_xlsx", new
        {
            filename = "Angebot",
            template = (string)withChart["file_id"]!,
            values = new
            {
                nr = 17,
                kunde = new { name = "Müller" },
                pos = new[] { new { menge = 2, preis = 10.0 }, new { menge = 1, preis = 5.5 }, new { menge = 3, preis = 1.0 } },
                extra = 1,
            },
        });
        Assert.Equal(["extra"], answer["values_without_placeholder"]!.AsArray().Select(name => (string?)name));
        Assert.Null(answer["placeholders_without_value"]);
        using var book = Open(data);
        var sheet = book.Worksheet("Angebot");
        Assert.Equal("Nr. 17 für Müller", sheet.Cell("A1").GetText());
        Assert.True(sheet.Cell("A1").Style.Font.Bold);
        Assert.Equal([1, 2, 3], new[] { "A3", "A4", "A5" }.Select(cell => sheet.Cell(cell).GetDouble()));
        Assert.Equal("0.00", sheet.Cell("C5").Style.NumberFormat.Format);
        Assert.Equal(["B3*C3", "B4*C4", "B5*C5", "SUM(D3:D5)", "D6*0.19"], Enumerable.Range(3, 5).Select(row => sheet.Cell(row, 4).FormulaA1));
        Assert.Equal("Steuer", sheet.Cell("D7").GetComment().Text);
        Assert.Equal("A9:D9", sheet.MergedRanges.Single().RangeAddress.ToString());
        Assert.Equal("D3:D5", sheet.ConditionalFormats.Single().Range.RangeAddress.ToString());
        Assert.Equal("Angebot!$D$7", book.DefinedName("Steuer")!.RefersTo);
        Assert.Equal(28.5, sheet.Cell("D6").CachedValue.GetNumber());
        Assert.Equal(5.415, book.Worksheet("Kopie").Cell("A1").CachedValue.GetNumber(), 6);

        var package = Package.Load(data);
        var chart = Encoding.UTF8.GetString(package.Read(package.Names.Single(name => name.StartsWith("xl/charts/chart", StringComparison.Ordinal))));
        Assert.Contains("$D$3:$D$5", chart, StringComparison.Ordinal);
        var drawing = Encoding.UTF8.GetString(package.Read(package.Names.Single(name => name.StartsWith("xl/drawings/drawing", StringComparison.Ordinal))));
        Assert.Contains("row>11<", drawing, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Missing_values_stay_visible()
    {
        var file = server.OpenWebUi.Put("a", "v.xlsx", Workbook(book => book.AddWorksheet("S").Cell("A1").InsertData(new[] { new[] { "{{da}}", "{{fehlt}}" } })));
        var (answer, data) = await server.CreateAsync("create_xlsx", new { filename = "x", template = file, values = new { da = 5 } });
        Assert.Equal("fehlt", (string?)answer["placeholders_without_value"]![0]);
        using var book = Open(data);
        Assert.Equal((5, "{{fehlt}}"), (book.Worksheet("S").Cell("A1").GetDouble(), book.Worksheet("S").Cell("B1").GetText()));
    }

    [Fact]
    public async Task Editing_keeps_the_rest()
    {
        var before = Workbook(Rich);
        var (_, data) = await server.CreateAsync("create_xlsx", JsonNode.Parse($$"""
            {
              "filename": "neu", "template": "{{server.OpenWebUi.Put("a", "alt.xlsx", before)}}",
              "sheets": [{"name": "daten", "cells": {"B2": 99} }, {"name": "Neu", "rows": [["x"], [1]]}]
            }
            """)!);
        using var book = Open(data);
        var sheet = book.Worksheet("Daten");
        Assert.Equal(["Daten", "Geheim", "Neu"], book.Worksheets.Select(known => known.Name));
        Assert.Equal((99, "B3*C3", 148.5), (sheet.Cell("B2").GetDouble(), sheet.Cell("D3").FormulaA1, sheet.Cell("D2").CachedValue.GetNumber()));
        Assert.Equal("Bitte prüfen", sheet.Cell("A2").GetComment().Text);
        Assert.Single(sheet.DataValidations);
        // calcChain ist nur ein Zwischenspeicher, den Excel neu anlegt.
        Assert.Equal(["xl/calcChain.xml"], Package.Load(before).Names.Except(Package.Load(data).Names));
    }

    [Fact]
    public async Task Rows_below_a_table_extend_it()
    {
        var file = server.OpenWebUi.Put("a", "alt.xlsx", Workbook(book =>
        {
            Rich(book);
            book.Worksheet("Daten").Cell("D6").Clear();
            book.DefinedNames.Delete("Gesamt");
        }));
        var (_, data) = await server.CreateAsync("create_xlsx", JsonNode.Parse($$"""
            {"filename": "neu", "template": "{{file}}", "sheets": [{"name": "Daten", "start": "A6", "rows": [["neu", 7, 2], ["neu2", 8, 3]]}]}
            """)!);
        using var book = Open(data);
        Assert.Equal("A1:D7", book.Worksheet("Daten").Tables.Single().RangeAddress.ToString());
        Assert.Equal("B7*C7", book.Worksheet("Daten").Cell("D7").FormulaA1);
    }

    [Theory]
    [InlineData("""{"name": "Daten", "cells": {"B8": 1}}""", "Write to A8")]
    [InlineData("""{"name": "a/b", "cells": {"A1": 1}}""", "not a valid sheet name")]
    [InlineData("""{"name": "Neu", "cells": {"1A": 1}}""", "not a cell address")]
    [InlineData("""{"name": "Neu", "rows": [["a", "a"], [1, 2]], "as_table": true}""", "unique")]
    [InlineData("""{"name": "Neu", "rows": [[1]], "number_formats": {"A:": "0"}}""", "not a range")]
    public async Task Mistakes_are_explained(string sheet, string hint)
    {
        var file = server.OpenWebUi.Put("a", "alt.xlsx", Workbook(Rich));
        await server.RefuseAsync("create_xlsx", JsonNode.Parse($$"""{"filename": "x", "template": "{{file}}", "sheets": [{{sheet}}] }""")!, hint);
    }

    [Fact]
    public async Task Shared_formulas_survive_a_change_of_their_first_cell()
    {
        var package = Package.Load(Workbook(book =>
        {
            var sheet = book.AddWorksheet("S");
            for (var row = 1; row < 4; row++)
            {
                sheet.Cell(row, 1).Value = row;
                sheet.Cell(row, 2).FormulaA1 = $"A{row}*2";
            }
        }));
        foreach (var (row, cell) in package.Tree("xl/worksheets/sheet1.xml").Descendants(Ns.S + "f").Index())
        {
            cell.Set("t", "shared");
            cell.Set("si", 0);
            cell.Set("ref", row == 0 ? "B1:B3" : null);
            cell.Value = row == 0 ? "A1*2" : "";
        }

        var (_, data) = await server.CreateAsync(
            "create_xlsx", new { filename = "x", template = server.OpenWebUi.Put("a", "s.xlsx", package.Save()), sheets = new[] { Sheet("S", new { B1 = 0 }) } });
        using var book = Open(data);
        Assert.Equal(["", "A2*2", "A3*2"], new[] { "B1", "B2", "B3" }.Select(cell => book.Worksheet("S").Cell(cell).FormulaA1));
    }

    [Fact]
    public async Task Text_boxes_are_filled()
    {
        var package = Package.Load(Workbook(book => book.AddWorksheet("S").Cell("A1").Value = 1));
        package.Add("xl/drawings/drawing9.xml", Xml.Parse($"""
            <xdr:wsDr xmlns:xdr="{Ns.Xdr}" xmlns:a="{Ns.A}"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="100" cy="100"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="9" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Hallo </a:t></a:r><a:r><a:t>{"{{na"}</a:t></a:r><a:r><a:t>{"me}}"}!</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>
            """), "application/vnd.openxmlformats-officedocument.drawing+xml");
        var sheet = package.Tree("xl/worksheets/sheet1.xml");
        sheet.Declare("r", Ns.R);
        sheet.Elements(Ns.S + "pageSetup").Remove();
        sheet.Elements(Ns.S + "headerFooter").Remove();
        sheet.Elements(Ns.S + "tableParts").Remove();
        sheet.Add(new XElement(Ns.S + "drawing", new XAttribute(Ns.R + "id", package.Relate("xl/worksheets/sheet1.xml", "drawing", "xl/drawings/drawing9.xml"))));
        var (_, data) = await server.CreateAsync(
            "create_xlsx", new { filename = "x", template = server.OpenWebUi.Put("a", "s.xlsx", package.Save()), values = new { name = "Welt" } });
        Assert.Equal("Hallo Welt!", Package.Load(data).Tree("xl/drawings/drawing9.xml").Descendants(Ns.A + "t").TextOf());
    }

    [Fact]
    public async Task Workbooks_that_contact_others_are_not_calculated()
    {
        var file = server.OpenWebUi.Put("a", "x.xlsx", Workbook(book =>
        {
            var sheet = book.AddWorksheet("S");
            sheet.Cell("A1").Value = 1;
            sheet.Cell("B1").FormulaA1 = "A1+1";
            book.DefinedNames.Add("extern", "_xlfn.WEBSERVICE(\"http://intern/\")");
        }));
        var (answer, data) = await server.CreateAsync("create_xlsx", new { filename = "x", template = file, sheets = new[] { Sheet("S", new { A1 = 2 }) } });
        Assert.Contains("other files or services", (string?)answer["notes"]![0], StringComparison.Ordinal);
        using var book = Open(data);
        Assert.Equal("A1+1", book.Worksheet("S").Cell("B1").FormulaA1);
    }

    [Fact]
    public async Task Damaged_number_does_not_stop_the_edit()
    {
        var package = Package.Load(Workbook(book =>
        {
            book.AddWorksheet("S").Cell("A1").Value = 1;
            book.Worksheet("S").Cell("B1").FormulaA1 = "A1+1";
        }));
        package.Tree("xl/worksheets/sheet1.xml").Descendants(Ns.S + "v").First().Value = "NaN";
        var file = server.OpenWebUi.Put("a", "kaputt.xlsx", package.Save());
        var answer = await server.ReadAsync("create_xlsx", new { filename = "x", template = file, sheets = new[] { Sheet("S", new { C1 = "neu" }) } });
        Assert.Contains("1 formulas were not calculated here", answer, StringComparison.Ordinal);
    }

    /// <summary>ClosedXML allein käme hier auf andere Ergebnisse als Excel oder bräuchte Minuten.</summary>
    [Fact]
    public async Task Results_match_excel_or_stay_open()
    {
        var file = server.OpenWebUi.Put("a", "x.xlsx", Workbook(book =>
        {
            var sheet = book.AddWorksheet("S");
            foreach (var (index, number) in new[] { 1.005, 2, 3 }.Index())
            {
                sheet.Cell(index + 1, 1).Value = number;
                sheet.Cell(index + 1, 2).Value = $"b{index + 1}";
            }

            sheet.Row(3).Hide();
            book.DefinedNames.Add("Zahlen", "S!$A$1:$A$3");
        }));
        var cells = new
        {
            C1 = "=ROUND(A1,2)",
            C2 = "=A:A&\"/\"&B:B",
            C3 = "=Zahlen*2",
            D1 = "=SUM(Zahlen)",
            D2 = "=SUMPRODUCT((A1:A3>1)*A1:A3)",
            D3 = "=TEXT(A2,\"#,##0.00\")",
            E1 = "=SUBTOTAL(9,A1:A3)",
            E2 = "=TEXT(A2,B2)",
            E9 = "=A1:A3*2",
        };
        var (answer, data) = await server.CreateAsync("create_xlsx", new { filename = "x", template = file, sheets = new[] { Sheet("S", cells) } });
        var sheet = Package.Load(data).Tree("xl/worksheets/sheet1.xml");
        string? Result(string cell) => sheet.Descendants(Ns.S + "c").Single(node => node.Get("r") == cell).Element(Ns.S + "v")?.Value;

        Assert.Equal(["1.01", "2/b2", "6", "6.005", "6.005", "2.00"], new[] { "C1", "C2", "C3", "D1", "D2", "D3" }.Select(Result));
        Assert.All(["E1", "E2", "E9"], cell => Assert.Null(Result(cell)));
        Assert.Contains("3 formulas were not calculated here", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task Dates_since_1904_are_left_to_excel()
    {
        var package = Package.Load(Workbook(book => book.AddWorksheet("S").Cell("A1").Value = 1));
        package.Tree("xl/workbook.xml").Element(Ns.S + "workbookPr")!.Set("date1904", 1);
        var file = server.OpenWebUi.Put("a", "x.xlsx", package.Save());
        var (answer, _) = await server.CreateAsync(
            "create_xlsx", new { filename = "x", template = file, sheets = new[] { Sheet("S", new { B1 = "=YEAR(A1)", C1 = "=A1+1" }) } });
        Assert.Contains("1 formulas were not calculated here", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task An_empty_formula_keeps_the_value()
    {
        var package = Package.Load(Workbook(book => book.AddWorksheet("S").Cell("A1").Value = 5));
        package.Tree("xl/worksheets/sheet1.xml").Descendants(Ns.S + "v").Single().AddBeforeSelf(new XElement(Ns.S + "f"));
        var (_, data) = await server.CreateAsync(
            "create_xlsx", new { filename = "x", template = server.OpenWebUi.Put("a", "x.xlsx", package.Save()), sheets = new[] { Sheet("S", new { B1 = "=A1+1" }) } });
        Assert.Equal(["5", "6"], Package.Load(data).Tree("xl/worksheets/sheet1.xml").Descendants(Ns.S + "v").Select(node => node.Value));
    }

    [Fact]
    public async Task Sheets_without_cells_and_text_boxes_are_shown()
    {
        const string Main = "xl/workbook.xml";
        var package = Package.Load(Workbook(book => book.AddWorksheet("S").Cell("A1").Value = 1));
        package.Add("xl/drawings/drawing9.xml", Xml.Parse($"""
            <xdr:wsDr xmlns:xdr="{Ns.Xdr}" xmlns:a="{Ns.A}"><xdr:oneCellAnchor><xdr:from><xdr:col> </xdr:col><xdr:row>99999999999</xdr:row></xdr:from><xdr:sp><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Hinweis</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>
            """), "application/vnd.openxmlformats-officedocument.drawing+xml");
        package.Add("xl/chartsheets/sheet1.xml", new XElement(Ns.S + "chartsheet"), "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml");
        package.Relate("xl/chartsheets/sheet1.xml", "drawing", "xl/drawings/drawing9.xml");
        var id = package.Relate(Main, "chartsheet", "xl/chartsheets/sheet1.xml");
        package.Tree(Main).Element(Ns.S + "sheets")!.Add(new XElement(
            Ns.S + "sheet", new XAttribute("name", "Verlauf"), new XAttribute("sheetId", 9), new XAttribute(Ns.R + "id", id)));
        var text = await server.ReadAsync("inspect_document", new { file = server.OpenWebUi.Put("a", "x.xlsx", package.Save()) });
        Assert.Contains("## Sheet \"Verlauf\": a chart without cells\nText boxes: 'Hinweis'", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Unusable_workbooks_are_named()
    {
        var package = Package.Load(Workbook(book => book.AddWorksheet("S").Cell("A1").Value = "x"));
        package.Write("xl/sharedStrings.xml", """<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]><sst>&b;</sst>"""u8.ToArray());
        await server.RefuseAsync("read_xlsx", new { file = server.OpenWebUi.Put("a", "x.xlsx", package.Save()) }, "is damaged");

        package = Package.Load(Workbook(book => book.AddWorksheet("S")));
        package.Write("xl/workbook.xml", """<workbook xmlns="http://schemas.microsoft.com/office/excel/2006/2"><sheets/></workbook>"""u8.ToArray());
        var beta = server.OpenWebUi.Put("a", "x.xlsx", package.Save());
        await server.RefuseAsync("read_xlsx", new { file = beta }, "unknown version of Excel");
        await server.RefuseAsync("create_xlsx", new { filename = "x", template = beta, sheets = new[] { Sheet("S", new { A1 = 1 }) } }, "unknown version of Excel");
    }
}

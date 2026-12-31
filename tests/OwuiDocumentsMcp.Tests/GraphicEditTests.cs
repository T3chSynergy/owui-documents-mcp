using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using OwuiDocumentsMcp.Excel;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.PowerPoint;

namespace OwuiDocumentsMcp.Tests;

/// <summary>Vorhandene Diagramme, SmartArt-Grafiken und Tabellen ändern und Folien verdoppeln.</summary>
public sealed class GraphicEditTests(ServerFixture server) : IClassFixture<ServerFixture>
{
    private static readonly XNamespace A = Ns.A;
    private static readonly XNamespace C = Ns.C;
    private static readonly XNamespace D = Ns.Dgm;
    private static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    private async Task<(Package Package, JsonNode Answer, string File)> EditAsync(string kind, string template, string changes)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", template);
        var (answer, data) = await server.CreateAsync($"create_{kind}", call);
        return (Package.Load(data), answer, (string)answer["file_id"]!);
    }

    private Task RefuseAsync(string kind, string template, string changes, string hint)
    {
        var call = JsonNode.Parse(changes)!;
        (call["filename"], call["template"]) = ("neu", template);
        return server.RefuseAsync($"create_{kind}", JsonSerializer.Deserialize<JsonElement>(call), hint);
    }

    // Diagramme

    private async Task<string> ChartAsync()
    {
        var (answer, _) = await server.CreateAsync("create_pptx", JsonNode.Parse("""
            {"filename": "alt", "slides": [{"title": "Umsatz", "chart": {"type": "column", "title": "Alt", "categories": ["Q1", "Q2"], "series": {"2025": [1, 2], "2026": [3, 4]}}}]}
            """)!);
        return (string)answer["file_id"]!;
    }

    /// <summary>Das Diagramm und das Blatt mit seinen Zahlen müssen dasselbe sagen.</summary>
    private static (XElement Chart, SheetEditor Sheet) Chart(Package package, string part)
    {
        var chart = package.Tree(part);
        var book = new WorkbookEditor(Package.Load(package.Read(package.Related(part, "package").Single())));
        foreach (var reference in chart.Descendants(C + "ser").Descendants().Where(node => node.Name == C + "strRef" || node.Name == C + "numRef"))
        {
            var area = CellRef.Bounds(reference.Element(C + "f")!.Value.Split('!')[1]);
            var cells = from row in Enumerable.Range(area.Top, area.Bottom - area.Top + 1)
                        from column in Enumerable.Range(area.Left, area.Right - area.Left + 1)
                        select book.Sheets()[0].TextAt(row, column);
            Assert.Equal(cells, ChartReader.Points(reference).Select(value => value ?? ""));
        }

        return (chart, book.Sheets()[0]);
    }

    [Fact]
    public async Task Charts_change_together_with_their_workbook()
    {
        var file = await ChartAsync();
        var shape = new Presentation(Package.Load(server.OpenWebUi.Files[file].Data)).Shapes("ppt/slides/slide1.xml").Single(shape => PresentationView.Kind(shape) == "chart").Name;
        var (package, _, changed) = await EditAsync("pptx", file, """
            {
              "change_shapes": [{"slide": 1, "shape": "SHAPE", "chart": {
                "title": "Neu", "categories": ["Q1", "Q2", "Q3"], "delete_series": ["2025"], "rename_series": {"2026": "Ist"},
                "series": {"2026": [5, null, 7.5], "Plan": [6, 7, 8]}}}]
            }
            """.Replace("SHAPE", shape, StringComparison.Ordinal));
        var (chart, sheet) = Chart(package, "ppt/charts/chart1.xml");
        Assert.Equal("Neu", chart.Element(C + "chart")!.Element(C + "title")!.Descendants(A + "t").TextOf());
        Assert.Equal(["Ist", "Plan"], chart.Descendants(C + "ser").Select(ChartReader.SeriesName));
        Assert.Equal(["Q1", "Q2", "Q3"], ChartReader.Points(chart.Descendants(C + "cat").First()));
        Assert.Equal(["5", null, "7.5"], ChartReader.Points(chart.Descendants(C + "val").First()));
        Assert.Equal(("Ist", "Plan", ""), (sheet.TextAt(1, 2), sheet.TextAt(1, 3), sheet.TextAt(1, 4)));

        // Nur ein paar Werte ändern lässt alles andere stehen.
        var (again, _, _) = await EditAsync("pptx", changed, """{"change_shapes": [{"slide": 1, "shape": "SHAPE", "chart": {"series": {"Plan": [1, 2, 3]}}}]}""".Replace("SHAPE", shape, StringComparison.Ordinal));
        chart = Chart(again, "ppt/charts/chart1.xml").Chart;
        Assert.Equal(["5", null, "7.5", "1", "2", "3"], chart.Descendants(C + "val").SelectMany(ChartReader.Points));

        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "SHAPE", "chart": {"categories": ["Q1"], "series": {"2025": [1]}}}]}""".Replace("SHAPE", shape, StringComparison.Ordinal), "'2026' is missing");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "SHAPE", "chart": {"series": {"2025": [1, 2, 3]}}}]}""".Replace("SHAPE", shape, StringComparison.Ordinal), "change_shapes[0].chart");
    }

    // SmartArt

    private const string Kinds = "application/vnd.openxmlformats-officedocument.drawingml.diagram";

    /// <summary>Eine Liste mit den Feldern Analyse, Umsetzung mit einem Unterpunkt, und Betrieb, wie PowerPoint sie ablegt.</summary>
    /// <returns>Der Verweis auf das SmartArt.</returns>
    private static string AddSmartArt(Package package, string owner)
    {
        static string Id(string name) => $"{{00000000-0000-0000-0000-{string.Concat(name.Select(sign => ((int)sign).ToString("X2"))).PadLeft(12, '0')}}}";
        static string Paragraph(string text, string look = "") => $"<a:p><a:r><a:rPr lang=\"de-DE\"{look}/><a:t>{text}</a:t></a:r></a:p>";
        static string Body(string content) => $"<a:bodyPr/><a:lstStyle/>{content}";
        static string Point(string id, string type, string text = "") => $"<dgm:pt modelId=\"{Id(id)}\"{type}><dgm:prSet/><dgm:spPr/><dgm:t>{Body(text.Length > 0 ? Paragraph(text) : "<a:p/>")}</dgm:t></dgm:pt>";
        static string Shape(string id, string subject, string name, string style = "") => $"<dgm:pt modelId=\"{Id(id)}\" type=\"pres\"><dgm:prSet presAssocID=\"{Id(subject)}\" presName=\"{name}\"{style}/><dgm:spPr/></dgm:pt>";
        static string Trans(string id) => Point("p" + id, $" type=\"parTrans\" cxnId=\"{Id("c" + id)}\"") + Point("s" + id, $" type=\"sibTrans\" cxnId=\"{Id("c" + id)}\"");
        static string Child(string id, string parent, int order) => $"<dgm:cxn modelId=\"{Id("c" + id)}\" srcId=\"{Id(parent)}\" destId=\"{Id(id)}\" srcOrd=\"{order}\" destOrd=\"0\" parTransId=\"{Id("p" + id)}\" sibTransId=\"{Id("s" + id)}\"/>";
        static string Link(string type, string from, string to, int source, int target = 0) => $"<dgm:cxn modelId=\"{Id(type[4..6] + from + to)}\" type=\"{type}\" srcId=\"{Id(from)}\" destId=\"{Id(to)}\" srcOrd=\"{source}\" destOrd=\"{target}\" presId=\"urn:test\"/>";
        static string Style(int index) => $" presStyleLbl=\"node1\" presStyleIdx=\"{index}\" presStyleCnt=\"3\"";
        static string Box(string id, int left, string texts) =>
            $"<dsp:sp modelId=\"{Id(id)}\"><dsp:nvSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x=\"{left}\" y=\"0\"/><a:ext cx=\"1800000\" cy=\"900000\"/></a:xfrm>"
            + $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></dsp:spPr><dsp:style><a:lnRef idx=\"2\"><a:schemeClr val=\"lt1\"/></a:lnRef><a:fillRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></dsp:style>"
            + $"<dsp:txBody>{Body(texts)}</dsp:txBody><dsp:txXfrm><a:off x=\"{left + 100000}\" y=\"0\"/><a:ext cx=\"1600000\" cy=\"900000\"/></dsp:txXfrm></dsp:sp>";

        var spaces = $"xmlns:dgm=\"{D}\" xmlns:a=\"{A}\" xmlns:dsp=\"{Dsp}\" xmlns:r=\"{Ns.R}\"";
        var folder = owner[..(owner.IndexOf('/', StringComparison.Ordinal) + 1)] + "diagrams/";
        string Add(string name, string type, string xml, string relation)
        {
            package.Add($"{folder}{name}1.xml", XElement.Parse(xml), type);
            return package.RelateAs(owner, relation, $"{folder}{name}1.xml");
        }

        var office = $"{Ns.R}/";
        var drawing = Add("drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml", $"""
            <dsp:drawing {spaces}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>
            {Box("x1", 0, Paragraph("Analyse", " sz=\"2000\""))}{Box("x2", 2000000, Paragraph("Umsetzung", " sz=\"2000\" b=\"1\"") + Paragraph("Schulung", " sz=\"2000\""))}{Box("x3", 4000000, Paragraph("Betrieb", " sz=\"2000\""))}</dsp:spTree></dsp:drawing>
            """, "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing");
        var data = Add("data", $"{Kinds}Data+xml", $"""
            <dgm:dataModel {spaces}><dgm:ptLst>{Point("d", " type=\"doc\"")}{Point("1", "", "Analyse")}{Trans("1")}{Point("2", "", "Umsetzung").Replace("lang=\"de-DE\"", "lang=\"de-DE\" b=\"1\"", StringComparison.Ordinal)}{Trans("2")}{Point("4", "", "Schulung")}{Trans("4")}{Point("3", "", "Betrieb")}{Trans("3")}
            {Shape("x0", "d", "list")}{Shape("x1", "1", "node", Style(0))}{Shape("y1", "s1", "space")}{Shape("x2", "2", "node", Style(1))}{Shape("y2", "s2", "space")}{Shape("x3", "3", "node", Style(2))}</dgm:ptLst>
            <dgm:cxnLst>{Child("1", "d", 0)}{Child("2", "d", 1)}{Child("3", "d", 2)}{Child("4", "2", 0)}{Link("presOf", "d", "x0", 0)}{Link("presOf", "1", "x1", 0)}{Link("presOf", "2", "x2", 0)}{Link("presOf", "4", "x2", 0, 1)}{Link("presOf", "3", "x3", 0)}
            {Link("presParOf", "x0", "x1", 0)}{Link("presParOf", "x0", "y1", 1)}{Link("presParOf", "x0", "x2", 2)}{Link("presParOf", "x0", "y2", 3)}{Link("presParOf", "x0", "x3", 4)}</dgm:cxnLst><dgm:bg/><dgm:whole/>
            <dgm:extLst><a:ext uri="{Dsp}"><dsp:dataModelExt relId="{drawing}" minVer="{D}"/></a:ext></dgm:extLst></dgm:dataModel>
            """, office + "diagramData");
        var layout = Add("layout", $"{Kinds}Layout+xml", $"<dgm:layoutDef {spaces}><dgm:layoutNode/></dgm:layoutDef>", office + "diagramLayout");
        var style = Add("quickStyle", $"{Kinds}Style+xml", $"<dgm:styleDef {spaces}><dgm:styleLbl name=\"node1\"/></dgm:styleDef>", office + "diagramQuickStyle");
        var colors = Add("colors", $"{Kinds}Colors+xml", $"<dgm:colorsDef {spaces}/>", office + "diagramColors");
        return $"<a:graphic xmlns:a=\"{A}\"><a:graphicData uri=\"{D}\"><dgm:relIds xmlns:dgm=\"{D}\" xmlns:r=\"{Ns.R}\" r:dm=\"{data}\" r:lo=\"{layout}\" r:qs=\"{style}\" r:cs=\"{colors}\"/></a:graphicData></a:graphic>";
    }

    private string Slide()
    {
        var deck = SlideTests.Deck("");
        var graphic = AddSmartArt(deck.Package, deck.Slides[0]);
        Presentation.Tree(deck.Package.Tree(deck.Slides[0]))!.Add(XElement.Parse($"""
            <p:graphicFrame xmlns:p="{Ns.P}" xmlns:a="{A}"><p:nvGraphicFramePr><p:cNvPr id="5" name="Ablauf"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="360000" y="360000"/><a:ext cx="6000000" cy="900000"/></p:xfrm>{graphic}</p:graphicFrame>
            """));
        return server.OpenWebUi.Put("a", "smartart.pptx", deck.Package.Save());
    }

    private async Task<string> BoxesAsync(string file)
    {
        var text = await server.ReadAsync("read_pptx", new { file });
        return string.Join('\n', text.Split('\n').SkipWhile(line => !line.Contains("\"Ablauf\" (SmartArt", StringComparison.Ordinal)).Skip(1).Select(line => line.Length > 6 ? line[6..] : ""));
    }

    [Fact]
    public async Task Words_in_smartart_change_in_data_and_drawing()
    {
        var file = Slide();
        Assert.Equal("Analyse\n**Umsetzung**\n  Schulung\nBetrieb", await BoxesAsync(file));
        var (package, answer, result) = await EditAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Ablauf", "text": "Analyse\n**Einführung**\n  Schulung der Teams und Übergabe an den Support\nBetrieb"}]}""");
        Assert.Null(answer["warnings"]);
        Assert.Equal("Analyse\n**Einführung**\n  Schulung der Teams und Übergabe an den Support\nBetrieb", await BoxesAsync(result));

        // PowerPoint zeigt die fertige Zeichnung. Sie muss dasselbe sagen, und der längere Text muss hineinpassen.
        var shapes = package.Tree("ppt/diagrams/drawing1.xml").Descendants(Dsp + "sp").ToList();
        Assert.Equal(["Analyse", "Einführung|Schulung der Teams und Übergabe an den Support", "Betrieb"], shapes.Select(shape => string.Join('|', shape.Descendants(A + "p").Select(paragraph => paragraph.Value))));
        var sizes = shapes.Descendants(A + "rPr").Select(look => look.Int("sz")).Distinct().ToList();
        Assert.InRange(Assert.Single(sizes), 500, 1900);
        Assert.True(shapes[1].Descendants(A + "rPr").First().Flag("b"));
    }

    [Fact]
    public async Task Boxes_of_smartart_come_and_go()
    {
        var (package, answer, result) = await EditAsync("pptx", Slide(), """{"change_shapes": [{"slide": 1, "shape": "Ablauf", "text": "Analyse\nEntwurf\n  Muster\n  Test\n**Umsetzung**\n  Schulung"}]}""");
        Assert.Equal("Analyse\nEntwurf\n  Muster\n  Test\n**Umsetzung**\n  Schulung", await BoxesAsync(result));
        Assert.Contains("PowerPoint arranges them when it opens the file", answer["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        Assert.DoesNotContain(package.Names, name => name.Contains("diagrams/drawing", StringComparison.Ordinal));

        // Die Darstellung folgt den Feldern: je Feld eine Form, dazwischen ein Abstand, und Unterpunkte in der Form ihres Feldes.
        var data = new SmartArtData(package.Tree("ppt/diagrams/data1.xml"));
        Assert.DoesNotContain(data.Root.Descendants(), node => node.Name.LocalName == "dataModelExt");
        var shapes = data.Root.Descendants(D + "pt").Where(point => point.Get("type") == "pres").ToList();
        Assert.Equal(["list", "node", "space", "node", "space", "node"], shapes.Select(shape => shape.Element(D + "prSet")!.Get("presName")));
        Assert.Equal(["Analyse", "EntwurfMusterTest", "UmsetzungSchulung"], shapes.Where(shape => shape.Element(D + "prSet")!.Get("presName") == "node").Select(shape => string.Concat(data.ShownIn(shape.Get("modelId")).Select(point => point.Value))));
        Assert.Equal(["0/3", "1/3", "2/3"], shapes.Select(shape => shape.Element(D + "prSet")!).Where(style => style.Get("presStyleLbl") == "node1").Select(style => $"{style.Get("presStyleIdx")}/{style.Get("presStyleCnt")}"));
        var points = data.Root.Descendants(D + "pt").Select(point => point.Get("modelId")).ToList();
        Assert.Equal(points.Count, points.Distinct().Count());
        Assert.All(data.Root.Descendants(D + "cxn"), link => Assert.True(points.Contains(link.Get("srcId")) && points.Contains(link.Get("destId"))));
        Assert.Equal(6 + 1 + (2 * 6) + 6, points.Count); // Felder, Wurzel, Übergänge und Formen, nichts bleibt übrig.
    }

    [Fact]
    public async Task Smartart_follows_another_slide_size()
    {
        var (package, _, _) = await EditAsync("pptx", Slide(), """{"slide_size": "4:3"}""");
        var shapes = package.Tree("ppt/diagrams/drawing1.xml").Descendants(Dsp + "sp").ToList();
        Assert.Equal([(0, 1_350_000), (1_500_000, 1_350_000), (3_000_000, 1_350_000)], shapes.Select(shape => Place(shape.Descendants(A + "xfrm").Single())));
        // Der Text hat eine eigene Fläche und seine eigene Größe.
        Assert.Equal([(75_000, 1_200_000), (1_575_000, 1_200_000), (3_075_000, 1_200_000)], shapes.Select(shape => Place(shape.Element(Dsp + "txXfrm")!)));
        Assert.All(shapes.Descendants(A + "rPr"), look => Assert.Equal(1500, look.Int("sz")));
        static (long, long) Place(XElement transform) => (transform.Element(A + "off").Long("x"), transform.Element(A + "ext").Long("cx"));
    }

    [Fact]
    public async Task Smartart_in_word_works_the_same_way()
    {
        var package = Package.Load(ServerFixture.Word("<w:p><w:r><w:t>Vorher</w:t></w:r></w:p>"));
        var graphic = AddSmartArt(package, "word/document.xml");
        package.Tree("word/document.xml").Element(Ns.W + "body")!.Elements(Ns.W + "p").First().AddAfterSelf(XElement.Parse($"""
            <w:p xmlns:w="{Ns.W}" xmlns:wp="{Ns.Wp}"><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="6000000" cy="900000"/><wp:docPr id="5" name="Ablauf"/><wp:cNvGraphicFramePr/>{graphic}</wp:inline></w:drawing></w:r></w:p>
            """));
        var file = server.OpenWebUi.Put("a", "smartart.docx", package.Save());
        var shown = await server.ReadAsync("read_docx", new { file });
        Assert.Contains("⟦boxes of the SmartArt:\n    Analyse\n    **Umsetzung**\n      Schulung\n    Betrieb⟧", shown, StringComparison.Ordinal);

        // Gibt das Modell den Block so zurück, wie es ihn gelesen hat, landen die Felder nicht als Text im Dokument.
        var (same, unchanged, _) = await EditAsync("docx", file, JsonSerializer.Serialize(new { replace_blocks = new[] { new { blocks = "2", content = shown[shown.IndexOf("[2]", StringComparison.Ordinal)..] } } }));
        Assert.Contains("nothing was changed", unchanged["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        Assert.Equal(["Vorher", ""], same.Tree("word/document.xml").Element(Ns.W + "body")!.Elements(Ns.W + "p").Select(paragraph => paragraph.Descendants(Ns.W + "t").TextOf()));

        var (_, answer, result) = await EditAsync("docx", file, """{"track_changes": true, "change_smartart": [{"block": 2, "text": "Analyse\n**Umsetzung**\n  Schulung\n  Abnahme\nBetrieb"}]}""");
        Assert.Contains("Schulung\n      Abnahme\n    Betrieb⟧", await server.ReadAsync("read_docx", new { file = result }), StringComparison.Ordinal);
        Assert.Contains("Word arranges them", answer["warnings"]!.ToJsonString(), StringComparison.Ordinal);
        Assert.Contains("Word cannot track changes to charts and SmartArt", answer["notes"]!.ToJsonString(), StringComparison.Ordinal);
        await RefuseAsync("docx", file, """{"change_smartart": [{"block": 1, "text": "x"}]}""", "block 1 has no SmartArt that can be changed");
        await RefuseAsync("docx", file, """{"change_charts": [{"block": 2, "title": "x"}]}""", "block 2 has no chart that can be changed");
    }

    // Tabellen

    /// <summary>Eine Tabelle mit Überschriften, einer verbundenen Zelle über zwei Zeilen und einer über zwei Spalten.</summary>
    private string Table()
    {
        static string Cell(string text, string merge = "", string look = "") =>
            $"<a:tc{merge}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>{(text.Length > 0 ? $"<a:r><a:rPr lang=\"de-DE\"{look}/><a:t>{text}</a:t></a:r>" : "")}</a:p></a:txBody><a:tcPr/></a:tc>";
        static string Row(params string[] cells) => $"<a:tr h=\"360000\">{string.Concat(cells)}</a:tr>";
        var rows = Row(Cell("Bereich", look: " b=\"1\""), Cell("2025", look: " b=\"1\""), Cell("2026", look: " b=\"1\""))
            + Row(Cell("Nord", " rowSpan=\"2\""), Cell("1", look: " i=\"1\""), Cell("2"))
            + Row(Cell("", " vMerge=\"1\""), Cell("3"), Cell("4"))
            + Row(Cell("Summe"), Cell("offen", " gridSpan=\"2\""), Cell("", " hMerge=\"1\""));
        return server.OpenWebUi.Put("a", "tabelle.pptx", SlideTests.Deck($$"""
            <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="Zahlen"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{1|1|9|4}</p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="1080000"/><a:gridCol w="1080000"/><a:gridCol w="1080000"/></a:tblGrid>{{rows}}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>
            """).Package.Save());
    }

    private async Task<List<string>> RowsAsync(string file) =>
        [.. (await server.ReadAsync("read_pptx", new { file })).Split('\n').Select(line => line.Trim()).Where(line => line.StartsWith("| ", StringComparison.Ordinal))];

    [Fact]
    public async Task Tables_on_slides_gain_and_lose_rows_and_columns()
    {
        var file = Table();
        Assert.Equal(["| **Bereich** | **2025** | **2026** |", "| Nord | *1* | 2 |", "| ^ | 3 | 4 |", "| Summe | offen | ^ |"], await RowsAsync(file));
        var (package, _, result) = await EditAsync("pptx", file, """
            {
              "change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {
                "cells": {"C3": "20"}, "add_rows": [["", 5, 6], [null, 7, 8]], "after_row": 2, "delete_rows": "2",
                "add_columns": [["2027", "", 10]], "after_column": 3}}]
            }
            """);

        // Die gelöschte Zeile trug den Text der verbundenen Zelle. Er bleibt, und die neuen Zeilen gehören zu ihr.
        Assert.Equal(
            ["| **Bereich** | **2025** | **2026** | **2027** |", "| Nord | *5* | 6 |  |", "| ^ | *7* | 8 |  |", "| ^ | 3 | 20 | 10 |", "| Summe | offen | ^ |  |"], await RowsAsync(result));
        var table = package.Tree("ppt/slides/slide1.xml").Descendants(A + "tbl").Single();
        Assert.Equal([3, 2], table.Descendants(A + "tc").Select(cell => cell.Int("rowSpan") + cell.Int("gridSpan")).Where(span => span > 0));
        Assert.Equal(3 * 1_080_000, table.Descendants(A + "gridCol").Sum(column => column.Long("w")));
        Assert.Equal(5 * 360_000, table.Descendants(A + "tr").Sum(row => row.Long("h")));

        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"cells": {"A3": "x"}}}]}""", "is part of a merged cell");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"cells": {"B2": "x"}, "delete_rows": "2"}}]}""", "cells: 'B2' is in row 2, which this call deletes");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"add_rows": [["a", "b", "c"]], "delete_columns": "2"}}]}""", "add_rows[0]: 'b' is in column 2, which this call deletes");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"cells": {"D1": "x"}}}]}""", "The table has 4 rows and 3 columns.");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"delete_rows": "1-4"}}]}""", "Use delete to remove the table");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"add_rows": [["x", 5, 6]], "after_row": 2}}]}""", "'x' would be part of a merged cell");
        await RefuseAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "text": "x"}]}""", "takes no text. Use `table`.");

        // Eine Spalte, Zeile für Zeile geschrieben, ergäbe vier Spalten mit je einer Überschrift.
        await RefuseAsync(
            "pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"add_columns": [["2027"], [9], [10], [19]]}}]}""",
            "add_columns has 4 columns with one value each, and the table has 4 rows. This looks like one column written row by row.");
        var (_, _, narrow) = await EditAsync("pptx", file, """{"change_shapes": [{"slide": 1, "shape": "Zahlen", "table": {"add_columns": [["2027"], ["2028"]], "delete_columns": [2, "3"]}}]}""");
        Assert.Equal("| **Bereich** | **2027** | **2028** |", (await RowsAsync(narrow))[0]);
    }

    // Kopien

    [Fact]
    public async Task Copied_slides_have_their_own_charts_and_notes()
    {
        var (start, _) = await server.CreateAsync("create_pptx", JsonNode.Parse("""
            {
              "filename": "alt",
              "slides": [
                {"title": "Nord", "notes": "Notiz", "chart": {"type": "column", "categories": ["Q1", "Q2"], "series": {"2026": [1, 2]}}},
                {"title": "Ende"}
              ]
            }
            """)!);
        var file = (string)start["file_id"]!;
        var deck = new Presentation(Package.Load(server.OpenWebUi.Files[file].Data));
        var (title, shape) = (deck.Shapes(deck.Slides[0]).First(found => found.IsTitle).Name, deck.Shapes(deck.Slides[0]).Single(found => PresentationView.Kind(found) == "chart").Name);
        var (package, _, _) = await EditAsync("pptx", file, """
            {
              "copy_slides": [
                {"slide": 1, "changes": [{"shape": "TITLE", "text": "Süd"}, {"shape": "SHAPE", "chart": {"series": {"2026": [8, 9]}}}]},
                {"slide": 1, "after_slide": 2}
              ],
              "change_shapes": [{"slide": 1, "shape": "TITLE", "text": "Nord neu"}]
            }
            """.Replace("SHAPE", shape, StringComparison.Ordinal).Replace("TITLE", title, StringComparison.Ordinal));
        var result = new Presentation(package);
        Assert.Equal(["Nord neu", "Süd", "Ende", "Nord"], result.Slides.Select(slide => Shape.PlainText(result.Shapes(slide).First(found => found.IsTitle).Text)));
        var charts = result.Slides.SelectMany(slide => package.Related(slide, "chart")).ToList();
        Assert.Equal(3, charts.Distinct().Count());
        Assert.Equal(["1 2", "8 9", "1 2"], charts.Select(chart => string.Join(' ', ChartReader.Points(Chart(package, chart).Chart.Descendants(C + "val").Single()))));

        // Jede Notizseite gehört zu ihrer Folie.
        foreach (var slide in new[] { 0, 1, 3 }.Select(index => result.Slides[index]))
        {
            Assert.Equal(slide, Assert.Single(package.Related(result.NotesOf(slide)!, "slide")));
        }

        await RefuseAsync("pptx", file, """{"copy_slides": [{"slide": 3}]}""", "copy_slides[0].slide: 3 is out of range. There are 2 slides.");
        await RefuseAsync("pptx", file, """{"copy_slides": [{"slide": 1, "after_slide": 7}]}""", "copy_slides[0].after_slide: slide 7 does not exist");
    }
}

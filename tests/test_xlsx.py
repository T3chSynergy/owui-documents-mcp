import json

import pytest
from conftest import load_book, needs_libreoffice, workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from owui_documents_mcp.errors import DocumentError
from owui_documents_mcp.models import SheetInput
from owui_documents_mcp.package import Package, open_office


def sheets(*specs):
    return [SheetInput(**spec) for spec in specs]


def rich_book(book):
    sheet = book.active
    sheet.title = "Daten"
    sheet.append(["Artikel", "Menge", "Preis", "Summe"])
    for row in range(2, 6):
        sheet.append([f"A{row}", row, 1.5, f"=B{row}*C{row}"])
    sheet["D6"] = "=SUM(D2:D5)"
    sheet["C3"].number_format = "0.00"
    sheet["A2"].comment = Comment("Bitte prüfen", "x")
    sheet.merge_cells("A8:D8")
    sheet.add_table(Table(displayName="Artikel", ref="A1:D5"))
    rule = DataValidation(type="list", formula1='"ja,nein"')
    rule.add("E2:E5")
    sheet.add_data_validation(rule)
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=4, min_row=1, max_row=5), titles_from_data=True)
    sheet.add_chart(chart, "G2")
    book.defined_names["Gesamt"] = DefinedName("Gesamt", attr_text="Daten!$D$6")
    book.create_sheet("Geheim").sheet_state = "hidden"


async def test_inspect_shows_what_text_hides(user, owui):
    text = await user.call("inspect_document", file=owui.put("a", "b.xlsx", workbook(rich_book)))
    for expected in (
        "D2:D5: =B2*C2", "D6: =SUM(D2:D5)", "Table Artikel in A1:D5", "Merged cells: A8:D8",
        "E2:E5 list", "column chart at G2", "'Daten'!$D$2:$D$5", "Gesamt = Daten!$D$6",
        "A2 'Bitte prüfen'", '"Geheim" (hidden)', "No results are stored",
    ):  # fmt: skip
        assert expected in text


async def test_read_pages_and_formats(user, owui, tools):
    def fill(book):
        for row in range(1, 200):
            book.active.append([row, f"=A{row}*2"])
        book.active["A1"].number_format = "0.0%"

    file_id = owui.put("a", "b.xlsx", workbook(fill))
    assert "A1: 1 {0.0%} | B1: =A1*2 → not calculated" in await user.call(
        "read_xlsx", file=file_id, range="A1:B2", show_formats=True
    )
    object.__setattr__(tools.config, "max_output_chars", 500)
    text = await user.call("read_xlsx", file=file_id)
    assert "Continue with range='A" in text
    assert len(text) < 800
    assert "B5: =A5*2" in await user.call("read_xlsx", file=file_id, range="B:B")
    with pytest.raises(DocumentError, match="Sheets: Sheet"):
        await user.call("read_xlsx", file=file_id, sheet="Nope")


async def test_create_from_scratch(user):
    answer, file = await user.create(
        "create_xlsx",
        filename="Umsatz.xlsx",
        sheets=sheets(
            {
                "name": "Umsatz",
                "rows": [
                    ["Monat", "Betrag", "Am", "Id"],
                    ["Jan", 10.5, "2026-01-31", "'007"],
                    ["Feb", 20, None, True],
                ],
                "cells": {"A4": "Summe", "B4": "=SUM(B2:B3)"},
                "styles": {"A4:B4": "total"},
                "number_formats": {"B": '#,##0.00 "€"'},
                "charts": [{"type": "column", "categories": "A2:A3", "values": ["B1:B3"], "title": "U"}],
            },
            {"name": "Tabelle", "rows": [["a", "b"], [1, 2]], "as_table": True, "column_widths": {"A": 33}},
        ),
    )
    assert answer["filename"] == "Umsatz.xlsx"
    book = load_book(file)
    assert book.sheetnames == ["Umsatz", "Tabelle"]
    sheet = book["Umsatz"]
    assert sheet["C2"].is_date
    assert sheet["D2"].value == "007"
    assert sheet["D3"].value is True
    assert sheet["B4"].value == "=SUM(B2:B3)"
    assert sheet["B4"].font.b
    assert sheet["B2"].number_format == '#,##0.00 "€"'
    assert sheet["B1"].number_format == "General"
    assert sheet.freeze_panes == "A2"
    assert len(sheet._charts) == 1
    table = next(iter(book["Tabelle"].tables.values()))
    assert table.ref == "A1:B2"
    assert book["Tabelle"].column_dimensions["A"].width == 33


@needs_libreoffice
async def test_formulas_are_calculated_and_errors_reported(user):
    answer, file = await user.create(
        "create_xlsx",
        filename="x",
        sheets=sheets(
            {"name": "S", "cells": {"A1": 2, "A2": "=A1*21", "A3": "=1/0", "A4": '="a"&A1', "A5": "=A1>1"}}
        ),
    )
    values = load_book(file, data_only=True)["S"]
    assert [values[f"A{row}"].value for row in range(2, 6)] == [42, "#DIV/0!", "a2", True]
    assert answer["formula_errors"] == ["S!A3: #DIV/0! from =1/0"]


@needs_libreoffice
async def test_rows_repeat_and_everything_below_moves(user, owui):
    def fill(book):
        sheet = book.active
        sheet.title = "Angebot"
        sheet["A1"] = "Nr. {{nr}} für {{kunde.name}}"
        sheet["A1"].font = Font(bold=True)
        for column, value in zip(
            "ABCD", ("{{pos.#}}", "{{pos.menge}}", "{{pos.preis}}", "=B3*C3"), strict=True
        ):
            sheet[f"{column}3"] = value
        sheet["C3"].number_format = "0.00"
        sheet["D4"] = "=SUM(D3:D3)"
        sheet["D5"] = "=D4*0.19"
        sheet["D5"].comment = Comment("Steuer", "x")
        sheet.merge_cells("A7:D7")
        sheet.conditional_formatting.add(
            "D3", CellIsRule(operator="greaterThan", formula=["$D$4"], fill=PatternFill(bgColor="FF0000"))
        )
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=4, min_row=3, max_row=3))
        chart.series[0].val.numRef.f = "Angebot!$D$3:$D$3"
        sheet.add_chart(chart, "F10")
        other = book.create_sheet("Kopie")
        other["A1"] = "=Angebot!D5"
        book.defined_names["Steuer"] = DefinedName("Steuer", attr_text="Angebot!$D$5")

    answer, file = await user.create(
        "create_xlsx",
        filename="Angebot",
        template=owui.put("a", "vorlage.xlsx", workbook(fill)),
        values={
            "nr": 17,
            "kunde": {"name": "Müller"},
            "pos": [{"menge": 2, "preis": 10}, {"menge": 1, "preis": 5.5}, {"menge": 3, "preis": 1}],
            "extra": 1,
        },
    )
    assert answer["values_without_placeholder"] == ["extra"]
    assert "placeholders_without_value" not in answer
    book, results = load_book(file), load_book(file, data_only=True)
    sheet = book["Angebot"]
    assert sheet["A1"].value == "Nr. 17 für Müller"
    assert sheet["A1"].font.b
    assert [sheet.cell(row, 1).value for row in (3, 4, 5)] == [1, 2, 3]
    assert sheet["C5"].number_format == "0.00"
    assert [sheet[f"D{row}"].value for row in range(3, 8)] == [
        "=B3*C3",
        "=B4*C4",
        "=B5*C5",
        "=SUM(D3:D5)",
        "=D6*0.19",
    ]
    assert sheet["D7"].comment.text == "Steuer"
    assert str(next(iter(sheet.merged_cells.ranges))) == "A9:D9"
    area = next(iter(sheet.conditional_formatting))
    assert str(area.sqref) == "D3:D5"
    assert area.rules[0].formula == ["$D$6"]
    assert sheet._charts[0].series[0].val.numRef.f == "Angebot!$D$3:$D$5"
    assert sheet._charts[0].anchor._from.row == 11
    assert book.defined_names["Steuer"].attr_text == "Angebot!$D$7"
    assert results["Angebot"]["D6"].value == 28.5
    assert results["Kopie"]["A1"].value == pytest.approx(5.415)


async def test_missing_values_stay_visible(user, owui):
    data = workbook(lambda book: book.active.append(["{{da}}", "{{fehlt}}"]))
    answer, file = await user.create(
        "create_xlsx", filename="x", template=owui.put("a", "v.xlsx", data), values={"da": 5}
    )
    assert answer["placeholders_without_value"] == ["fehlt"]
    assert [cell.value for cell in load_book(file).active[1]] == [5, "{{fehlt}}"]


async def test_editing_keeps_the_rest(user, owui):
    data = workbook(rich_book)
    _, file = await user.create(
        "create_xlsx",
        filename="neu",
        template=owui.put("a", "alt.xlsx", data),
        sheets=sheets({"name": "daten", "cells": {"B2": 99}}, {"name": "Neu", "rows": [["x"], [1]]}),
    )
    book = load_book(file)
    sheet = book["Daten"]
    assert book.sheetnames == ["Daten", "Geheim", "Neu"]
    assert sheet["B2"].value == 99
    assert sheet["D3"].value == "=B3*C3"
    assert len(sheet._charts) == 1
    before, after = Package.load(data), Package.load(file.data)
    assert set(before.names()) <= set(after.names())
    assert before.read("xl/charts/chart1.xml") == after.read("xl/charts/chart1.xml")


async def test_rows_below_a_table_extend_it(user, owui):
    def fill(book):
        rich_book(book)
        book["Daten"]["D6"] = None

    _, file = await user.create(
        "create_xlsx",
        filename="neu",
        template=owui.put("a", "alt.xlsx", workbook(fill)),
        sheets=sheets({"name": "Daten", "start": "A6", "rows": [["neu", 7, 2], ["neu2", 8, 3]]}),
    )
    sheet = load_book(file)["Daten"]
    assert sheet.tables["Artikel"].ref == "A1:D7"
    assert sheet["D7"].value == "=B7*C7"


@pytest.mark.parametrize(
    ("spec", "hint"),
    [
        ({"name": "Daten", "cells": {"B8": 1}}, "Write to A8"),
        ({"name": "a/b", "cells": {"A1": 1}}, "not a valid sheet name"),
        ({"name": "Neu", "cells": {"1A": 1}}, "not a cell address"),
        ({"name": "Neu", "rows": [["a", "a"], [1, 2]], "as_table": True}, "unique"),
        ({"name": "Neu", "rows": [[1]], "number_formats": {"A:": "0"}}, "not a range"),
    ],
)
async def test_mistakes_are_explained(user, owui, spec, hint):
    file_id = owui.put("a", "alt.xlsx", workbook(rich_book))
    with pytest.raises(DocumentError, match=hint):
        await user.call("create_xlsx", filename="x", template=file_id, sheets=sheets(spec))


async def test_shared_formulas_survive_a_change_of_their_first_cell(user, owui):
    data = workbook(lambda book: [book.active.append([row, f"=A{row}*2"]) for row in range(1, 4)])
    package = Package.load(data)
    part = "xl/worksheets/sheet1.xml"
    text = package.read(part).decode()
    text = text.replace("<f>A1*2</f>", '<f t="shared" ref="B1:B3" si="0">A1*2</f>')
    text = text.replace("<f>A2*2</f>", '<f t="shared" si="0"/>').replace(
        "<f>A3*2</f>", '<f t="shared" si="0"/>'
    )
    package.write(part, text.encode())
    _, file = await user.create(
        "create_xlsx",
        filename="x",
        template=owui.put("a", "s.xlsx", package.save()),
        sheets=sheets({"name": "Sheet", "cells": {"B1": 0}}),
    )
    assert [load_book(file).active[f"B{row}"].value for row in (1, 2, 3)] == [0, "=A2*2", "=A3*2"]


async def test_text_boxes_are_filled_and_kept(user, owui):
    data = workbook(rich_book)
    package = Package.load(data)
    box = (
        "<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row>"
        '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="100" cy="100"/><xdr:sp macro="" textlink=""><xdr:nvSpPr>'
        '<xdr:cNvPr id="9" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r>'
        "<a:t>Hallo {{na</a:t></a:r><a:r><a:t>me}}!</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/>"
        "</xdr:oneCellAnchor>"
    )
    part = "xl/drawings/drawing1.xml"
    root = package.read(part).decode()
    head, prefix = root.split("<", 2)[0], "xdr"
    box = (
        root[: root.rindex("</")]
        + box.replace(
            "<xdr:oneCellAnchor>",
            f'<{prefix}:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
        )
        + root[root.rindex("</") :]
    )
    assert head == ""
    package.write(part, box.encode())
    _, file = await user.create(
        "create_xlsx", filename="x", template=owui.put("a", "s.xlsx", package.save()), values={"name": "Welt"}
    )
    text = Package.load(file.data).read(part).decode()
    assert ">Hallo Welt<" in text and ">!<" in text


async def test_macros_are_left_out(user, owui):
    package = Package.load(workbook(lambda book: book.active.append(["{{a}}"])))
    package.add("xl/vbaProject.bin", b"macro", "application/vnd.ms-office.vbaProject")
    package.relate("xl/workbook.xml", "vbaProject", "xl/vbaProject.bin")
    package.set_content_type("xl/workbook.xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
    file_id = owui.put("a", "m.xlsm", package.save())
    assert "VBA macros" in await user.call("inspect_document", file=file_id)
    answer, file = await user.create("create_xlsx", filename="neu.xlsm", template=file_id, values={"a": 1})
    assert answer["filename"] == "neu.xlsx"
    assert not any("vba" in name for name in Package.load(file.data).names())
    assert load_book(file).active["A1"].value == 1


async def test_answer_is_plain_json(user):
    answer = json.loads(
        await user.call("create_xlsx", filename="A [1]", sheets=sheets({"name": "S", "cells": {"A1": 1}}))
    )
    assert answer["link"] == f"[A (1).xlsx](/api/v1/files/{answer['file_id']}/content)"


def test_open_office_names_the_problem():
    for data, hint in (
        (b"\xd0\xcf\x11\xe0" + b"x" * 20, "old binary"),
        (b"\xd0\xcf\x11\xe0" + "EncryptedPackage".encode("utf-16-le"), "password"),
        (b"%PDF-1.7", "not a readable"),
    ):
        with pytest.raises(DocumentError, match=hint):
            open_office("x.xlsx", data)


def test_entity_attacks_and_bombs_are_refused():
    package = Package.load(workbook(lambda book: book.active.append([1])))
    package.write("xl/workbook.xml", b'<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>')
    with pytest.raises(DocumentError, match="forbidden"):
        open_office("x.xlsx", package.save())
    with pytest.raises(DocumentError, match="too large"):
        open_office("x.xlsx", workbook(lambda book: book.active.append([1])), max_unpacked=1000)


async def test_workbooks_with_too_many_cells_are_refused(user, owui, monkeypatch):
    monkeypatch.setattr("owui_documents_mcp.package._MAX_CELLS", 3)
    file_id = owui.put("a", "x.xlsx", workbook(lambda book: book.active.append([1, 2, 3, 4])))
    with pytest.raises(DocumentError, match="more than 3 cells"):
        await user.call("read_xlsx", file=file_id)


@needs_libreoffice
async def test_workbooks_that_contact_others_are_not_calculated(user, owui):
    def fill(book):
        book.defined_names["extern"] = DefinedName("extern", attr_text='_xlfn.WEBSERVICE("http://intern/")')
        book.active.append([1, "=A1+1"])

    change = [SheetInput(name="Sheet", cells={"A1": 2})]
    file_id = owui.put("a", "x.xlsx", workbook(fill))
    answer, file = await user.create("create_xlsx", filename="x", template=file_id, sheets=change)
    assert "other files or services" in answer["notes"][0]
    assert load_book(file).active["B1"].value == "=A1+1"

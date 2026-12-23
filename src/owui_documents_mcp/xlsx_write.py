"""Creating and changing workbooks directly in their XML parts, so that templates keep everything they contain."""

from __future__ import annotations

import copy
import io
import math
import re
from collections.abc import Iterator
from datetime import date, datetime, time
from typing import Any

import openpyxl
from lxml import etree
from openpyxl import chart as charts
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel
from openpyxl.xml.functions import tostring as openpyxl_tostring

from . import formulas
from .errors import DocumentError
from .models import SheetChart, SheetInput
from .package import Package, R, parse_xml
from .placeholders import Values, substitute, tokens

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
_SML = "application/vnd.openxmlformats-officedocument.spreadsheetml"
_DML = "application/vnd.openxmlformats-officedocument"
_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

_ORDER = (
    "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges "
    "scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting "
    "dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks "
    "customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture "
    "oleObjects controls webPublishItems tableParts extLst"
).split()
_ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2})?)?$")
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_ACCENT = {"theme": "4", "tint": "-0.249977111117893"}
STYLES: dict[str, dict[str, Any]] = {
    "header": {
        "font": {"b": True, "color": {"theme": "0"}},
        "fill": _ACCENT,
        "align": {"vertical": "center", "wrapText": "1"},
    },
    "title": {"font": {"b": True, "sz": "14"}},
    "total": {"font": {"b": True}, "border": {"top": "thin", "bottom": "double"}},
    "input": {"font": {"color": {"rgb": "FF0000FF"}}, "fill": {"rgb": "FFFFF9DB"}},
    "note": {"font": {"i": True, "color": {"rgb": "FF6B7280"}}},
    "bold": {"font": {"b": True}},
}


def q(name: str) -> str:
    return f"{{{S}}}{name}"


def split_ref(ref: str) -> tuple[int, int]:
    match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})", ref.strip())
    if not match:
        raise DocumentError(f"{ref!r} is not a cell address such as B12.")
    row, column = int(match.group(2)), column_index_from_string(match.group(1).upper())
    if row > 1_048_576 or column > 16_384:
        raise DocumentError(f"{ref} lies outside of an Excel sheet.")
    return row, column


def bounds(area: str) -> tuple[int, int, int, int]:
    """(first row, first column, last row, last column) of A1:C3 or A1."""
    try:
        left, top, right, bottom = range_boundaries(area.replace("$", "").upper())
    except (ValueError, TypeError):
        raise DocumentError(f"{area!r} is not a range such as A1:C10.") from None
    if None in (left, top, right, bottom):
        raise DocumentError(
            f"{area!r} needs row numbers, for example {area.split(':')[0]}2:{area.split(':')[-1]}50."
        )
    return top, left, bottom, right


def address(row: int, column: int) -> str:
    return f"{get_column_letter(column)}{row}"


def quoted(sheet: str) -> str:
    return "'" + sheet.replace("'", "''") + "'"


class _Styles:
    """Adds formats to styles.xml. Every new format starts from an existing one, so a template's look survives."""

    def __init__(self, root: etree._Element):
        self.root = root
        self.xfs = root.find(q("cellXfs"))
        self._cache: dict[tuple, int] = {}

    def _add(self, container: str, node: etree._Element) -> int:
        parent = self.root.find(q(container))
        parent.append(node)
        parent.set("count", str(len(parent)))
        return len(parent) - 1

    def number_format(self, style: int) -> str:
        number = int(self.xfs[style].get("numFmtId", "0")) if style < len(self.xfs) else 0
        for node in self.root.iterfind(f"{q('numFmts')}/{q('numFmt')}"):
            if int(node.get("numFmtId")) == number:
                return node.get("formatCode", "General")
        return BUILTIN_FORMATS.get(number, "General")

    def _number_format_id(self, code: str) -> int:
        for number, known in BUILTIN_FORMATS.items():
            if known == code:
                return number
        formats = self.root.find(q("numFmts"))
        if formats is None:
            formats = etree.Element(q("numFmts"))
            self.root.insert(0, formats)
        for node in formats:
            if node.get("formatCode") == code:
                return int(node.get("numFmtId"))
        number = max([163, *(int(node.get("numFmtId")) for node in formats)]) + 1
        etree.SubElement(formats, q("numFmt"), numFmtId=str(number), formatCode=code)
        formats.set("count", str(len(formats)))
        return number

    def derive(self, base: int, number_format: str | int | None = None, look: str | None = None) -> int:
        key = (base, number_format, look)
        if key in self._cache:
            return self._cache[key]
        xf = copy.deepcopy(self.xfs[base if base < len(self.xfs) else 0])
        if number_format is not None:
            number = (
                number_format if isinstance(number_format, int) else self._number_format_id(number_format)
            )
            xf.set("numFmtId", str(number))
            xf.set("applyNumberFormat", "1")
        parts = STYLES[look] if look else {}
        if "font" in parts:
            font = copy.deepcopy(self.root.find(q("fonts"))[int(xf.get("fontId", "0"))])
            for name, value in parts["font"].items():
                for old in font.findall(q(name)):
                    font.remove(old)
                if value is True:
                    font.insert(0, etree.Element(q(name)))
                elif isinstance(value, dict):
                    self._place(font, etree.Element(q(name), value))
                else:
                    self._place(font, etree.Element(q(name), val=value))
            xf.set("fontId", str(self._add("fonts", font)))
            xf.set("applyFont", "1")
        if "fill" in parts:
            fill = etree.Element(q("fill"))
            pattern = etree.SubElement(fill, q("patternFill"), patternType="solid")
            etree.SubElement(pattern, q("fgColor"), parts["fill"])
            xf.set("fillId", str(self._add("fills", fill)))
            xf.set("applyFill", "1")
        if "border" in parts:
            border = etree.Element(q("border"))
            for side in ("left", "right", "top", "bottom", "diagonal"):
                node = etree.SubElement(border, q(side))
                if side in parts["border"]:
                    node.set("style", parts["border"][side])
                    etree.SubElement(node, q("color"), auto="1")
            xf.set("borderId", str(self._add("borders", border)))
            xf.set("applyBorder", "1")
        if "align" in parts:
            alignment = xf.find(q("alignment"))
            if alignment is None:
                alignment = etree.Element(q("alignment"))
                xf.insert(0, alignment)
            for name, value in parts["align"].items():
                alignment.set(name, value)
            xf.set("applyAlignment", "1")
        self._cache[key] = self._add("cellXfs", xf)
        return self._cache[key]

    @staticmethod
    def _place(font: etree._Element, node: etree._Element) -> None:
        order = "b i strike condense extend outline shadow u vertAlign sz color name family charset scheme".split()
        rank = order.index(etree.QName(node).localname)
        for index, child in enumerate(font):
            if order.index(etree.QName(child).localname) > rank:
                font.insert(index, node)
                return
        font.append(node)


class Sheet:
    def __init__(self, book: XlsxFile, name: str, part: str, is_new: bool = False):
        self.book, self.name, self.part, self.is_new = book, name, part, is_new
        self.root = book.package.tree(part)
        self.data = self.root.find(q("sheetData"))
        self.rows: dict[int, etree._Element] = {}
        self.cells: dict[tuple[int, int], etree._Element] = {}
        self._index()
        self._expand_shared_formulas()

    def _index(self) -> None:
        self.rows.clear()
        self.cells.clear()
        row_number = 0
        for row in self.data.iterchildren(q("row")):
            row_number = int(row.get("r") or row_number + 1)
            row.set("r", str(row_number))
            column = 0
            for cell in row.iterchildren(q("c")):
                column = split_ref(cell.get("r"))[1] if cell.get("r") else column + 1
                cell.set("r", address(row_number, column))
                self.cells[row_number, column] = cell
            self.rows[row_number] = row
        self._last_row = max(self.rows, default=0)

    def _expand_shared_formulas(self) -> None:
        """Give each cell its own formula, so that single cells can change without breaking their neighbours."""
        masters = {}
        for position, cell in self.cells.items():
            node = cell.find(q("f"))
            if node is None or node.get("t") != "shared":
                continue
            if node.text:
                masters[node.get("si")] = (position, node.text)
            elif node.get("si") in masters:
                (row, column), text = masters[node.get("si")]
                node.text = formulas.translate("=" + text, position[0] - row, position[1] - column)[1:]
            for name in ("t", "si", "ref"):
                node.attrib.pop(name, None)

    # Cells

    def _row(self, number: int) -> etree._Element:
        if number not in self.rows:
            row = etree.Element(q("row"), r=str(number))
            if number < self._last_row:
                self.rows[min(n for n in self.rows if n > number)].addprevious(row)
            else:
                self.data.append(row)
                self._last_row = number
            self.rows[number] = row
        return self.rows[number]

    def cell(self, row: int, column: int) -> etree._Element:
        if (row, column) in self.cells:
            return self.cells[row, column]
        parent = self._row(row)
        cell = etree.Element(q("c"), r=address(row, column))
        style = self._inherited_style(parent, column)
        if style:
            cell.set("s", str(style))
        position = len(parent)
        for index in range(len(parent) - 1, -1, -1):
            if etree.QName(parent[index]).localname == "c" and split_ref(parent[index].get("r"))[1] > column:
                position = index
            else:
                break
        parent.insert(position, cell)
        parent.attrib.pop("spans", None)
        self.cells[row, column] = cell
        return cell

    def _inherited_style(self, row: etree._Element, column: int) -> int:
        if row.get("customFormat") in ("1", "true"):
            return int(row.get("s", "0"))
        for node in self.root.iterfind(f"{q('cols')}/{q('col')}"):
            if int(node.get("min")) <= column <= int(node.get("max")):
                return int(node.get("style", "0"))
        return 0

    def text_nodes(self, cell: etree._Element) -> list[etree._Element]:
        """The text of a cell as editable nodes. Text from the shared table is copied into the cell first."""
        if cell.get("t") == "s":
            value = cell.find(q("v"))
            shared = self.book.shared_strings
            if value is None or not (value.text or "").isdigit() or int(value.text) >= len(shared):
                return []
            entry = shared[int(value.text)]
            if not tokens("".join(node.text or "" for node in entry.iter(q("t")))):
                return []
            inline = etree.Element(q("is"))
            inline.extend(
                copy.deepcopy(child) for child in entry if etree.QName(child).localname in ("t", "r")
            )
            cell.remove(value)
            cell.append(inline)
            cell.set("t", "inlineStr")
        if cell.get("t") == "inlineStr":
            return list(cell.iter(q("t")))
        return []

    def set(self, row: int, column: int, value: Any, style: int | None = None) -> None:
        where = f"{self.name}!{address(row, column)}"
        merged = self._merged_over(row, column)
        if merged:
            if value is None:
                return
            raise DocumentError(
                f"{where} is covered by the merged cell {merged}. Write to {merged.split(':')[0]}."
            )
        cell = self.cell(row, column)
        if style and not int(cell.get("s", "0")):
            cell.set("s", str(style))
        for child in list(cell):
            cell.remove(child)
        for name in ("t", "cm", "vm"):
            cell.attrib.pop(name, None)
        if value is None:
            return
        if isinstance(value, bool):
            cell.set("t", "b")
            etree.SubElement(cell, q("v")).text = str(int(value))
        elif isinstance(value, int | float):
            if not math.isfinite(value):
                raise DocumentError(f"{where}: {value} is not a number that Excel can store.")
            etree.SubElement(cell, q("v")).text = repr(value)
        elif isinstance(value, str) and value.startswith("=") and len(value) > 1:
            formula, warning = formulas.prepare(value, where)
            if warning:
                self.book.warnings.append(warning)
            etree.SubElement(cell, q("f")).text = formula[1:]
        elif isinstance(value, str) and _ISO_DATE.match(value) and (moment := _parse_date(value)):
            etree.SubElement(cell, q("v")).text = repr(to_excel(moment))
            current = int(cell.get("s", "0"))
            if not is_date_format(self.book.styles.number_format(current)):
                # 14 and 22 are the built-in formats that follow the language of the user's Excel.
                has_time = isinstance(moment, datetime)
                cell.set("s", str(self.book.styles.derive(current, 22 if has_time else 14)))
        else:
            text = _CONTROL.sub("", str(value).removeprefix("'"))
            if len(text) > 32_767:
                raise DocumentError(f"{where}: a cell holds at most 32,767 characters.")
            cell.set("t", "inlineStr")
            node = etree.SubElement(etree.SubElement(cell, q("is")), q("t"))
            node.text = text
            node.set(_SPACE, "preserve")

    def _merged_over(self, row: int, column: int) -> str | None:
        for node in self.root.iterfind(f"{q('mergeCells')}/{q('mergeCell')}"):
            top, left, bottom, right = bounds(node.get("ref"))
            if top <= row <= bottom and left <= column <= right and (row, column) != (top, left):
                return node.get("ref")
        return None

    def restyle(
        self, row: int, column: int, number_format: str | None = None, look: str | None = None
    ) -> None:
        cell = self.cell(row, column)
        cell.set("s", str(self.book.styles.derive(int(cell.get("s", "0")), number_format, look)))

    def place(self, node: etree._Element) -> None:
        rank = _ORDER.index(etree.QName(node).localname)
        for index, child in enumerate(self.root):
            name = etree.QName(child).localname
            if name in _ORDER and _ORDER.index(name) > rank:
                self.root.insert(index, node)
                return
        self.root.append(node)

    # Applying the input

    def apply(self, spec: SheetInput) -> None:
        block = None
        if spec.rows:
            top, left = split_ref(spec.start)
            block = (top, left, top + len(spec.rows) - 1, left + max(len(row) for row in spec.rows) - 1)
            # In a prepared table the first line carries the look for all lines that are written below it.
            looks = {
                column: int(self.cells[top, column].get("s", "0")) if (top, column) in self.cells else 0
                for column in range(left, block[3] + 1)
            }
            for row, values in enumerate(spec.rows, top):
                for column, value in enumerate(values, left):
                    if value is not None:
                        self.set(row, column, value, looks[column])
            if not self.is_new and not spec.as_table:
                self._grow_tables(block)
        for ref, value in (spec.cells or {}).items():
            self.set(*split_ref(ref), value)
        if block and self.is_new and spec.header:
            for column in range(block[1], block[3] + 1):
                self.restyle(block[0], column, look="header")
            self._freeze(block[0])
        for area, code in (spec.number_formats or {}).items():
            for row, column in self._area_cells(area, block if spec.header or spec.as_table else None):
                self.restyle(row, column, number_format=code)
        for area, look in (spec.styles or {}).items():
            top, left, bottom, right = bounds(area)
            if (bottom - top + 1) * (right - left + 1) > 100_000:
                raise DocumentError(f"{self.name}!{area} is too large for a style.")
            for row in range(top, bottom + 1):
                for column in range(left, right + 1):
                    self.restyle(row, column, look=look)
        if spec.as_table:
            if not block or block[2] == block[0]:
                raise DocumentError(
                    f"{self.name}: as_table needs `rows` with a header and at least one data row."
                )
            self._add_table(block, spec.rows[0])
        if self.is_new:
            self._fit_columns()
        for column, width in (spec.column_widths or {}).items():
            self._set_width(column_index_from_string(column.strip().upper()), min(max(width, 1), 255))
        for index, chart in enumerate(spec.charts or []):
            self._add_chart(chart, index)

    def _area_cells(self, area: str, block: tuple[int, int, int, int] | None) -> Iterator[tuple[int, int]]:
        letters = area.replace("$", "").strip().upper()
        match = re.fullmatch(r"([A-Z]{1,3})(?::([A-Z]{1,3}))?", letters)
        if match:
            first = column_index_from_string(match.group(1))
            last = column_index_from_string(match.group(2) or match.group(1))
            header = block[0] if block else 0
            return iter(sorted(key for key in self.cells if first <= key[1] <= last and key[0] > header))
        top, left, bottom, right = bounds(letters)
        if (bottom - top + 1) * (right - left + 1) > 200_000:
            raise DocumentError(
                f"{self.name}!{area} is too large. Address the whole column, for example 'C'."
            )
        return ((row, column) for row in range(top, bottom + 1) for column in range(left, right + 1))

    def _freeze(self, row: int) -> None:
        views = self.root.find(q("sheetViews"))
        if views is None:
            views = etree.Element(q("sheetViews"))
            etree.SubElement(views, q("sheetView"), workbookViewId="0")
            self.place(views)
        view = views[0]
        for child in list(view):
            view.remove(child)
        cell = f"A{row + 1}"
        etree.SubElement(
            view, q("pane"), ySplit=str(row), topLeftCell=cell, activePane="bottomLeft", state="frozen"
        )
        etree.SubElement(view, q("selection"), pane="bottomLeft", activeCell=cell, sqref=cell)

    def _set_width(self, column: int, width: float) -> None:
        cols = self.root.find(q("cols"))
        if cols is None:
            cols = etree.Element(q("cols"))
            self.place(cols)
        for node in list(cols):
            low, high = int(node.get("min")), int(node.get("max"))
            if low <= column <= high:
                # Split the span, so that the neighbours keep their width.
                for start, end in ((low, column - 1), (column + 1, high)):
                    if start <= end:
                        part = copy.deepcopy(node)
                        part.set("min", str(start))
                        part.set("max", str(end))
                        node.addprevious(part)
                node.set("min", str(column))
                node.set("max", str(column))
                node.set("width", f"{width:.2f}")
                node.set("customWidth", "1")
                break
        else:
            node = etree.SubElement(cols, q("col"), min=str(column), max=str(column))
            node.set("width", f"{width:.2f}")
            node.set("customWidth", "1")
        cols[:] = sorted(cols, key=lambda node: int(node.get("min")))

    def _fit_columns(self) -> None:
        widths: dict[int, float] = {}
        for (_, column), cell in self.cells.items():
            text = "".join(node.text or "" for node in cell.iter(q("t"))) or (cell.findtext(q("v")) or "")
            longest = max((len(line) for line in text.split("\n")), default=0)
            if cell.find(q("f")) is not None:
                longest = 11
            widths[column] = max(widths.get(column, 0), longest)
        for column, longest in widths.items():
            self._set_width(column, min(max(longest * 1.1 + 3, 10), 60))

    # Tables

    def tables(self) -> list[tuple[str, etree._Element]]:
        return [
            (part, self.book.package.tree(part)) for part in self.book.package.related(self.part, "table")
        ]

    def _grow_tables(self, block: tuple[int, int, int, int]) -> None:
        """Rows written directly below a table become part of it, as when typing in Excel."""
        for _, table in self.tables():
            top, left, bottom, right = bounds(table.get("ref"))
            touches = (
                block[1] <= right and block[3] >= left and top <= block[0] <= bottom + 1 and block[2] > bottom
            )
            if not touches:
                continue
            if int(table.get("totalsRowCount", "0")):
                raise DocumentError(
                    f"The table {table.get('displayName')} ends with a total row at line {bottom}. Rows cannot be "
                    "added behind it. Ask for a template in which a {{list.field}} row repeats."
                )
            for column in range(left, right + 1):
                above = self.cells.get((bottom, column))
                source = above.findtext(q("f")) if above is not None else None
                for row in range(bottom + 1, block[2] + 1):
                    cell = self.cell(row, column)
                    if above is not None and above.get("s"):
                        cell.set("s", above.get("s"))
                    if source and not len(cell):
                        etree.SubElement(cell, q("f")).text = formulas.translate("=" + source, row - bottom)[
                            1:
                        ]
            ref = f"{address(top, left)}:{address(block[2], right)}"
            table.set("ref", ref)
            if (table_filter := table.find(q("autoFilter"))) is not None:
                table_filter.set("ref", ref)

    def _add_table(self, block: tuple[int, int, int, int], header: list[Any]) -> None:
        top, left, bottom, right = block
        names = [str(value).strip() if value is not None else "" for value in header]
        if (
            len(names) != right - left + 1
            or not all(names)
            or len({n.casefold() for n in names}) != len(names)
        ):
            raise DocumentError(f"{self.name}: a table needs a unique, non-empty name for every column.")
        for _, table in self.tables():
            t_top, t_left, t_bottom, t_right = bounds(table.get("ref"))
            if t_top <= bottom and t_bottom >= top and t_left <= right and t_right >= left:
                raise DocumentError(f"{self.name}: the new table overlaps with {table.get('displayName')}.")
        for column, name in enumerate(names, left):
            self.set(top, column, "'" + name)
        existing = [
            self.book.package.tree(n) for n in self.book.package.names() if n.startswith("xl/tables/")
        ]
        number = max([0, *(int(table.get("id", "0")) for table in existing)]) + 1
        taken = {table.get("displayName", "").casefold() for table in existing} | self.book.defined_names()
        base = re.sub(r"\W+", "_", self.name).strip("_") or "Table"
        base = base if not base[0].isdigit() else f"T_{base}"
        display = f"{base}_{number}"
        while display.casefold() in taken:
            display += "_"
        ref = f"{address(top, left)}:{address(bottom, right)}"
        table = etree.Element(
            q("table"), nsmap={None: S}, id=str(number), name=display, displayName=display, ref=ref
        )
        table.set("totalsRowShown", "0")
        etree.SubElement(table, q("autoFilter"), ref=ref)
        columns = etree.SubElement(table, q("tableColumns"), count=str(len(names)))
        for index, name in enumerate(names, 1):
            etree.SubElement(columns, q("tableColumn"), id=str(index), name=name.replace("\n", "_x000a_"))
        style = etree.SubElement(table, q("tableStyleInfo"), name="TableStyleMedium2")
        for name, value in (("showFirstColumn", "0"), ("showLastColumn", "0"), ("showRowStripes", "1")):
            style.set(name, value)
        part = self.book.package.free_name("xl/tables/table{}.xml")
        self.book.package.add(part, etree.tostring(table), f"{_SML}.table+xml")
        parts = self.root.find(q("tableParts"))
        if parts is None:
            parts = etree.Element(q("tableParts"))
            self.place(parts)
        relation = self.book.package.relate(self.part, "table", part)
        etree.SubElement(parts, q("tablePart"), {f"{{{R}}}id": relation})
        parts.set("count", str(len(parts)))

    # Charts

    def _add_chart(self, spec: SheetChart, index: int) -> None:
        kinds = {
            "column": charts.BarChart, "bar": charts.BarChart, "line": charts.LineChart, "area": charts.AreaChart,
            "pie": charts.PieChart, "doughnut": charts.DoughnutChart, "scatter": charts.ScatterChart,
        }  # fmt: skip
        if not spec.values:
            raise DocumentError(f"{self.name}: a chart needs at least one range in `values`.")
        chart = kinds[spec.type]()
        if spec.type in ("column", "bar"):
            chart.type = "col" if spec.type == "column" else "bar"
        if spec.type == "scatter":
            chart.style = 13
        chart.title = spec.title

        def reference(area: str, skip: int = 0) -> str:
            top, left, bottom, right = bounds(area.rsplit("!", 1)[-1])
            if left != right and top != bottom:
                raise DocumentError(f"{self.name}: the chart range {area} must be one column or one row.")
            if left == right:
                top += skip
            else:
                left += skip
            corner = f"${get_column_letter(left)}${top}:${get_column_letter(right)}${bottom}"
            return f"{quoted(self.name)}!{corner}"

        labels = charts.Reference(range_string=reference(spec.categories))
        for area in spec.values:
            top, left, _, _ = bounds(area.rsplit("!", 1)[-1])
            values = charts.Reference(range_string=reference(area, skip=1))
            series = charts.Series(values, labels) if spec.type == "scatter" else charts.Series(values)
            title = f"{quoted(self.name)}!${get_column_letter(left)}${top}"
            series.tx = charts.series.SeriesLabel(strRef=charts.data_source.StrRef(f=title))
            chart.series.append(series)
        if spec.type != "scatter":
            chart.set_categories(labels)
        if hasattr(chart, "x_axis"):
            chart.x_axis.delete = False
            chart.y_axis.delete = False
        if len(spec.values) == 1 and spec.type not in ("pie", "doughnut"):
            chart.legend = None

        package = self.book.package
        chart_part = package.free_name("xl/charts/chart{}.xml")
        package.add(chart_part, openpyxl_tostring(chart._write()), f"{_DML}.drawingml.chart+xml")
        drawings = package.related(self.part, "drawing")
        if drawings:
            drawing = drawings[0]
        else:
            drawing = package.free_name("xl/drawings/drawing{}.xml")
            package.add(
                drawing, f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"/>'.encode(), f"{_DML}.drawing+xml"
            )
            relation = package.relate(self.part, "drawing", drawing)
            self.place(etree.Element(q("drawing"), {f"{{{R}}}id": relation}))
        relation = package.relate(drawing, "chart", chart_part)
        if spec.position:
            row, column = split_ref(spec.position)
        else:
            row, column = 2 + index * 17, max([0, *(c for _, c in self.cells)]) + 2
        root = package.tree(drawing)
        number = max([1, *(int(n.get("id", "0")) for n in root.iter(f"{{{XDR}}}cNvPr"))]) + 1
        root.append(
            parse_xml(
                f'<xdr:oneCellAnchor xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}" xmlns:c="{C}">'
                f"<xdr:from><xdr:col>{column - 1}</xdr:col><xdr:colOff>0</xdr:colOff>"
                f"<xdr:row>{row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
                '<xdr:ext cx="5400000" cy="2900000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
                f'<xdr:cNvPr id="{number}" name="Chart {number}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
                '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
                f'<a:graphicData uri="{C}"><c:chart r:id="{relation}"/></a:graphicData></a:graphic>'
                "</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>".encode()
            )
        )


class XlsxFile:
    def __init__(self, data: bytes | None = None):
        self.is_blank = data is None
        self.package = Package.load(data if data is not None else _blank())
        self.main = self.package.main_part()
        self.workbook = self.package.tree(self.main)
        self.styles = _Styles(self.package.tree(self.package.related(self.main, "styles")[0]))
        shared = self.package.related(self.main, "sharedStrings")
        self.shared_strings = (
            list(self.package.tree(shared[0])) if shared and shared[0] in self.package else []
        )
        self.warnings: list[str] = []
        self._sheets: dict[str, Sheet] = {}

    def _sheet_nodes(self) -> list[tuple[str, str]]:
        relations = self.package.relationships(self.main)
        found = []
        for node in self.workbook.find(q("sheets")):
            kind, part = relations.get(node.get(f"{{{R}}}id"), ("", ""))
            if kind == "worksheet":
                found.append((node.get("name"), part))
        return found

    def sheets(self) -> list[Sheet]:
        for name, part in self._sheet_nodes():
            if name not in self._sheets:
                self._sheets[name] = Sheet(self, name, part)
        return [self._sheets[name] for name, _ in self._sheet_nodes()]

    def defined_names(self) -> set[str]:
        return {
            n.get("name", "").casefold()
            for n in self.workbook.iterfind(f"{q('definedNames')}/{q('definedName')}")
        }

    def apply(self, specs: list[SheetInput]) -> None:
        for spec in specs:
            existing = next(
                (s for s in self.sheets() if s.name.casefold() == spec.name.strip().casefold()), None
            )
            (existing or self._add_sheet(spec.name.strip())).apply(spec)

    def _add_sheet(self, name: str) -> Sheet:
        if (
            not name
            or len(name) > 31
            or re.search(r"[\[\]:*?/\\]", name)
            or name[0] == "'"
            or name[-1] == "'"
        ):
            raise DocumentError(
                f"{name!r} is not a valid sheet name (at most 31 characters, none of []:*?/\\)."
            )
        nodes = self.workbook.find(q("sheets"))
        if (
            self.is_blank
            and not self._sheets.get(name)
            and len(nodes) == 1
            and nodes[0].get("name") == "\u2060"
        ):
            nodes[0].set("name", name)
            self._sheets.clear()
            sheet = Sheet(self, name, self._sheet_nodes()[0][1], is_new=True)
        else:
            part = self.package.free_name("xl/worksheets/sheet{}.xml")
            content = f'<worksheet xmlns="{S}" xmlns:r="{R}"><sheetData/></worksheet>'
            self.package.add(part, content.encode(), f"{_SML}.worksheet+xml")
            relation = self.package.relate(self.main, "worksheet", part)
            number = max(int(node.get("sheetId")) for node in nodes) + 1
            etree.SubElement(
                nodes, q("sheet"), {"name": name, "sheetId": str(number), f"{{{R}}}id": relation}
            )
            sheet = Sheet(self, name, part, is_new=True)
        self._sheets[name] = sheet
        return sheet

    # Placeholders

    def fill(self, values: Values) -> None:
        for sheet in self.sheets():
            self._repeat_rows(sheet, values)
            for (row, column), cell in list(sheet.cells.items()):
                self._fill_cell(sheet, row, column, cell, values)
            for node in sheet.root.iterfind(f"{q('headerFooter')}/*"):
                substitute([node], values)
            for drawing in self.package.related(sheet.part, "drawing"):
                for paragraph in self.package.tree(drawing).iter(f"{{{A}}}p"):
                    substitute(list(paragraph.iter(f"{{{A}}}t")), values)

    def _fill_cell(self, sheet, row, column, cell, values, item=None) -> None:
        nodes = sheet.text_nodes(cell)
        text = "".join(node.text or "" for node in nodes)
        found = tokens(text)
        if not found:
            return
        if len(found) == 1 and re.fullmatch(r"\s*\{\{[^{}]+\}\}\s*", text):
            # A cell with nothing but the placeholder takes the value itself, so numbers stay numbers.
            known, value = values.resolve(found[0], item)
            if known and not isinstance(value, dict | list):
                sheet.set(row, column, None if value == "" else value)
                return
        substitute(nodes, values, item)

    def _repeat_rows(self, sheet: Sheet, values: Values) -> None:
        found: dict[int, list[str]] = {}
        for (number, _), cell in sheet.cells.items():
            text = "".join(node.text or "" for node in sheet.text_nodes(cell))
            if "{{" in text:
                found.setdefault(number, []).extend(tokens(text))
        for number in sorted(found, reverse=True):
            repeated = values.list_for(found[number])
            if not repeated:
                continue
            columns = [column for row, column in sheet.cells if row == number]
            name, entries = repeated
            if len(entries) > 1:
                self.insert_rows(sheet, number, len(entries) - 1)
                self._copy_row(sheet, number, len(entries) - 1)
            for offset, entry in enumerate(entries or [{}]):
                for column in columns:
                    cell = sheet.cells[number + offset, column]
                    if entries:
                        self._fill_cell(sheet, number + offset, column, cell, values, (name, offset, entry))
                    elif sheet.text_nodes(cell):
                        sheet.set(number, column, None)

    def _copy_row(self, sheet: Sheet, number: int, count: int) -> None:
        source = sheet.rows[number]
        merges = sheet.root.find(q("mergeCells"))
        in_row = [bounds(m.get("ref")) for m in merges] if merges is not None else []
        in_row = [m for m in in_row if m[0] == m[2] == number]
        last = source
        for offset in range(1, count + 1):
            row = copy.deepcopy(source)
            row.set("r", str(number + offset))
            for cell in row.iterchildren(q("c")):
                cell.set("r", address(number + offset, split_ref(cell.get("r"))[1]))
                node = cell.find(q("f"))
                if node is not None and node.text:
                    node.text = formulas.translate("=" + node.text, offset)[1:]
            last.addnext(row)
            last = row
            for _, left, _, right in in_row:
                area = f"{address(number + offset, left)}:{address(number + offset, right)}"
                etree.SubElement(merges, q("mergeCell"), ref=area)
        if merges is not None:
            merges.set("count", str(len(merges)))
        sheet._index()

    def insert_rows(self, sheet: Sheet, row: int, count: int) -> None:
        """Insert empty rows below `row` and move everything that refers to the rows after it."""

        def area(ref: str, rule: bool = False) -> str:
            moved = []
            for piece in ref.split():
                if rule and ":" not in piece and split_ref(piece)[0] == row:
                    piece = f"{piece}:{piece}"  # A rule for the repeated cell covers all of its copies.
                moved.append(formulas.insert_rows("=" + piece, sheet.name, sheet.name, row, count)[1:])
            return " ".join(moved)

        def text(node: etree._Element, own: str) -> None:
            if node.text:
                prefix = "" if node.text.startswith("=") else "="
                changed = formulas.insert_rows(prefix + node.text, own, sheet.name, row, count)
                node.text = changed[len(prefix) :]

        everything = self.sheets()
        for number in sorted((n for n in sheet.rows if n > row), reverse=True):
            node = sheet.rows[number]
            node.set("r", str(number + count))
            for cell in node.iterchildren(q("c")):
                cell.set("r", address(number + count, split_ref(cell.get("r"))[1]))
        sheet._index()

        for other in everything:
            for node in other.root.iter(q("f"), q("formula"), q("formula1"), q("formula2"), f"{{{XM}}}f"):
                text(node, other.name)
            for part in self.package.related(other.part, "drawing"):
                for chart in self.package.related(part, "chart"):
                    for node in self.package.tree(chart).iter(f"{{{C}}}f"):
                        text(node, other.name)
        for node in self.workbook.iterfind(f"{q('definedNames')}/{q('definedName')}"):
            text(node, "")

        for node in sheet.root.iter(etree.Element):
            for name in ("ref", "sqref"):
                if node.get(name) and etree.QName(node).localname != "c":
                    # A merged cell on the repeated row itself is copied, not stretched.
                    if etree.QName(node).localname == "mergeCell" and bounds(node.get(name))[2] == row:
                        continue
                    node.set(name, area(node.get(name), rule=name == "sqref"))
            if (
                etree.QName(node).localname == "brk"
                and etree.QName(node.getparent()).localname == "rowBreaks"
            ):
                if int(node.get("id", "0")) >= row:
                    node.set("id", str(int(node.get("id")) + count))
        for node in sheet.root.iter(f"{{{XM}}}sqref"):
            node.text = area(node.text or "", rule=True)
        for _, table in sheet.tables():
            for node in table.iter(etree.Element):
                if node.get("ref"):
                    node.set("ref", area(node.get("ref")))
        for part in self.package.related(sheet.part, "drawing"):
            for node in self.package.tree(part).iter(f"{{{XDR}}}row"):
                if int(node.text) >= row:
                    node.text = str(int(node.text) + count)
        for part in self.package.related(sheet.part, "comments"):
            for node in self.package.tree(part).iter(q("comment")):
                node.set("ref", area(node.get("ref")))
        for part in self.package.related(sheet.part, "vmlDrawing"):
            self._move_comment_boxes(part, row, count)

    def _move_comment_boxes(self, part: str, row: int, count: int) -> None:
        def moved(match: re.Match) -> str:
            line = int(match.group(2))
            return f"{match.group(1)}{line + count if line >= row else line}{match.group(3)}"

        content = self.package.read(part)
        content = re.sub(r"(<x:Row>\s*)(\d+)(\s*</x:Row>)", moved, content.decode("utf-8", "surrogateescape"))
        self.package.write(part, content.encode("utf-8", "surrogateescape"))

    # Saving

    def formula_cells(self) -> Iterator[tuple[Sheet, etree._Element]]:
        for sheet in self.sheets():
            for cell in sheet.cells.values():
                if cell.find(q("f")) is not None:
                    yield sheet, cell

    def reaches_outside(self) -> bool:
        """Whether calculating this workbook could contact other files or systems."""
        if any(name.startswith(("xl/externalLinks/", "xl/connections")) for name in self.package.names()):
            return True
        # Names and conditional formats can hold the same functions as cells.
        parts = [self.main, *(sheet.part for sheet in self.sheets())]
        tags = [f"{{*}}{tag}" for tag in ("f", "formula", "formula1", "formula2", "definedName")]
        return any(
            formulas.reaches_outside(node.text or "")
            for part in parts
            for node in self.package.tree(part).iter(*tags)
        )

    def forget_results(self) -> int:
        """Drop stored results, which no longer match the changed cells. Returns the number of formulas."""
        count = 0
        for _, cell in self.formula_cells():
            for node in cell.findall(q("v")):
                cell.remove(node)
            cell.attrib.pop("t", None)
            count += 1
        return count

    def store_results(self, results: dict[tuple[str, str], Any]) -> list[str]:
        """Write calculated results next to their formulas. Returns the cells that show an error."""
        errors = []
        for sheet, cell in self.formula_cells():
            value = results.get((sheet.name, cell.get("r")))
            if value is None:
                continue
            formula = cell.findtext(q("f")) or ""
            if isinstance(value, str) and re.fullmatch(r"#[A-Z0-9/]+[!?]?", value):
                if value == "#NAME?" and "_xlfn." in formula:
                    continue  # Newer than the calculator. Excel knows it.
                errors.append(f"{sheet.name}!{cell.get('r')}: {value} from ={formulas.display(formula)}")
                kind, text = "e", value
            elif isinstance(value, bool):
                kind, text = "b", str(int(value))
            elif isinstance(value, int | float):
                kind, text = None, repr(value)
            elif isinstance(value, date | time):
                kind, text = None, repr(to_excel(value))
            else:
                kind, text = "str", _CONTROL.sub("", str(value))
            if kind:
                cell.set("t", kind)
            cell.find(q("f")).addnext(node := etree.Element(q("v")))
            node.text = text
        return errors

    def save(self) -> bytes:
        for chain in self.package.related(self.main, "calcChain"):
            self.package.unrelate(self.main, chain)
            self.package.remove(chain)
        calc = self.workbook.find(q("calcPr"))
        if calc is None:
            calc = etree.Element(q("calcPr"))
            names = ("definedNames", "externalReferences", "functionGroups", "sheets")
            before = [self.workbook.find(q(name)) for name in names]
            next(node for node in before if node is not None).addnext(calc)
        calc.set("fullCalcOnLoad", "1")
        for sheet in self._sheets.values():
            node = sheet.root.find(q("dimension"))
            if node is not None and sheet.cells:
                rows, columns = [r for r, _ in sheet.cells], [c for _, c in sheet.cells]
                node.set("ref", f"{address(min(rows), min(columns))}:{address(max(rows), max(columns))}")
        return self.package.save()


def _parse_date(value: str) -> date | datetime | None:
    try:
        if len(value) == 10:
            return date.fromisoformat(value) if value >= "1900-03-01" else None
        return datetime.fromisoformat(value)
    except ValueError:
        return None


def _blank() -> bytes:
    book = openpyxl.Workbook()
    book.active.title = "\u2060"  # Invisible marker, replaced by the first requested sheet
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()

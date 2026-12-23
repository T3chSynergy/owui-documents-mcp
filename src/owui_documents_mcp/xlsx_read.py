"""Showing workbooks to a model: structure, values, formulas, formats and everything attached to cells."""

from __future__ import annotations

import io
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Any

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from . import formulas
from .errors import DocumentError
from .package import OfficeFile, Package
from .placeholders import tokens
from .xlsx_write import bounds

_MAX_GROUPS = 60
_LISTED = 20


@dataclass
class Book:
    file: OfficeFile
    formulas: openpyxl.Workbook
    values: openpyxl.Workbook

    @classmethod
    def load(cls, file: OfficeFile) -> Book:
        try:
            book = openpyxl.load_workbook(io.BytesIO(file.data), rich_text=False)
            package = Package.load(file.data)
            has_formulas = any(package.count(tag) for tag in (b"<f>", b"<f ", b"<f/>"))
            results = openpyxl.load_workbook(io.BytesIO(file.data), data_only=True) if has_formulas else book
            return cls(file, book, results)
        except DocumentError:
            raise
        except Exception as error:
            raise DocumentError(f"{file.name} cannot be read as a workbook: {error}") from error

    def sheet(self, name: str | None) -> Worksheet:
        sheets = self.formulas.worksheets
        if not sheets:
            raise DocumentError("The workbook has no worksheets.")
        if not name:
            return sheets[0]
        for sheet in sheets:
            if sheet.title.casefold() == name.strip().casefold():
                return sheet
        raise DocumentError(f"There is no sheet {name!r}. Sheets: {', '.join(s.title for s in sheets)}")


def _formula(value: Any) -> str | None:
    if isinstance(value, ArrayFormula):
        return f"{formulas.display(str(value.text))} [array formula over {value.ref}]"
    if isinstance(value, DataTableFormula):
        return f"[what-if data table over {value.ref}]"
    if isinstance(value, str) and value.startswith("="):
        return formulas.display(value)
    return None


def _show(value: Any) -> str:
    if value is None:
        return "(empty)"
    if isinstance(value, bool):
        return str(value).upper()
    if isinstance(value, datetime):
        return value.date().isoformat() if value.time() == time() else value.isoformat(" ", "seconds")
    if isinstance(value, date | time):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if isinstance(value, str):
        return '"' + value.replace("\n", "\\n") + '"'
    if isinstance(value, float):
        return f"{value:.12g}"
    return str(value)


def _used(sheet: Worksheet) -> tuple[int, int, int, int] | None:
    """The area that holds content. The stored dimension often includes thousands of merely formatted cells."""
    filled = [key for key, cell in sheet._cells.items() if cell.value is not None]
    if not filled:
        return None
    rows, columns = [row for row, _ in filled], [column for _, column in filled]
    return min(rows), min(columns), max(rows), max(columns)


def _area(area: tuple[int, int, int, int]) -> str:
    top, left, bottom, right = area
    first, last = f"{get_column_letter(left)}{top}", f"{get_column_letter(right)}{bottom}"
    return first if first == last else f"{first}:{last}"


def _limited(items: list[str], what: str) -> str:
    text = "; ".join(items[:_LISTED])
    return text + (f"; and {len(items) - _LISTED} more {what}" if len(items) > _LISTED else "")


def _formula_groups(sheet: Worksheet) -> list[str]:
    """Formulas, with filled-down copies shown once: 'D2:D200: =B2*C2'."""
    by_column: dict[int, list[tuple[int, str, str]]] = defaultdict(list)
    for (row, column), cell in sorted(sheet._cells.items()):
        text = _formula(cell.value)
        if text:
            by_column[column].append((row, text, formulas.pattern(text, row, column)))
    runs: list[list] = []  # [top, bottom, left, right, pattern, text]
    for column, entries in sorted(by_column.items()):
        for row, text, key in entries:
            last = runs[-1] if runs else None
            if last and last[2] == column and last[4] == key and last[1] == row - 1:
                last[1] = row
            else:
                runs.append([row, row, column, column, key, text])
    merged: list[list] = []
    open_runs: dict[tuple, list] = {}
    for run in runs:
        key = (run[0], run[1], run[4])
        neighbour = open_runs.get(key)
        if neighbour and neighbour[3] == run[2] - 1:
            neighbour[3] = run[3]
        else:
            merged.append(run)
            open_runs[key] = run
    merged.sort(key=lambda run: (run[0], run[2]))
    lines = [f"  {_area((r[0], r[2], r[1], r[3]))}: {r[5]}" for r in merged[:_MAX_GROUPS]]
    if len(merged) > _MAX_GROUPS:
        lines.append(f"  and {len(merged) - _MAX_GROUPS} more, see read_xlsx")
    return lines


def _reference(source: Any) -> str:
    for kind in ("numRef", "strRef", "multiLvlStrRef"):
        reference = getattr(source, kind, None)
        if reference is not None:
            return reference.f
    return "?"


def _chart_title(chart: Any) -> str:
    rich = getattr(getattr(chart.title, "tx", None), "rich", None)
    if rich is None:
        return ""
    return "".join(run.t or "" for paragraph in rich.p for run in (paragraph.r or []))


def _describe_chart(chart: Any) -> str:
    kind = type(chart).__name__.replace("Chart", "").lower()
    if kind == "bar":
        kind = "column" if chart.type == "col" else "bar"
    parts = []
    for series in chart.series:
        values = series.val if getattr(series, "val", None) is not None else getattr(series, "yVal", None)
        labels = series.cat if getattr(series, "cat", None) is not None else getattr(series, "xVal", None)
        name = (
            series.tx.strRef.f
            if series.tx is not None and series.tx.strRef
            else getattr(series.tx, "v", None)
        )
        text = f"{name or 'series'}: values {_reference(values)}"
        parts.append(text + (f", labels {_reference(labels)}" if labels is not None else ""))
    anchor = getattr(chart.anchor, "_from", None)
    where = f" at {get_column_letter(anchor.col + 1)}{anchor.row + 1}" if anchor is not None else ""
    title = _chart_title(chart)
    return f"  {kind} chart{where}{f' {title!r}' if title else ''} ({'; '.join(parts)})"


def overview(book: Book) -> str:
    file, workbook = book.file, book.formulas
    names = Package.load(file.data).names()
    lines = [
        f"Excel workbook {file.name} with {len(workbook.sheetnames)} sheet(s): {', '.join(workbook.sheetnames)}"
    ]
    if file.has_macros:
        lines.append("Contains VBA macros (not shown, and not carried over into new files).")
    if any(name.startswith("xl/externalLinks/") for name in names):
        lines.append("Contains links to other workbooks. [1]Sheet!A1 in a formula points to one of them.")
    if any(name.startswith("xl/pivotTables/") for name in names):
        lines.append("Contains pivot tables. Their cells hold the last stored result.")
    defined = [
        f"{name} = {item.attr_text}" for name, item in workbook.defined_names.items() if not item.hidden
    ]
    if defined:
        lines.append(f"Defined names: {_limited(defined, 'names')}")
    found = {
        token: f"{sheet.title}!{cell.coordinate}"
        for sheet in workbook.worksheets
        for cell in sheet._cells.values()
        if isinstance(cell.value, str)
        for token in tokens(cell.value)
    }
    if found:
        lines.append(
            "Template placeholders: " + ", ".join(f"{{{{{t}}}}} in {where}" for t, where in found.items())
        )
    for sheet in workbook.worksheets:
        lines += ["", *_sheet_overview(book, sheet)]
    return "\n".join(lines)


def _sheet_overview(book: Book, sheet: Worksheet) -> list[str]:
    used = _used(sheet)
    state = "" if sheet.sheet_state == "visible" else f" ({sheet.sheet_state})"
    if used is None:
        lines = [f'## Sheet "{sheet.title}"{state}: empty']
    else:
        lines = [f'## Sheet "{sheet.title}"{state}: content in {_area(used)}', "First rows:"]
        lines += _rows(
            book, sheet, (used[0], used[1], min(used[0] + 4, used[2]), min(used[3], used[1] + 25))
        )[0]
    groups = _formula_groups(sheet)
    if groups:
        lines += [
            "Formulas (filled-down copies are shown once, with the formula of the first cell):",
            *groups,
        ]
        values = book.values[sheet.title]
        cells = [cell for cell in sheet._cells.values() if _formula(cell.value)]
        missing = sum(values[cell.coordinate].value is None for cell in cells)
        if missing == len(cells):
            lines.append(
                "No results are stored for these formulas. Excel calculates them when it opens the file."
            )
        errors = [
            f"{c.coordinate} {values[c.coordinate].value}"
            for c in cells
            if values[c.coordinate].data_type == "e"
        ]
        if errors:
            lines.append(f"Cells with errors: {_limited(errors, 'errors')}")
    for table in sheet.tables.values():
        columns = ", ".join(column.name for column in table.tableColumns)
        total = ", with total row" if table.totalsRowCount else ""
        lines.append(f"Table {table.displayName} in {table.ref}{total}. Columns: {columns}")
    if sheet.merged_cells.ranges:
        lines.append(f"Merged cells: {_limited([str(r) for r in sheet.merged_cells.ranges], 'areas')}")
    if sheet._charts:
        lines += ["Charts:", *(_describe_chart(chart) for chart in sheet._charts)]
    if sheet._images:
        lines.append(f"Images: {len(sheet._images)}")
    rules = [
        f"{v.sqref} {v.type} {v.operator or ''} {v.formula1 or ''} {v.formula2 or ''}".strip()
        for v in sheet.data_validations.dataValidation
    ]
    if rules:
        lines.append(f"Input rules: {_limited([' '.join(rule.split()) for rule in rules], 'rules')}")
    conditions = [
        f"{area.sqref} {rule.type} {rule.operator or ''} {' '.join(rule.formula or [])}"
        for area in sheet.conditional_formatting
        for rule in area.rules
    ]
    if conditions:
        lines.append(f"Conditional formats: {_limited([' '.join(c.split()) for c in conditions], 'rules')}")
    notes = [
        f"{cell.coordinate} {' '.join(cell.comment.text.split())!r}"
        for cell in sheet._cells.values()
        if isinstance(cell, Cell) and cell.comment
    ]
    if notes:
        lines.append(f"Comments: {_limited(notes, 'comments')}")
    hidden_rows = [str(number) for number, row in sheet.row_dimensions.items() if row.hidden]
    hidden_columns = [f"{name}" for name, column in sheet.column_dimensions.items() if column.hidden]
    if hidden_rows or hidden_columns:
        hidden = [f"row {n}" for n in hidden_rows] + [f"column {n}" for n in hidden_columns]
        lines.append(f"Hidden: {_limited(hidden, 'entries')}")
    extras = []
    if sheet.freeze_panes:
        extras.append(f"frozen above and left of {sheet.freeze_panes}")
    if sheet.auto_filter.ref:
        extras.append(f"filter on {sheet.auto_filter.ref}")
    if sheet.protection.sheet:
        extras.append("protected")
    if sheet.print_area:
        extras.append(f"print area {sheet.print_area}")
    if extras:
        lines.append(f"Also: {', '.join(extras)}")
    return lines


def _look(cell: Cell) -> list[str]:
    notes = []
    if cell.number_format != "General":
        notes.append(cell.number_format)
    if cell.font and cell.font.b:
        notes.append("bold")
    if cell.font and cell.font.i:
        notes.append("italic")
    color = cell.font.color if cell.font else None
    if color is not None and color.type == "rgb" and color.rgb not in ("FF000000", "00000000"):
        notes.append(f"text #{color.rgb[-6:]}")
    if cell.fill and cell.fill.fill_type == "solid":
        shade = cell.fill.fgColor
        notes.append(f"fill #{shade.rgb[-6:]}" if shade.type == "rgb" else f"fill theme {shade.theme}")
    return notes


def _rows(
    book: Book,
    sheet: Worksheet,
    area: tuple[int, int, int, int],
    formats: bool = False,
    limit: int | None = None,
) -> tuple[list[str], int | None]:
    """Lines for the rows in an area, and the row at which the character limit stopped the output."""
    top, left, bottom, right = area
    values = book.values[sheet.title]
    lines, size = [], 0
    for row in range(top, bottom + 1):
        cells = []
        for column in range(left, right + 1):
            cell = sheet._cells.get((row, column))
            if cell is None or (cell.value is None and not getattr(cell, "comment", None)):
                continue
            formula = _formula(cell.value)
            if formula:
                result = values.cell(row, column).value
                text = (
                    f"{cell.coordinate}: {formula} → {'not calculated' if result is None else _show(result)}"
                )
            else:
                text = f"{cell.coordinate}: {_show(cell.value)}"
            if formats and isinstance(cell, Cell) and (notes := _look(cell)):
                text += f" {{{', '.join(notes)}}}"
            if isinstance(cell, Cell) and cell.comment:
                text += f" [comment: {' '.join(cell.comment.text.split())}]"
            cells.append(text)
        if not cells:
            continue
        line = " | ".join(cells)
        if limit is not None and lines and size + len(line) > limit:
            return lines, row
        lines.append(line)
        size += len(line) + 1
    return lines, None


def read(book: Book, sheet_name: str | None, area: str | None, formats: bool, limit: int) -> str:
    sheet = book.sheet(sheet_name)
    used = _used(sheet)
    if used is None:
        return f'Sheet "{sheet.title}" is empty.'
    if area:
        letters = area.replace("$", "").strip()
        if "!" in letters:
            letters = letters.rsplit("!", 1)[1]
        if letters.replace(":", "").isalpha():  # Whole columns such as B or B:D
            first, _, last = letters.partition(":")
            letters = f"{first}{used[0]}:{last or first}{used[2]}"
        asked = bounds(letters)
        wanted = (asked[0], asked[1], min(asked[2], used[2]), min(asked[3], used[3]))
        if wanted[0] > wanted[2] or wanted[1] > wanted[3]:
            return f'{area} is empty. Sheet "{sheet.title}" has content in {_area(used)}.'
    else:
        wanted = used
    lines, stopped = _rows(book, sheet, wanted, formats, limit)
    head = f'Sheet "{sheet.title}", {_area(wanted)} (content in {_area(used)}). Empty cells are left out.'
    if stopped:
        rest = _area((stopped, wanted[1], wanted[2], wanted[3]))
        lines.append(f"[Stopped before row {stopped} because of the length. Continue with range={rest!r}]")
    return "\n".join([head, *lines]) if lines else f"{head}\n(no content in this range)"

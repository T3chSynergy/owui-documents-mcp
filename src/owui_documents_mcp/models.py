"""The structured inputs of the create tools. Kept shallow, because small models fill these in."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

CellValue = str | int | float | bool | None


class _Model(BaseModel):
    model_config = ConfigDict(extra="forbid")


class SheetChart(_Model):
    type: Literal["column", "bar", "line", "area", "pie", "doughnut", "scatter"]
    categories: str = Field(description="Range of the labels without header, e.g. A2:A13")
    values: list[str] = Field(
        description="One range per series including its header cell, which names the series, e.g. ['B1:B13']"
    )
    title: str | None = None
    position: str | None = Field(None, description="Top left cell of the chart, e.g. H2")


class SheetInput(_Model):
    name: str = Field(
        description="Sheet name. An existing sheet of the template is changed, otherwise a new one is added"
    )
    rows: list[list[CellValue]] | None = Field(
        None,
        description="Block of cells, row by row. Numbers as numbers, dates as '2026-01-31', formulas as strings "
        "starting with '=' with English function names and commas, e.g. '=SUM(B2:B9)'. null leaves a cell alone",
    )
    start: str = Field("A1", description="Top left cell for `rows`")
    cells: dict[str, CellValue] | None = Field(
        None, description="Single cells, e.g. {'B12': '=SUM(B2:B11)', 'A12': 'Total'}. null empties a cell"
    )
    header: bool = Field(
        True, description="New sheets only: format the first of `rows` as header and freeze it"
    )
    as_table: bool = Field(
        False, description="Turn `rows` into an Excel table with filter. The first row holds the column names"
    )
    number_formats: dict[str, str] | None = Field(
        None, description="Excel formats by column or range, e.g. {'C': '#,##0.00 €', 'D2:D9': '0.0%'}"
    )
    styles: dict[str, Literal["header", "title", "total", "input", "note", "bold"]] | None = Field(
        None, description="Look by range, e.g. {'A12:D12': 'total'}"
    )
    column_widths: dict[str, float] | None = Field(None, description="Widths in characters, e.g. {'A': 30}")
    charts: list[SheetChart] | None = None


class SlideChart(_Model):
    type: Literal["column", "stacked_column", "bar", "line", "area", "pie", "doughnut"]
    categories: list[str]
    series: dict[str, list[float | None]] = Field(
        description="Values by series name, e.g. {'2025': [1, 2, 3]}"
    )
    title: str | None = None
    number_format: str | None = Field(None, description="Excel format of the data labels, e.g. '0%'")


class SlideInput(_Model):
    title: str | None = None
    subtitle: str | None = Field(None, description="For title and section slides")
    content: str | None = Field(
        None,
        description="Body text. One line per point, '- ' for bullets, two more spaces per level, **bold**",
    )
    content_right: str | None = Field(None, description="Second column, same format as content")
    table: list[list[CellValue]] | None = Field(
        None, description="Rows of a table, the first row is the header"
    )
    chart: SlideChart | None = None
    image: str | None = Field(None, description="File id of an uploaded image")
    notes: str | None = Field(None, description="Speaker notes")
    layout: str | None = Field(
        None, description="Layout name from inspect_document. Chosen automatically if left out"
    )
    placeholders: dict[str, str] | None = Field(
        None, description="Text for special placeholders of the layout, by idx or name from inspect_document"
    )

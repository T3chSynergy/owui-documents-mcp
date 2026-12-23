"""What the tools do with the bytes of a file. No network and no MCP in here."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

from . import docx_read, pptx_read, recalc, xlsx_read
from .config import Config
from .docx_write import DocxWriter
from .errors import DocumentError
from .models import SheetInput, SlideInput
from .package import OfficeFile, without_macros
from .placeholders import Values
from .pptx_write import PptxWriter
from .templates import Template
from .xlsx_write import XlsxFile

_NAMES = {"docx": "Word document", "xlsx": "Excel workbook", "pptx": "PowerPoint presentation"}


@dataclass
class Source:
    """The file that a new document starts from."""

    file: OfficeFile
    template: Template | None = None  # Set if it comes from the template folder of the server

    def expect(self, kind: str) -> None:
        if self.file.kind != kind:
            raise DocumentError(
                f"{self.file.name} is a {_NAMES[self.file.kind]}. Use create_{self.file.kind} for it."
            )


@dataclass
class Result:
    data: bytes
    details: dict[str, Any] = field(default_factory=dict)

    def note(self, key: str, value: Any) -> None:
        if value:
            self.details[key] = value


def output_name(name: str, kind: str) -> str:
    base = re.sub(r"[\x00-\x1f\x7f<>:\"/\\|?*]+", " ", name)
    base = re.sub(
        r"\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx)$", "", base.strip(), flags=re.I
    )
    base = " ".join(base.split()).strip(" .")[:120]
    return f"{base or 'document'}.{kind}"


# Reading


def inspect(file: OfficeFile, template: Template | None = None) -> str:
    if file.kind == "xlsx":
        text = xlsx_read.overview(xlsx_read.Book.load(file))
    elif file.kind == "docx":
        text = docx_read.overview(docx_read.Word.load(file))
    else:
        text = pptx_read.overview(pptx_read.Deck.load(file))
    if template:
        text = "\n".join([*describe(template), "", text])
    return text


def describe(template: Template) -> list[str]:
    lines = [
        f"Template {template.name} ({template.kind})" + (f": {template.title}" if template.title else "")
    ]
    if template.description:
        lines.append(f"  {template.description}")
    if template.usage:
        lines.append(f"  Usage: {template.usage}")
    if template.placeholders:
        lines.append("  Values to provide:")
        lines += [f"    {name}: {meaning}" for name, meaning in template.placeholders.items()]
    return lines


def read_xlsx(file: OfficeFile, sheet: str | None, area: str | None, formats: bool, limit: int) -> str:
    _expect_read(file, "xlsx")
    return xlsx_read.read(xlsx_read.Book.load(file), sheet, area, formats, limit)


def read_docx(file: OfficeFile, start: int, count: int | None, limit: int) -> str:
    _expect_read(file, "docx")
    return docx_read.read(docx_read.Word.load(file), start, count, limit)


def read_pptx(file: OfficeFile, slides: str | None, limit: int) -> str:
    _expect_read(file, "pptx")
    return pptx_read.read(pptx_read.Deck.load(file), slides, limit)


def _expect_read(file: OfficeFile, kind: str) -> None:
    if file.kind != kind:
        raise DocumentError(f"{file.name} is a {_NAMES[file.kind]}. Use read_{file.kind} for it.")


# Writing


def _keeps(source: Source | None, asked: bool | None, has_placeholders: bool) -> bool:
    """Whether the content of the source stays.

    Uploaded files are usually edited, so they stay complete. Templates from the server are blueprints: without
    placeholders their content is sample text.
    """
    if asked is not None or source is None:
        return bool(asked)
    if source.template is None:
        return True
    if source.template.keep_content is not None:
        return source.template.keep_content
    return has_placeholders


def _report_filling(result: Result, values: Values, replaced: dict[str, int]) -> None:
    result.note("placeholders_without_value", sorted(values.unfilled))
    result.note("values_without_placeholder", values.unused())
    result.note("text_not_found", [text for text, count in replaced.items() if not count])


def create_docx(
    config: Config,
    source: Source | None,
    content: str | None,
    values: dict[str, Any] | None,
    replace: dict[str, str] | None,
    keep: bool | None,
    title: str | None,
    images: dict[str, bytes],
) -> Result:
    if source:
        source.expect("docx")
    if not (content or values or replace):
        raise DocumentError("Pass `content` as Markdown, or `values` or `replace` together with `template`.")
    if source is None and (values or replace):
        raise DocumentError("`values` and `replace` need a `template` in which they are filled in.")
    data = without_macros(source.file).data if source else None
    styles = source.template.styles if source and source.template else None
    writer = DocxWriter(data, images, styles, config.language)
    notes = []
    kept = True
    if source:
        found, controls = docx_read.placeholders(writer.doc)
        kept = _keeps(source, keep, bool(found or controls))
        has_blocks = any("".join(t.itertext()).strip() for t in writer.doc.element.body)
        if not kept and (content or keep is False):
            writer.clear()
            if has_blocks:
                notes.append("The body of the template was replaced. keep_template_content=true keeps it.")
        elif content and has_blocks and not writer.has_marker("content"):
            notes.append(
                "The new content follows after the existing one. keep_template_content=false replaces it."
            )
    filling = Values(dict(values or {}))
    marker = bool(content) and writer.has_marker("content")
    if marker:
        filling.data = {
            **{k: v for k, v in filling.data.items() if k.casefold() != "content"},
            "content": content,
        }
    if source:
        writer.fill(filling, always_blocks="content" if marker else None)
    replaced = writer.replace(replace) if replace else {}
    if content and not marker:
        writer.append(content, whole_document=source is None or not kept)
    result = Result(writer.save(title))
    _report_filling(result, filling, replaced)
    result.note("notes", notes)
    result.note("warnings", writer.warnings)
    return result


def create_xlsx(
    config: Config, source: Source | None, sheets: list[SheetInput] | None, values: dict[str, Any] | None
) -> Result:
    if source:
        source.expect("xlsx")
    if not (sheets or (source and values)):
        raise DocumentError("Pass `sheets`, or `values` together with `template`.")
    if source is None and values:
        raise DocumentError(
            "`values` needs a `template` with {{placeholders}}. Put cell contents into `sheets`."
        )
    book = XlsxFile(without_macros(source.file).data if source else None)
    filling = Values(values)
    if source:
        book.fill(filling)
    book.apply(sheets or [])
    errors: list[str] = []
    notes = []
    if any(True for _ in book.formula_cells()):
        if book.reaches_outside():
            notes.append(
                "The formulas use other files or services, so results appear once Excel opens the file."
            )
        else:
            book.forget_results()
            results = (
                recalc.calculate(book.save(), config.soffice, config.recalc_timeout)
                if config.soffice
                else None
            )
            if results is None:
                notes.append("The formulas were not calculated here. Excel shows their results on opening.")
            else:
                errors = book.store_results(results)
    result = Result(book.save())
    _report_filling(result, filling, {})
    result.note("formula_errors", errors[:30])
    result.note("notes", notes)
    result.note("warnings", book.warnings[:20])
    return result


def create_pptx(
    config: Config,
    source: Source | None,
    slides: list[SlideInput] | None,
    values: dict[str, Any] | None,
    replace: dict[str, str] | None,
    keep: bool | None,
    title: str | None,
    images: dict[str, bytes],
) -> Result:
    if source:
        source.expect("pptx")
    if not (slides or values or replace):
        raise DocumentError("Pass `slides`, or `values` or `replace` together with `template`.")
    if source is None and (values or replace):
        raise DocumentError("`values` and `replace` need a `template` in which they are filled in.")
    writer = PptxWriter(without_macros(source.file).data if source else None, images, config.language)
    notes = []
    filling = Values(values)
    replaced: dict[str, int] = {}
    if source:
        existing = len(writer.pres.slides)
        if not _keeps(source, keep, bool(pptx_read.placeholders(writer.pres))) and (slides or keep is False):
            writer.clear()
            if existing:
                notes.append(
                    f"The {existing} slides of the template were left out. keep_template_slides=true keeps them."
                )
        elif existing and slides:
            notes.append(
                f"The new slides follow after the {existing} existing ones. keep_template_slides=false drops those."
            )
        writer.fill(filling)
        replaced = writer.replace(replace) if replace else {}
    for slide in slides or []:
        writer.add(slide)
    result = Result(writer.save(title or (slides[0].title if slides and not source else None)))
    _report_filling(result, filling, replaced)
    result.note("notes", notes)
    result.note("warnings", writer.warnings)
    return result

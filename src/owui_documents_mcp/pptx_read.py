"""Showing presentations to a model: slides with layout, positions, text levels, tables, chart data and notes."""

from __future__ import annotations

import io
import re
from collections.abc import Iterator
from dataclasses import dataclass
from typing import Any

import pptx
from lxml import etree
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from .errors import DocumentError
from .package import OfficeFile
from .placeholders import tokens

_EMU_PER_CM = 360_000
_FURNITURE = {"dt", "ftr", "sldNum"}


@dataclass
class Deck:
    file: OfficeFile
    pres: Any

    @classmethod
    def load(cls, file: OfficeFile) -> Deck:
        try:
            return cls(file, pptx.Presentation(io.BytesIO(file.data)))
        except Exception as error:
            raise DocumentError(f"{file.name} cannot be read as a presentation: {error}") from error


def cm(value: int | None) -> str:
    return f"{(value or 0) / _EMU_PER_CM:.1f}"


def placeholder_type(shape: Any) -> str | None:
    """The raw type of a placeholder, such as title, body or pic. Plain content placeholders are 'obj'."""
    node = next(iter(shape._element.iter(qn("p:ph"))), None)
    return node.get("type", "obj") if node is not None else None


def _marked(run: etree._Element) -> str:
    text = run.findtext(qn("a:t")) or ""
    properties = run.find(qn("a:rPr"))
    if properties is None or not text.strip():
        return text
    lead, trail = text[: len(text) - len(text.lstrip())], text[len(text.rstrip()) :]
    core = text.strip()
    if properties.get("i") in ("1", "true"):
        core = f"*{core}*"
    if properties.get("b") in ("1", "true"):
        core = f"**{core}**"
    return f"{lead}{core}{trail}"


def _paragraphs(body: etree._Element, relations: Any = None) -> list[str]:
    lines = []
    for paragraph in body.iterchildren(qn("a:p")):
        text = ""
        for child in paragraph:
            if child.tag == qn("a:r"):
                part = _marked(child)
                link = child.find(f"{qn('a:rPr')}/{qn('a:hlinkClick')}")
                target = link.get(qn("r:id")) if link is not None else None
                if relations is not None and target and target in relations and relations[target].is_external:
                    part = f"[{part}]({relations[target].target_ref})"
                text += part
            elif child.tag == qn("a:br"):
                text += " / "
            elif child.tag == qn("a:fld"):
                text += f"{{{child.get('type', 'field')}: {child.findtext(qn('a:t')) or ''}}}"
        text = text.replace("****", "")
        if text.strip():
            properties = paragraph.find(qn("a:pPr"))
            level = int(properties.get("lvl", "0")) if properties is not None else 0
            lines.append(f"{'  ' * level}{text}")
    return lines


def _chart_lines(chart: Any) -> list[str]:
    kind = str(chart.chart_type).split(" ")[0].lower() if chart.plots else "unknown"
    title = (
        f" {chart.chart_title.text_frame.text!r}"
        if chart.has_title and chart.chart_title.has_text_frame
        else ""
    )
    lines = [f"{kind} chart{title}"]
    for plot in chart.plots:
        categories = [str(category) for category in plot.categories]
        if categories:
            lines.append(f"  categories: {', '.join(categories)}")
        for series in plot.series:
            values = ", ".join("-" if value is None else f"{value:g}" for value in series.values)
            lines.append(f"  {series.name}: {values}")
    return lines


def _smart_art(shape: Any) -> list[str]:
    ids = next(
        iter(shape._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds")), None
    )
    if ids is None:
        return []
    try:
        root = etree.fromstring(shape.part.related_part(ids.get(qn("r:dm"))).blob)
    except (KeyError, etree.XMLSyntaxError):
        return []
    texts = ["".join(t.text or "" for t in p.iter(qn("a:t"))) for p in root.iter(qn("a:p"))]
    return [text for text in texts if text.strip()]


def _shape_lines(shape: Any, indent: str = "  ") -> Iterator[str]:
    kind = placeholder_type(shape)
    try:
        type_name = (
            str(shape.shape_type).split(" ")[0].lower().replace("_", " ") if shape.shape_type else "shape"
        )
    except (NotImplementedError, AttributeError):
        type_name = "shape"
    role = f"placeholder {kind} idx {shape.placeholder_format.idx}" if kind else type_name
    place = f"at {cm(shape.left)}/{cm(shape.top)} cm, {cm(shape.width)} × {cm(shape.height)} cm"
    head = f'{indent}- "{shape.name}" ({role}, {place})'
    description = next(iter(shape._element.iter(qn("p:cNvPr"))), None)
    alt = description.get("descr") if description is not None else None
    body: list[str] = []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        yield f"{head}:"
        for child in shape.shapes:
            yield from _shape_lines(child, indent + "  ")
        return
    if getattr(shape, "has_chart", False) and shape.has_chart:
        body = _chart_lines(shape.chart)
    elif getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = [
                "^"
                if cell.is_spanned
                else " / ".join(_paragraphs(cell._tc.get_or_add_txBody())).replace("|", "\\|")
                for cell in row.cells
            ]
            body.append("| " + " | ".join(cells) + " |")
    elif shape.has_text_frame:
        body = _paragraphs(shape.text_frame._txBody, shape.part.rels)
    else:
        body = _smart_art(shape)
        if body:
            head = head.replace("(shape,", "(SmartArt,").replace("(diagram,", "(SmartArt,")
    if alt and not body:
        body = [f"description: {alt}"]
    yield head + (":" if body else "")
    for line in body:
        yield f"{indent}    {line}"


def _title(slide: Any) -> str:
    title = slide.shapes.title
    return " ".join(title.text_frame.text.split()) if title is not None else ""


def _hidden(slide: Any) -> bool:
    return slide._element.get("show") in ("0", "false")


def _notes(slide: Any) -> str:
    if not slide.has_notes_slide or slide.notes_slide.notes_text_frame is None:
        return ""
    return slide.notes_slide.notes_text_frame.text.strip()


def _comments(slide: Any) -> list[str]:
    found = []
    for relation in slide.part.rels.values():
        if relation.reltype.endswith("/comments") and not relation.is_external:
            root = etree.fromstring(relation.target_part.blob)
            for node in root:
                text = " ".join(t.text or "" for t in node.iter("{*}text", "{*}t"))
                if text.strip():
                    found.append(text.strip())
    return found


def placeholders(pres: Any) -> dict[str, int]:
    """{{tokens}} with the slide on which they occur first."""
    found: dict[str, int] = {}
    for number, slide in enumerate(pres.slides, 1):
        roots = [slide._element]
        if slide.has_notes_slide:
            roots.append(slide.notes_slide._element)
        for root in roots:
            for paragraph in root.iter(qn("a:p")):
                for token in tokens("".join(t.text or "" for t in paragraph.iter(qn("a:t")))):
                    found.setdefault(token, number)
    return found


def layouts(pres: Any) -> list[str]:
    lines = []
    for number, master in enumerate(pres.slide_masters, 1):
        prefix = f"master {number}, " if len(pres.slide_masters) > 1 else ""
        for layout in master.slide_layouts:
            slots = [
                f'idx {s.placeholder_format.idx} {placeholder_type(s)} "{s.name}" {cm(s.width)}×{cm(s.height)} cm'
                for s in layout.placeholders
                if placeholder_type(s) not in _FURNITURE
            ]
            lines.append(f'  {prefix}"{layout.name}": {"; ".join(slots) or "no placeholders"}')
    return lines


def overview(deck: Deck) -> str:
    pres, file = deck.pres, deck.file
    slides = list(pres.slides)
    lines = [
        f"Presentation {file.name}: {len(slides)} slides, {cm(pres.slide_width)} × {cm(pres.slide_height)} cm"
    ]
    if file.has_macros:
        lines.append("Contains VBA macros (not shown, and not carried over into new files).")
    found = placeholders(pres)
    if found:
        shown = (f"{{{{{token}}}}} on slide {number}" for token, number in found.items())
        lines.append("Template placeholders: " + ", ".join(shown))
    lines.append("Slides:")
    for number, slide in enumerate(slides, 1):
        kinds = [
            name
            for name, attribute in (("chart", "has_chart"), ("table", "has_table"))
            if any(getattr(shape, attribute, False) for shape in slide.shapes)
        ]
        if any(shape.shape_type == MSO_SHAPE_TYPE.PICTURE for shape in slide.shapes):
            kinds.append("image")
        extras = kinds + (["notes"] if _notes(slide) else []) + (["hidden"] if _hidden(slide) else [])
        note = f" ({', '.join(extras)})" if extras else ""
        lines.append(
            f'  {number}. {_title(slide) or "(no title)"} [layout "{slide.slide_layout.name}"]{note}'
        )
    lines += ["Layouts for new slides, with their placeholders:", *layouts(pres)]
    return "\n".join(lines)


def slide_numbers(wanted: str | None, total: int) -> list[int]:
    """'2', '2-5' or '1,4-6' as numbers."""
    if not wanted:
        return list(range(1, total + 1))
    numbers: list[int] = []
    for part in wanted.replace(" ", "").split(","):
        match = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not match:
            raise DocumentError(f"{wanted!r} is not a slide selection such as '3' or '2-5'.")
        first, last = int(match.group(1)), int(match.group(2) or match.group(1))
        if not 1 <= first <= last <= total:
            raise DocumentError(f"Slides {part} do not exist. The presentation has {total} slides.")
        numbers += range(first, last + 1)
    return numbers


def read(deck: Deck, wanted: str | None, limit: int) -> str:
    slides = list(deck.pres.slides)
    if not slides:
        return "The presentation has no slides."
    numbers = slide_numbers(wanted, len(slides))
    out, size = [], 0
    for index, number in enumerate(numbers):
        slide = slides[number - 1]
        hidden = ", hidden" if _hidden(slide) else ""
        lines = [f'## Slide {number} of {len(slides)} (layout "{slide.slide_layout.name}"{hidden})']
        for shape in slide.shapes:
            lines += _shape_lines(shape)
        if notes := _notes(slide):
            lines += ["  Notes:", *(f"    {line}" for line in notes.splitlines())]
        lines += [f"  Comment: {comment}" for comment in _comments(slide)]
        text = "\n".join(lines)
        if out and size + len(text) > limit:
            rest = ",".join(str(n) for n in numbers[index:])
            if wanted is None:
                rest = f"{number}-{len(slides)}"
            out.append(f"[Stopped because of the length. Continue with slides={rest!r}]")
            break
        out.append(text[:limit])
        size += len(text)
    return "\n\n".join(out)

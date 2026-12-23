"""Creating presentations on the layouts of a template, and filling prepared slides."""

from __future__ import annotations

import copy
import io
import math
import re
from dataclasses import dataclass
from typing import Any

import pptx
import pptx.dml.color
from lxml import etree
from markdown_it import MarkdownIt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Inches, Pt

from .errors import DocumentError
from .models import SlideChart, SlideInput
from .package import update_properties
from .placeholders import Values, as_text, replace_literals, substitute, tokens
from .pptx_read import placeholder_type

_INLINE = MarkdownIt("commonmark").enable("strikethrough")
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_TITLES = {"title", "ctrTitle"}
_FURNITURE = {"dt", "ftr", "sldNum"}
_LONE = re.compile(r"\s*\{\{[^{}]+\}\}\s*")
_BULLET = re.compile(r"^(\s*)(?:([-*•–])|(\d+)[.)])\s+(.*)$")
_CHARTS = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
}


@dataclass
class _Box:
    left: int
    top: int
    width: int
    height: int


@dataclass
class _Line:
    text: str
    level: int
    kind: str  # plain, bullet or number


def _lines(text: str) -> list[_Line]:
    found = []
    for raw in _CONTROL.sub("", text).replace("\t", "  ").splitlines():
        if not raw.strip():
            continue
        match = _BULLET.match(raw)
        if match:
            level = min(len(match.group(1)) // 2, 4)
            found.append(_Line(match.group(4), level, "bullet" if match.group(2) else "number"))
        else:
            heading = re.match(r"^\s*#{1,6}\s+(.*)$", raw)
            found.append(_Line(f"**{heading.group(1)}**" if heading else raw.strip(), 0, "plain"))
    return found


class PptxWriter:
    def __init__(self, data: bytes | None, images: dict[str, bytes] | None = None, language: str = "de-DE"):
        self.is_blank = data is None
        self.pres = _blank() if data is None else pptx.Presentation(io.BytesIO(data))
        self.images = images or {}
        self.language = language
        self.warnings: list[str] = []

    # Prepared slides

    def clear(self) -> None:
        """Remove all slides but keep masters, layouts and theme."""
        ids = self.pres.slides._sldIdLst
        for node in list(ids):
            self.pres.part.drop_rel(node.rId)
            ids.remove(node)
        # Sections list the slides by id and would point to missing ones.
        for node in list(self.pres.part._element.iter("{*}sectionLst")):
            extension = node.getparent()
            extension.getparent().remove(extension)

    def _roots(self) -> list[etree._Element]:
        roots = []
        for slide in self.pres.slides:
            roots.append(slide._element)
            if slide.has_notes_slide:
                roots.append(slide.notes_slide._element)
        return roots

    def fill(self, values: Values) -> None:
        for root in self._roots():
            for row in list(root.iter(qn("a:tr"))):
                self._repeat_row(row, values)
            for paragraph in list(root.iter(qn("a:p"))):
                self._fill_paragraph(paragraph, values)

    def _repeat_row(self, row: etree._Element, values: Values) -> None:
        found = [token for p in row.iter(qn("a:p")) for token in tokens(_text(p))]
        repeated = values.list_for(found)
        if not repeated:
            return
        name, entries = repeated
        for index, entry in enumerate(entries):
            new = copy.deepcopy(row)
            for node in new.findall(qn("a:extLst")):  # Holds an id that must stay unique
                new.remove(node)
            row.addprevious(new)
            for paragraph in list(new.iter(qn("a:p"))):
                self._fill_paragraph(paragraph, values, (name, index, entry))
        row.getparent().remove(row)

    def _fill_paragraph(self, paragraph: etree._Element, values: Values, item: Any = None) -> None:
        text = _text(paragraph)
        found = tokens(text)
        if not found:
            return
        if len(found) == 1 and _LONE.fullmatch(text):
            known, value = values.resolve(found[0], item)
            if known and isinstance(value, str) and "\n" in value.strip():
                self._multiply(paragraph, _lines(value))
                return
        nodes = list(paragraph.iter(qn("a:t")))
        if substitute(nodes, values, item):
            for node in nodes:
                _split_lines(node)

    @staticmethod
    def _multiply(paragraph: etree._Element, lines: list[_Line]) -> None:
        """One paragraph per line, all with the look of the prepared one."""
        for line in lines:
            new = copy.deepcopy(paragraph)
            nodes = list(new.iter(qn("a:t")))
            nodes[0].text = re.sub(r"\*\*(.+?)\*\*", r"\1", line.text)
            for node in nodes[1:]:
                node.getparent().getparent().remove(node.getparent())
            if line.level:
                properties = new.find(qn("a:pPr"))
                if properties is None:
                    properties = etree.Element(qn("a:pPr"))
                    new.insert(0, properties)
                properties.set("lvl", str(min(int(properties.get("lvl", "0")) + line.level, 8)))
            paragraph.addprevious(new)
        paragraph.getparent().remove(paragraph)

    def replace(self, replacements: dict[str, str]) -> dict[str, int]:
        counts = dict.fromkeys(replacements, 0)

        def count(old: str) -> None:
            counts[old] += 1

        for root in self._roots():
            for paragraph in list(root.iter(qn("a:p"))):
                nodes = list(paragraph.iter(qn("a:t")))
                if replace_literals(nodes, replacements, count):
                    for node in nodes:
                        _split_lines(node)
        return counts

    # New slides

    def add(self, spec: SlideInput) -> None:
        number = len(self.pres.slides) + 1
        parts = [
            name for name in ("content", "content_right", "table", "chart", "image") if getattr(spec, name)
        ]
        if len(parts) > 2:
            raise DocumentError(
                f"Slide {number} has {', '.join(parts)}. A slide takes at most two of content, content_right, "
                "table, chart and image. Split it into several slides."
            )
        layout = self._layout(spec, len(parts), number)
        slide = self.pres.slides.add_slide(layout)
        filled: set[int] = set()

        for key, text in (spec.placeholders or {}).items():
            shape = self._find_placeholder(slide, key, layout, number)
            self._write(shape, _lines(text), number)
            filled.add(shape.shape_id)

        titles = [
            s for s in slide.placeholders if placeholder_type(s) in _TITLES and s.shape_id not in filled
        ]
        if spec.title:
            if titles:
                self._write_title(titles[0], spec.title)
                filled.add(titles[0].shape_id)
            else:
                self.warnings.append(f'Slide {number}: layout "{layout.name}" has no title placeholder.')

        slots = [s for s in _slots(slide.placeholders) if s.shape_id not in filled]
        if spec.subtitle:
            target = next((s for s in slide.placeholders if placeholder_type(s) == "subTitle"), None)
            if target is None and slots and not parts:
                target = slots.pop(0)
            if target is not None and target.shape_id not in filled:
                self._write(target, [_Line(spec.subtitle, 0, "keep")], number)
                filled.add(target.shape_id)
            else:
                self.warnings.append(f"Slide {number}: the layout has no place for the subtitle.")

        boxes = self._boxes(slide, slots, len(parts))
        for name, (shape, box) in zip(parts, boxes, strict=True):
            if name in ("content", "content_right"):
                if shape is None or not shape.has_text_frame:
                    shape = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
                    shape.text_frame.word_wrap = True
                self._write(shape, _lines(getattr(spec, name)), number)
                filled.add(shape.shape_id)
                continue
            if name == "table":
                self._table(slide, box, spec.table, number)
            elif name == "chart":
                self._chart(slide, box, spec.chart, number)
            else:
                self._image(slide, box, spec.image, spec.title or "")

        for shape in list(slide.placeholders):
            if shape.shape_id not in filled and not (shape.has_text_frame and shape.text_frame.text.strip()):
                shape._element.getparent().remove(shape._element)
        self._furniture(slide, layout)
        if spec.notes:
            slide.notes_slide.notes_text_frame.text = _CONTROL.sub("", spec.notes)

    def _layout(self, spec: SlideInput, parts: int, number: int) -> Any:
        everything = [layout for master in self.pres.slide_masters for layout in master.slide_layouts]
        if not everything:
            raise DocumentError("The template has no slide layouts.")
        if spec.layout:
            wanted = spec.layout.strip().casefold()
            for layout in everything:
                if layout.name.strip().casefold() == wanted:
                    return layout
            names = ", ".join(f'"{layout.name}"' for layout in everything)
            raise DocumentError(f"There is no layout {spec.layout!r}. Layouts: {names}")

        def by_type(*kinds: str) -> Any:
            for kind in kinds:
                for layout in everything:
                    if layout._element.get("type") == kind:
                        return layout
            return None

        def by_slots(count: int) -> Any:
            for layout in everything:
                kinds = {placeholder_type(s) for s in layout.placeholders}
                if kinds & _TITLES and len(_slots(layout.placeholders)) == count:
                    return layout
            return None

        if parts == 0:
            found = by_type("title", "secHead") if number == 1 else by_type("secHead", "title")
            return found or by_slots(0) or everything[0]
        if parts == 1:
            return by_type("obj", "tx") or by_slots(1) or by_type("titleOnly") or everything[-1]
        return by_type("twoObj") or by_slots(2) or by_type("titleOnly", "obj") or everything[-1]

    @staticmethod
    def _find_placeholder(slide: Any, key: str, layout: Any, number: int) -> Any:
        for shape in slide.placeholders:
            if key.strip() == str(shape.placeholder_format.idx):
                return shape
        # Slides get fresh shape names, so names are looked up in the layout.
        for source in layout.placeholders:
            if source.name.strip().casefold() == key.strip().casefold():
                index = source.placeholder_format.idx
                return next(s for s in slide.placeholders if s.placeholder_format.idx == index)
        known = ", ".join(f'{s.placeholder_format.idx} ("{s.name}")' for s in layout.placeholders)
        raise DocumentError(
            f"Slide {number}: layout {layout.name!r} has no placeholder {key!r}. It has: {known}"
        )

    def _boxes(self, slide: Any, slots: list[Any], count: int) -> list[tuple[Any, _Box]]:
        if len(slots) >= count:
            return [(s, _Box(s.left, s.top, s.width, s.height)) for s in slots[:count]]
        # The layout has too few places: use the free area below the title.
        width, height = self.pres.slide_width, self.pres.slide_height
        area = _Box(width // 20, height // 5, width * 9 // 10, height * 7 // 10)
        title = next((s for s in slide.placeholders if placeholder_type(s) in _TITLES), None)
        if slots:
            area = _Box(slots[0].left, slots[0].top, slots[0].width, slots[0].height)
        elif title is not None and title.top + title.height < height // 2:
            top = title.top + title.height + height // 40
            area = _Box(title.left, top, title.width, height - top - height // 9)
        gap = width // 40
        part = (area.width - gap * (count - 1)) // count
        return [
            (slots[0] if index == 0 and slots and count == 1 else None,
             _Box(area.left + index * (part + gap), area.top, part, area.height))
            for index in range(count)
        ]  # fmt: skip

    # Text

    def _runs(self, paragraph: Any, text: str) -> None:
        bold = italic = False
        link: str | None = None
        for token in _INLINE.parseInline(text)[0].children or []:
            if token.type in ("strong_open", "strong_close"):
                bold = token.type.endswith("open")
            elif token.type in ("em_open", "em_close"):
                italic = token.type.endswith("open")
            elif token.type == "link_open":
                link = str(token.attrs.get("href", ""))
            elif token.type == "link_close":
                link = None
            elif token.content:
                run = paragraph.add_run()
                run.text = token.content
                run._r.get_or_add_rPr().set("lang", self.language)
                if bold:
                    run.font.bold = True
                if italic:
                    run.font.italic = True
                if link and link.startswith(("http://", "https://", "mailto:")):
                    run.hyperlink.address = link

    def _write_title(self, shape: Any, text: str) -> None:
        frame = shape.text_frame
        self._runs(frame.paragraphs[0], " ".join(_CONTROL.sub("", text).split()))

    def _write(self, shape: Any, lines: list[_Line], number: int) -> None:
        if not shape.has_text_frame:
            raise DocumentError(f"Slide {number}: the placeholder {shape.name!r} takes no text.")
        frame = shape.text_frame
        for index, line in enumerate(lines):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.level = line.level
            properties = paragraph._p.get_or_add_pPr()
            if line.kind == "plain" and placeholder_type(shape) in ("obj", "body"):
                properties.set("marL", "0")
                properties.set("indent", "0")
                properties.append(etree.Element(qn("a:buNone")))
            elif line.kind == "number":
                properties.append(etree.Element(qn("a:buFont"), typeface="+mj-lt"))
                properties.append(etree.Element(qn("a:buAutoNum"), type="arabicPeriod"))
            self._runs(paragraph, line.text)
        if placeholder_type(shape) in ("obj", "body", None):
            self._fit(shape, lines, number)

    def _fit(self, shape: Any, lines: list[_Line], number: int) -> None:
        """Shrink long text as PowerPoint would. PowerPoint itself only does so once somebody edits the text."""
        size = self._font_size(shape)
        width = max(shape.width / 12_700 - 20, 50)
        height = max(shape.height / 12_700 - 10, 20)
        rows = sum(
            math.ceil(max(len(line.text), 1) * size * 0.5 / max(width - line.level * 25, 50))
            for line in lines
        )
        needed = rows * size * 1.2 + len(lines) * size * 0.25
        if needed <= height:
            return
        scale = math.sqrt(height / needed)
        if scale < 0.6:
            self.warnings.append(
                f"Slide {number}: the text is too long for its box ({len(lines)} lines). Shorten or split it."
            )
        body = shape.text_frame._txBody.find(qn("a:bodyPr"))
        for name in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
            for node in body.findall(qn(name)):
                body.remove(node)
        fit = etree.Element(qn("a:normAutofit"), fontScale=str(max(int(scale * 100), 50) * 1000))
        body.insert(1 if body.find(qn("a:prstTxWarp")) is not None else 0, fit)

    def _font_size(self, shape: Any) -> float:
        roots = []
        if shape.is_placeholder:
            index = shape.placeholder_format.idx
            layout = shape.part.slide.slide_layout
            roots += [s._element for s in layout.placeholders if s.placeholder_format.idx == index]
            roots += list(layout.slide_master._element.iter(qn("p:bodyStyle")))
        for root in roots:
            for node in root.iter(qn("a:lvl1pPr")):
                properties = node.find(qn("a:defRPr"))
                if properties is not None and properties.get("sz"):
                    return int(properties.get("sz")) / 100
        return 18.0

    # Objects

    def _table(self, slide: Any, box: _Box, rows: list[list[Any]], number: int) -> None:
        columns = max(len(row) for row in rows)
        if not columns:
            raise DocumentError(f"Slide {number}: the table has no cells.")
        size = 14 if len(rows) <= 9 else 12 if len(rows) <= 13 else 10
        row_height = min(box.height // len(rows), Inches(0.45))
        if len(rows) * Pt(size * 1.9) > box.height or columns > 10:
            self.warnings.append(
                f"Slide {number}: the table is large ({len(rows)} × {columns}). Consider splitting it."
            )
        frame = slide.shapes.add_table(
            len(rows), columns, box.left, box.top, box.width, row_height * len(rows)
        )
        table = frame.table
        lengths = [
            max(min(len(_shown(r[c])), 40) if c < len(r) else 0 for r in rows) + 4 for c in range(columns)
        ]
        for column, length in enumerate(lengths):
            table.columns[column].width = Emu(box.width * length // sum(lengths))
        for row_index, row in enumerate(rows):
            for column, value in enumerate(row):
                paragraph = table.cell(row_index, column).text_frame.paragraphs[0]
                self._runs(paragraph, _CONTROL.sub("", _shown(value)))
                for run in paragraph.runs:
                    run.font.size = Pt(size)
                below = [r[column] for r in rows[1:] if column < len(r) and r[column] is not None]
                if below and all(_is_number(v) for v in below):
                    paragraph.alignment = PP_ALIGN.RIGHT

    def _chart(self, slide: Any, box: _Box, spec: SlideChart, number: int) -> None:
        if not spec.categories or not spec.series:
            raise DocumentError(f"Slide {number}: a chart needs categories and at least one series.")
        data = CategoryChartData(number_format=spec.number_format or "General")
        data.categories = spec.categories
        for name, series in spec.series.items():
            if len(series) != len(spec.categories):
                raise DocumentError(
                    f"Slide {number}: series {name!r} has {len(series)} values for {len(spec.categories)} categories."
                )
            data.add_series(name, series)
        chart = slide.shapes.add_chart(
            _CHARTS[spec.type], box.left, box.top, box.width, box.height, data
        ).chart
        chart.font.size = Pt(12)
        round_shape = spec.type in ("pie", "doughnut")
        chart.has_title = bool(spec.title)
        if spec.title:
            chart.chart_title.text_frame.text = spec.title
        chart.has_legend = round_shape or len(spec.series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        plot = chart.plots[0]
        if round_shape or len(spec.categories) * len(spec.series) <= 12:
            plot.has_data_labels = True
            plot.data_labels.show_value = True
            if spec.number_format:
                plot.data_labels.number_format = spec.number_format
                plot.data_labels.number_format_is_linked = False
        if spec.type in ("column", "stacked_column", "bar"):
            plot.gap_width = 60
        if not round_shape:
            chart.value_axis.has_major_gridlines = True
            chart.value_axis.major_gridlines.format.line.color.rgb = pptx.dml.color.RGBColor(0xD9, 0xD9, 0xD9)

    def _image(self, slide: Any, box: _Box, key: str, description: str) -> None:
        try:
            picture = slide.shapes.add_picture(io.BytesIO(self.images[key]), box.left, box.top)
        except (OSError, ValueError, KeyError) as error:
            raise DocumentError(
                "Only PNG, JPEG, GIF, BMP and TIFF images can be placed on a slide."
            ) from error
        scale = min(box.width / picture.width, box.height / picture.height)
        picture.width, picture.height = Emu(int(picture.width * scale)), Emu(int(picture.height * scale))
        picture.left = Emu(box.left + (box.width - picture.width) // 2)
        picture.top = Emu(box.top + (box.height - picture.height) // 2)
        picture._element.nvPicPr.cNvPr.set("descr", description)

    @staticmethod
    def _furniture(slide: Any, layout: Any) -> None:
        """Slide number and footer of the layout. PowerPoint copies them to new slides, python-pptx does not."""
        for shape in layout.placeholders:
            kind = placeholder_type(shape)
            if kind == "sldNum" or (kind == "ftr" and shape.text_frame.text.strip()):
                node = copy.deepcopy(shape._element)
                highest = max(int(n.get("id")) for n in slide.shapes._spTree.iter(qn("p:cNvPr")))
                next(node.iter(qn("p:cNvPr"))).set("id", str(highest + 1))
                slide.shapes._spTree.append(node)

    def save(self, title: str | None = None) -> bytes:
        update_properties(self.pres.core_properties, title, self.is_blank)
        buffer = io.BytesIO()
        self.pres.save(buffer)
        return buffer.getvalue()


def _slots(placeholders: Any) -> list[Any]:
    """Placeholders for real content, from left to right. Small ones are captions or labels."""
    found = [s for s in placeholders if placeholder_type(s) not in _TITLES | _FURNITURE | {"subTitle"}]
    upright = [s for s in found if next(s._element.iter(qn("p:ph"))).get("orient") != "vert"]
    if not upright:
        return []
    largest = max((s.width or 0) * (s.height or 0) for s in upright)
    big = [s for s in upright if (s.width or 0) * (s.height or 0) * 3 >= largest]
    return sorted(big, key=lambda s: (s.left or 0, s.top or 0))


def _text(paragraph: etree._Element) -> str:
    return "".join(node.text or "" for node in paragraph.iter(qn("a:t")))


def _shown(value: Any) -> str:
    return str(value) if isinstance(value, bool) else as_text(value)


def _is_number(value: Any) -> bool:
    if isinstance(value, bool):
        return False
    return isinstance(value, int | float) or bool(
        re.fullmatch(r"[-+−]?[\d.,\s]+\s?[%€$£]?|[-–]", str(value).strip())
    )


def _split_lines(node: etree._Element) -> None:
    """A line break is an element between two runs."""
    text = node.text or ""
    run = node.getparent()
    if "\n" not in text or run.tag != qn("a:r"):
        node.text = _CONTROL.sub("", text)
        return
    pieces = _CONTROL.sub("", text).split("\n")
    for index, piece in enumerate(pieces):
        part = copy.deepcopy(run)
        part.find(qn("a:t")).text = piece
        run.addprevious(part)
        if index < len(pieces) - 1:
            line_break = etree.Element(qn("a:br"))
            properties = run.find(qn("a:rPr"))
            if properties is not None:
                line_break.append(copy.deepcopy(properties))
            run.addprevious(line_break)
    run.getparent().remove(run)


def _blank() -> Any:
    """A plain 16:9 design for requests without a template, built on the standard layouts of python-pptx."""
    pres = pptx.Presentation()
    old_width = pres.slide_width
    pres.slide_width, pres.slide_height = Inches(13.333), Inches(7.5)
    master = pres.slide_master

    theme_part = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
    theme = etree.fromstring(theme_part.blob)
    colors = {
        "dk2": "1F3A5F", "lt2": "F3F5F8", "accent1": "2F6DB5", "accent2": "E07A3F", "accent3": "4BA58A",
        "accent4": "8A6FB0", "accent5": "D9A62E", "accent6": "6B7280",
    }  # fmt: skip
    for name, value in colors.items():
        node = next(theme.iter(qn(f"a:{name}")))
        for child in list(node):
            node.remove(child)
        etree.SubElement(node, qn("a:srgbClr"), val=value)
    theme_part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)

    def place(shape: Any, left: float, top: float, width: float, height: float) -> None:
        shape.left, shape.top, shape.width, shape.height = (Inches(v) for v in (left, top, width, height))

    for holder in (master, *master.slide_layouts):
        for shape in holder.shapes:
            if shape._element.find(f"{qn('p:spPr')}/{qn('a:xfrm')}") is not None:
                shape.left = Emu(shape.left * pres.slide_width // old_width)
                shape.width = Emu(shape.width * pres.slide_width // old_width)

    for shape in master.placeholders:
        kind = placeholder_type(shape)
        if kind == "title":
            place(shape, 0.7, 0.45, 11.93, 0.95)
        elif kind == "body":
            place(shape, 0.7, 1.6, 11.93, 5.0)
        elif kind == "sldNum":
            place(shape, 11.63, 6.85, 1.0, 0.4)
    styles = next(master._element.iter(qn("p:txStyles")))
    title = styles.find(f"{qn('p:titleStyle')}/{qn('a:lvl1pPr')}")
    title.set("algn", "l")
    properties = title.find(qn("a:defRPr"))
    properties.set("sz", "3000")
    properties.set("b", "1")
    next(properties.iter(qn("a:schemeClr"))).set("val", "tx2")
    for level, size in enumerate((2000, 1800, 1600, 1400, 1400), 1):
        styles.find(f"{qn('p:bodyStyle')}/{qn(f'a:lvl{level}pPr')}/{qn('a:defRPr')}").set("sz", str(size))

    for layout in master.slide_layouts:
        kind = layout._element.get("type")
        shapes = {s.placeholder_format.idx: s for s in layout.placeholders}
        if kind in ("title", "secHead"):
            background = parse_xml(
                f'<p:bg {nsdecls("p", "a")}><p:bgPr><a:solidFill><a:schemeClr val="tx2"/></a:solidFill>'
                "<a:effectLst/></p:bgPr></p:bg>"
            )
            layout._element.cSld.insert(0, background)
            place(shapes[0], 0.9, 2.1, 11.5, 1.6)
            place(shapes[1], 0.9, 3.85, 11.5, 1.2)
            _relook(shapes[0], 4000 if kind == "title" else 3400, "bg1", "b", bold=True)
            _relook(shapes[1], 2000, "bg2", "t")
            for index in (10, 11, 12):
                shapes[index]._element.getparent().remove(shapes[index]._element)
        elif kind == "twoObj":
            place(shapes[1], 0.7, 1.6, 5.8, 5.0)
            place(shapes[2], 6.83, 1.6, 5.8, 5.0)
            for index in (1, 2):
                for level, size in enumerate((1800, 1600, 1400, 1400, 1400), 1):
                    for node in shapes[index]._element.iter(qn(f"a:lvl{level}pPr")):
                        node.find(qn("a:defRPr")).set("sz", str(size))
    return pres


def _relook(shape: Any, size: int, color: str, anchor: str, bold: bool = False) -> None:
    body = shape.text_frame._txBody
    body.find(qn("a:bodyPr")).set("anchor", anchor)
    styles = body.find(qn("a:lstStyle"))
    for child in list(styles):
        styles.remove(child)
    level = etree.SubElement(styles, qn("a:lvl1pPr"), marL="0", indent="0", algn="l")
    etree.SubElement(level, qn("a:buNone"))
    properties = etree.SubElement(level, qn("a:defRPr"), sz=str(size), b=str(int(bold)), cap="none")
    etree.SubElement(etree.SubElement(properties, qn("a:solidFill")), qn("a:schemeClr"), val=color)

"""Showing Word documents to a model: numbered blocks with styles, plus everything that plain text hides."""

from __future__ import annotations

import io
import re
from collections import Counter
from collections.abc import Iterator
from dataclasses import dataclass, field

import docx
from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from lxml import etree

from .errors import DocumentError
from .package import OfficeFile
from .placeholders import tokens

_EMU_PER_CM = 360_000
_MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_ALTERNATE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


@dataclass
class Block:
    number: int
    element: etree._Element
    kind: str  # paragraph or table
    control: str | None = None  # Name of the surrounding content control


@dataclass
class Word:
    file: OfficeFile
    doc: Document
    blocks: list[Block] = field(default_factory=list)

    @classmethod
    def load(cls, file: OfficeFile) -> Word:
        try:
            doc = docx.Document(io.BytesIO(file.data))
        except Exception as error:
            raise DocumentError(f"{file.name} cannot be read as a Word document: {error}") from error
        word = cls(file, doc)
        for element, control in _body_blocks(doc.element.body):
            kind = "table" if element.tag == qn("w:tbl") else "paragraph"
            word.blocks.append(Block(len(word.blocks) + 1, element, kind, control))
        return word

    def style_name(self, paragraph: etree._Element) -> str:
        return Paragraph(paragraph, self.doc._body).style.name or "Normal"


def _body_blocks(
    parent: etree._Element, control: str | None = None
) -> Iterator[tuple[etree._Element, str | None]]:
    for child in parent:
        if child.tag in (qn("w:p"), qn("w:tbl")):
            yield child, control
        elif child.tag == qn("w:sdt"):
            content = child.find(qn("w:sdtContent"))
            if content is not None:
                yield from _body_blocks(content, control_name(child) or control)
        elif child.tag in (qn("w:ins"), qn("w:customXml"), qn("w:smartTag")):
            yield from _body_blocks(child, control)


def control_name(sdt: etree._Element) -> str | None:
    """The tag or title under which a content control can be filled."""
    properties = sdt.find(qn("w:sdtPr"))
    for name in ("w:tag", "w:alias"):
        node = properties.find(qn(name)) if properties is not None else None
        if node is not None and node.get(qn("w:val")):
            return node.get(qn("w:val"))
    return None


def heading_level(doc: Document, paragraph: etree._Element) -> int | None:
    style = Paragraph(paragraph, doc._body).style
    while style is not None:
        match = re.fullmatch(r"heading ([1-9])", (style.name or "").casefold())
        if match:
            return int(match.group(1))
        level = style.element.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}")
        if level is not None and int(level.get(qn("w:val"), "9")) < 9:
            return int(level.get(qn("w:val"))) + 1
        style = style.base_style
    return None


def _marked(text: str, run: etree._Element) -> str:
    if not text.strip():
        return text
    properties = run.find(qn("w:rPr"))
    if properties is None:
        return text

    def on(name: str) -> bool:
        node = properties.find(qn(name))
        return node is not None and node.get(qn("w:val"), "1") not in ("0", "false", "none")

    lead, trail = text[: len(text) - len(text.lstrip())], text[len(text.rstrip()) :]
    core = text.strip()
    if on("w:strike"):
        core = f"~~{core}~~"
    if on("w:i"):
        core = f"*{core}*"
    if on("w:b"):
        core = f"**{core}**"
    return f"{lead}{core}{trail}"


def _drawing(node: etree._Element) -> str:
    properties = next(
        iter(node.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr")), None
    )
    extent = next(
        iter(node.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")),
        None,
    )
    name = (properties.get("descr") or properties.get("name") or "") if properties is not None else ""
    size = ""
    if extent is not None:
        width, height = int(extent.get("cx", 0)) / _EMU_PER_CM, int(extent.get("cy", 0)) / _EMU_PER_CM
        size = f", {width:.1f} × {height:.1f} cm"
    is_chart = any("drawingml/2006/chart" in (n.get("uri") or "") for n in node.iter("{*}graphicData"))
    boxes = [
        text
        for box in node.iter(qn("w:txbxContent"))
        if (text := " / ".join(_plain(p) for p in box.iter(qn("w:p")) if _plain(p)))
    ]
    if boxes:
        return f"[text box: {'; '.join(boxes)}]"
    return f"[{'chart' if is_chart else 'image'}: {name}{size}]"


def _plain(paragraph: etree._Element) -> str:
    return "".join(node.text or "" for node in paragraph.iter(qn("w:t")))


def paragraph_text(doc: Document, paragraph: etree._Element) -> str:
    """The text of a paragraph with formatting, links, fields, notes, images and tracked changes marked."""
    relations = doc.part.rels
    out: list[str] = []
    field_state: list[list[str]] = []  # Open complex fields: [phase, instruction, result]

    def emit(text: str) -> None:
        if field_state:
            field_state[-1][2 if field_state[-1][0] == "result" else 1] += text
        else:
            out.append(text)

    def walk(node: etree._Element) -> None:
        for child in node:
            tag = child.tag
            if not isinstance(tag, str) or tag == _ALTERNATE:
                continue
            if tag == qn("w:r"):
                run(child)
            elif tag == qn("w:hyperlink"):
                inner = _plain(child)
                target = child.get(qn("r:id"))
                url = (
                    relations[target].target_ref
                    if target in relations
                    else f"#{child.get(qn('w:anchor'), '')}"
                )
                emit(f"[{inner}]({url})")
            elif tag == qn("w:ins") or tag == qn("w:moveTo"):
                emit("[+")
                walk(child)
                emit("+]")
            elif tag == qn("w:del") or tag == qn("w:moveFrom"):
                emit("[-" + "".join(n.text or "" for n in child.iter(qn("w:delText"), qn("w:t"))) + "-]")
            elif tag == qn("w:fldSimple"):
                emit(f"{{{child.get(qn('w:instr'), '').strip()}: {_plain(child)}}}")
            elif tag == qn("w:commentRangeStart"):
                emit(f"⟦comment {child.get(qn('w:id'))}: ")
            elif tag == qn("w:commentRangeEnd"):
                emit("⟧")
            elif tag.startswith(_MATH):
                emit(f"[formula: {''.join(n.text or '' for n in child.iter(_MATH + 't'))}]")
            elif tag == qn("w:sdt") or tag == qn("w:smartTag") or tag == qn("w:sdtContent"):
                walk(child)

    def run(node: etree._Element) -> None:
        text = ""
        for child in node:
            tag = child.tag
            if tag == qn("w:t"):
                text += child.text or ""
            elif tag == qn("w:tab"):
                text += "\t"
            elif tag == qn("w:br"):
                text += "[page break]" if child.get(qn("w:type")) == "page" else "\n"
            elif tag == qn("w:noBreakHyphen"):
                text += "-"
            elif tag == qn("w:fldChar"):
                emit(_marked(text, node))
                text = ""
                kind = child.get(qn("w:fldCharType"))
                if kind == "begin":
                    field_state.append(["instruction", "", ""])
                elif kind == "separate" and field_state:
                    field_state[-1][0] = "result"
                elif kind == "end" and field_state:
                    _, instruction, result = field_state.pop()
                    emit(f"{{{instruction.strip()}{': ' + result if result else ''}}}")
            elif tag == qn("w:instrText"):
                emit(child.text or "")
            elif tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
                prefix = "" if tag == qn("w:footnoteReference") else "e"
                text += f"[^{prefix}{child.get(qn('w:id'))}]"
            elif tag in (qn("w:drawing"), qn("w:pict"), qn("w:object")):
                text += _drawing(child)
            elif isinstance(tag, str) and tag.endswith("}AlternateContent"):
                choice = child.find("{*}Choice")
                if choice is not None:
                    text += _drawing(choice)
        emit(_marked(text, node))

    walk(paragraph)
    for _, instruction, result in field_state:  # Fields that continue in the next paragraph, such as a TOC
        out.append(result or f"{{{instruction.strip()}}}")
    # Neighbouring runs with the same formatting read as one.
    return "".join(out).replace("****", "")


def _list_info(doc: Document, paragraph: etree._Element) -> str:
    properties = paragraph.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
    style = Paragraph(paragraph, doc._body).style
    while properties is None and style is not None:
        properties = style.element.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
        style = style.base_style
    if properties is None:
        return ""
    number, level = properties.find(qn("w:numId")), properties.find(qn("w:ilvl"))
    if number is None or number.get(qn("w:val")) == "0":
        return ""
    depth = int(level.get(qn("w:val"), "0")) if level is not None else 0
    try:
        numbering = doc.part.numbering_part.element
    except (KeyError, NotImplementedError):
        return ", list"
    found = numbering.xpath(f"w:num[@w:numId='{number.get(qn('w:val'))}']/w:abstractNumId/@w:val")
    kind = (
        numbering.xpath(
            f"w:abstractNum[@w:abstractNumId='{found[0]}']/w:lvl[@w:ilvl='{depth}']/w:numFmt/@w:val"
        )
        if found
        else []
    )
    name = "bullet" if kind and kind[0] == "bullet" else "numbered"
    return f", {name} level {depth + 1}"


def _table_lines(doc: Document, element: etree._Element) -> tuple[str, list[str]]:
    table = Table(element, doc._body)
    rows = []
    for row in element.iterchildren(qn("w:tr")):
        cells = []
        for cell in row.iter(qn("w:tc")):
            if next(cell.iterancestors(qn("w:tbl"))) is not element:
                continue
            merge = cell.find(f"{qn('w:tcPr')}/{qn('w:vMerge')}")
            if merge is not None and merge.get(qn("w:val")) != "restart":
                text = "^"
            else:
                parts = []
                for child in _Cell(cell, table)._tc.iterchildren():
                    if child.tag == qn("w:p"):
                        parts.append(paragraph_text(doc, child))
                    elif child.tag == qn("w:tbl"):
                        inner = _table_lines(doc, child)[1]
                        parts.append("(nested table: " + " ; ".join(inner) + ")")
                    elif child.tag == qn("w:sdt"):
                        parts += [paragraph_text(doc, p) for p in child.iter(qn("w:p"))]
                text = "<br>".join(part for part in parts if part)
            cells.append(text.replace("\n", "<br>").replace("|", "\\|"))
            span = cell.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
            cells += ["<"] * (int(span.get(qn("w:val"), "1")) - 1 if span is not None else 0)
        rows.append("| " + " | ".join(cells) + " |")
    width = max((row.count(" | ") + 1 for row in rows), default=0)
    style = f', style "{table.style.name}"' if table.style is not None else ""
    return f"table with {len(rows)} rows and {width} columns{style}", rows


def _notes(doc: Document, kind: str) -> dict[str, str]:
    for relation in doc.part.rels.values():
        if relation.reltype == kind and not relation.is_external:
            root = etree.fromstring(relation.target_part.blob)
            return {
                node.get(qn("w:id")): " ".join(filter(None, (_plain(p) for p in node.iter(qn("w:p")))))
                for node in root
                if node.get(qn("w:type")) not in ("separator", "continuationSeparator", "continuationNotice")
            }
    return {}


def _headers(doc: Document) -> list[str]:
    lines = []
    for number, section in enumerate(doc.sections, 1):
        prefix = f"Section {number} " if len(doc.sections) > 1 else ""
        for name, part in (
            ("header", section.header), ("footer", section.footer),
            ("first page header", section.first_page_header), ("first page footer", section.first_page_footer),
        ):  # fmt: skip
            if part.is_linked_to_previous:
                continue
            texts = [paragraph_text(doc, p) for p in part._element.iter(qn("w:p"))]
            text = " / ".join(text for text in texts if text.strip())
            if text:
                lines.append(f"{prefix}{name}: {text}")
    return lines


def all_text_roots(doc: Document) -> list[etree._Element]:
    """Body, headers and footers: the parts in which placeholders are filled."""
    roots = [doc.element.body]
    for relation in doc.part.rels.values():
        if relation.reltype in (RT.HEADER, RT.FOOTER) and not relation.is_external:
            roots.append(relation.target_part.element)
    return roots


def placeholders(doc: Document) -> tuple[list[str], list[str]]:
    """({{tokens}}, content controls) that the document offers for filling."""
    found: dict[str, None] = {}
    controls: dict[str, None] = {}
    for root in all_text_roots(doc):
        for paragraph in root.iter(qn("w:p")):
            found.update(dict.fromkeys(tokens(_plain(paragraph))))
        for sdt in root.iter(qn("w:sdt")):
            name = control_name(sdt)
            is_toc = sdt.find(f"{qn('w:sdtPr')}/{qn('w:docPartObj')}") is not None
            if name and not is_toc:
                controls[name] = None
    return list(found), list(controls)


def overview(word: Word) -> str:
    doc, file = word.doc, word.file
    tables = sum(block.kind == "table" for block in word.blocks)
    lines = [f"Word document {file.name}: {len(word.blocks)} blocks, of which {tables} tables"]
    if file.has_macros:
        lines.append("Contains VBA macros (not shown, and not carried over into new files).")
    properties = doc.core_properties
    known = [("title", properties.title), ("author", properties.author), ("subject", properties.subject)]
    if any(value for _, value in known):
        lines.append("Properties: " + ", ".join(f"{name} {value!r}" for name, value in known if value))

    found, controls = placeholders(doc)
    if found:
        lines.append("Template placeholders: " + ", ".join(f"{{{{{token}}}}}" for token in found))
    if controls:
        lines.append("Content controls (fill them through `values`): " + ", ".join(controls))

    outline = []
    used: Counter[str] = Counter()
    for block in word.blocks:
        if block.kind == "paragraph":
            if _plain(block.element).strip():
                used[word.style_name(block.element)] += 1
            level = heading_level(doc, block.element)
            if level and _plain(block.element).strip():
                outline.append(f"  {'  ' * (level - 1)}[{block.number}] {_plain(block.element).strip()}")
    if outline:
        lines += ["Outline ([block number] heading):", *outline[:150]]
        if len(outline) > 150:
            lines.append(f"  and {len(outline) - 150} more headings")
    if used:
        lines.append(
            "Paragraph styles in use: " + ", ".join(f"{name} ({n})" for name, n in used.most_common())
        )
    own = [
        f"{style.name} ({'table' if style.type == 3 else 'character' if style.type == 2 else 'paragraph'})"
        for style in doc.styles
        if style.type in (1, 2, 3)
        and not style.builtin
        and not style.hidden
        and style.name not in used
        and (style.type != 2 or style.element.find(qn("w:link")) is None)
    ]
    if own:
        lines.append("Further own styles: " + ", ".join(own[:60]))

    for number, section in enumerate(doc.sections, 1):
        margins = [section.top_margin, section.right_margin, section.bottom_margin, section.left_margin]
        shown = " / ".join(f"{(m or 0) / _EMU_PER_CM:.1f}" for m in margins)
        width, height = (section.page_width or 0) / _EMU_PER_CM, (section.page_height or 0) / _EMU_PER_CM
        lines.append(
            f"Page {number}: {width:.1f} × {height:.1f} cm, margins top/right/bottom/left {shown} cm"
        )
    lines += _headers(doc)

    comments = [
        f"  {c.comment_id} by {c.author}: {' '.join(c.text.split())}" for c in getattr(doc, "comments", [])
    ]
    if comments:
        lines += ["Comments:", *comments]
    body = doc.element.body
    insertions, deletions = len(list(body.iter(qn("w:ins")))), len(list(body.iter(qn("w:del"))))
    if insertions or deletions:
        lines.append(f"Tracked changes: {insertions} insertions [+…+], {deletions} deletions [-…-]")
    for title, kind in (("Footnotes", RT.FOOTNOTES), ("Endnotes", RT.ENDNOTES)):
        notes = _notes(doc, kind)
        if notes:
            lines += [
                f"{title}:",
                *(f"  [^{'e' * (kind == RT.ENDNOTES)}{key}] {text}" for key, text in notes.items()),
            ]
    return "\n".join(lines)


def read(word: Word, start: int, count: int | None, limit: int) -> str:
    total = len(word.blocks)
    if not total:
        return "The document has no content."
    if not 1 <= start <= total:
        raise DocumentError(f"start_block must be between 1 and {total}.")
    end = min(total, start + count - 1) if count else total
    lines, size, control = [], 0, None
    for block in word.blocks[start - 1 : end]:
        if block.kind == "table":
            head, rows = _table_lines(word.doc, block.element)
            text = "\n".join([f"[{block.number}] ({head})", *rows])
        else:
            content = paragraph_text(word.doc, block.element)
            if not content.strip():
                continue
            level = heading_level(word.doc, block.element)
            info = word.style_name(block.element) + _list_info(word.doc, block.element)
            text = f"[{block.number}] ({info}) {'#' * level + ' ' if level else ''}{content}"
        if block.control and block.control != control:
            text = f"(content control {block.control})\n{text}"
        control = block.control
        if lines and size + len(text) > limit:
            lines.append(f"[Stopped because of the length. Continue with start_block={block.number}]")
            break
        if len(text) > limit:
            text = text[:limit] + "\n[This block is longer than the output limit and was cut.]"
        lines.append(text)
        size += len(text)
    head = f"Blocks {start} to {end} of {total}. Format: [number] (style) text"
    return "\n".join([head, *lines])

"""Creating Word documents from Markdown, and filling Word templates."""

from __future__ import annotations

import copy
import io
import re
from collections.abc import Callable, Iterator
from typing import Any

import docx
import docx.enum.text
from docx.enum.style import WD_STYLE_TYPE
from docx.image.exceptions import UnrecognizedImageError
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree
from markdown_it import MarkdownIt
from markdown_it.token import Token

from .docx_read import all_text_roots, control_name
from .errors import DocumentError
from .placeholders import Values, as_text, replace_literals, substitute, tokens

_MARKDOWN = MarkdownIt("commonmark").enable(["table", "strikethrough"])
_PAGE_BREAK = re.compile(
    r"\s*(\[\[?\s*page\s?break\s*\]?\]|\\(newpage|pagebreak)|<!--\s*page\s?break\s*-->)\s*", re.I
)
_TOC = re.compile(r"\s*\[\[?\s*toc\s*\]?\]\s*", re.I)
_LONE = re.compile(r"\s*\{\{[^{}]+\}\}\s*")
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_BULLETS = ("•", "–", "▪")
_ACCENT = RGBColor(0x1F, 0x3A, 0x5F)


def image_ids(markdown: str) -> list[str]:
    """Targets of all images in a Markdown text."""
    found = []
    for token in _MARKDOWN.parse(markdown):
        found += [str(child.attrs.get("src", "")) for child in token.children or [] if child.type == "image"]
    return found


class DocxWriter:
    def __init__(
        self,
        data: bytes | None,
        images: dict[str, bytes] | None = None,
        styles: dict[str, str] | None = None,
        language: str = "de-DE",
    ):
        self.is_blank = data is None
        self.doc = _blank(language) if data is None else docx.Document(io.BytesIO(data))
        self.images = images or {}
        self.warnings: list[str] = []
        self._style_map = {key.casefold(): value for key, value in (styles or {}).items()}
        self._styles = {
            (style.type, (style.name or "").casefold()): style for style in self.doc.styles if style.name
        }
        self._bullet_list: int | None = None
        self._number_list: int | None = None

    # Styles

    def _style(self, kind: WD_STYLE_TYPE, role: str, *names: str):
        """The style for a role: the template's own choice first, then the usual names."""
        chosen = self._style_map.get(role)
        if chosen:
            style = self._styles.get((kind, chosen.casefold()))
            if style is not None:
                return style
            self.warnings.append(f"The template has no style {chosen!r} for {role}.")
            del self._style_map[role]
        return next(
            (self._styles[kind, n.casefold()] for n in names if (kind, n.casefold()) in self._styles), None
        )

    def _paragraph_style(self, role: str, *names: str):
        return self._style(WD_STYLE_TYPE.PARAGRAPH, role, *names)

    # Filling

    def clear(self) -> None:
        """Remove the body but keep page setup, headers, footers and styles."""
        body = self.doc.element.body
        last = body.sectPr
        for child in list(body):
            if child is not last:
                body.remove(child)

    def has_marker(self, name: str) -> bool:
        return any(
            token.casefold() == name
            for p in self.doc.element.body.iter(qn("w:p"))
            for token in tokens(_own_text(p))
        )

    def fill(self, values: Values, always_blocks: str | None = None) -> None:
        for root in all_text_roots(self.doc):
            for control in list(root.iter(qn("w:sdt"))):
                self._fill_control(control, values)
            for row in list(root.iter(qn("w:tr"))):
                self._repeat_row(row, values)
            for paragraph in list(root.iter(qn("w:p"))):
                self._fill_paragraph(paragraph, values, always_blocks=always_blocks)

    def _fill_control(self, control: etree._Element, values: Values) -> None:
        name = control_name(control)
        content = control.find(qn("w:sdtContent"))
        if not name or content is None:
            return
        value = values.lookup(name)
        if not isinstance(value, str | int | float):
            return
        text = as_text(value)
        properties = control.find(qn("w:sdtPr"))
        for node in properties.findall(qn("w:showingPlcHdr")):
            properties.remove(node)
        check = properties.find("{*}checkbox")
        if check is not None:
            on = value is True or text.casefold() in ("true", "ja", "yes", "x", "1")
            state = check.find("{*}checked")
            if state is not None:
                state.set(f"{{{etree.QName(state).namespace}}}val", str(int(on)))
            text = "☒" if on else "☐"
        nodes = list(content.iter(qn("w:t")))
        if nodes:
            nodes[0].text = text
            nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            for node in nodes[1:]:
                node.text = ""
            run = nodes[0].getparent()
            # The grey hint style belongs to the empty state only.
            hint = run.find(f"{qn('w:rPr')}/{qn('w:rStyle')}")
            if hint is not None and hint.get(qn("w:val")) in self._placeholder_style_ids():
                hint.getparent().remove(hint)
            _split_lines(nodes[0])
        else:
            run = OxmlElement("w:r")
            node = OxmlElement("w:t")
            node.text = text
            run.append(node)
            paragraph = next(content.iter(qn("w:p")), None)
            target = paragraph if paragraph is not None else content
            if paragraph is None and control.getparent().tag != qn("w:p"):
                paragraph = OxmlElement("w:p")
                content.append(paragraph)
                target = paragraph
            target.append(run)
            _split_lines(node)

    def _placeholder_style_ids(self) -> set[str]:
        return {s.style_id for (_, name), s in self._styles.items() if name == "placeholder text"}

    def _repeat_row(self, row: etree._Element, values: Values) -> None:
        paragraphs = [p for p in row.iter(qn("w:p")) if next(p.iterancestors(qn("w:tr"))) is row]
        found = [token for p in paragraphs for token in tokens(_own_text(p))]
        repeated = values.list_for(found)
        if not repeated:
            return
        name, entries = repeated
        for index, entry in enumerate(entries):
            new = copy.deepcopy(row)
            row.addprevious(new)
            for paragraph in list(new.iter(qn("w:p"))):
                self._fill_paragraph(paragraph, values, (name, index, entry))
        parent = row.getparent()
        parent.remove(row)
        if not parent.findall(qn("w:tr")):
            parent.getparent().remove(parent)

    def _fill_paragraph(
        self, paragraph: etree._Element, values: Values, item: Any = None, always_blocks: str | None = None
    ) -> None:
        text = _own_text(paragraph)
        found = tokens(text)
        if not found:
            return
        if len(found) == 1 and _LONE.fullmatch(text):
            known, value = values.resolve(found[0], item)
            is_content = always_blocks is not None and found[0].casefold() == always_blocks
            if known and isinstance(value, str) and (is_content or "\n" in value.strip()):
                self._replace_with_blocks(paragraph, value)
                return
        nodes = _own_nodes(paragraph)
        if substitute(nodes, values, item):
            for node in nodes:
                _split_lines(node)

    def _replace_with_blocks(self, paragraph: etree._Element, markdown: str) -> None:
        style = Paragraph(paragraph, self.doc._body).style
        base = style if style is not None and style.name != "Normal" else None
        self._render(markdown, paragraph, base)
        parent = paragraph.getparent()
        section = paragraph.find(f"{qn('w:pPr')}/{qn('w:sectPr')}")
        previous = paragraph.getprevious()
        needs_paragraph = parent.tag == qn("w:tc") and paragraph.getnext() is None
        if section is not None or (needs_paragraph and (previous is None or previous.tag != qn("w:p"))):
            # A section break lives in this paragraph, or the cell would end without the paragraph Word demands.
            for node in _own_nodes(paragraph):
                node.text = ""
        else:
            parent.remove(paragraph)

    def replace(self, replacements: dict[str, str]) -> dict[str, int]:
        counts = dict.fromkeys(replacements, 0)

        def count(old: str) -> None:
            counts[old] += 1

        for root in all_text_roots(self.doc):
            for paragraph in list(root.iter(qn("w:p"))):
                nodes = _own_nodes(paragraph)
                if replace_literals(nodes, replacements, count):
                    for node in nodes:
                        _split_lines(node)
        return counts

    # Markdown

    def append(self, markdown: str, whole_document: bool) -> None:
        body = self.doc.element.body
        end = body.sectPr
        if end is None:
            end = OxmlElement("w:p")
            body.append(end)
        self._render(markdown, end, None, whole_document)
        if end.tag == qn("w:p"):
            body.remove(end)

    def _render(
        self, markdown: str, anchor: etree._Element, base_style, whole_document: bool = False
    ) -> None:
        _Renderer(self, anchor, base_style).run(_CONTROL.sub("", markdown), whole_document)

    def text_width(self) -> int:
        section = self.doc.sections[-1]
        width = (section.page_width or Cm(21)) - (section.left_margin or 0) - (section.right_margin or 0)
        return max(int(width), int(Cm(5)))

    # Lists

    def new_list(self, ordered: bool, start: int = 1, depth: int = 0) -> int:
        """The number id of a list. Bullets share one, every numbered list gets its own and starts afresh."""
        if not ordered and self._bullet_list is not None:
            return self._bullet_list
        numbering = self.doc.part.numbering_part.element
        if not ordered:
            self._bullet_list = numbering.add_num(self._abstract_list(numbering, ordered=False)).numId
            return self._bullet_list
        # A template usually defines only the first level of its numbered list.
        abstract = self._template_numbering() if not depth else None
        if abstract is None:
            if self._number_list is None:
                self._number_list = self._abstract_list(numbering, ordered=True)
            abstract = self._number_list
        num = numbering.add_num(abstract)
        num.add_lvlOverride(ilvl=depth).add_startOverride(start)
        return num.numId

    def _template_numbering(self) -> int | None:
        style = self._paragraph_style("number", "List Number")
        if style is None:
            return None
        node = style.element.find(f"{qn('w:pPr')}/{qn('w:numPr')}/{qn('w:numId')}")
        if node is None:
            return None
        found = self.doc.part.numbering_part.element.xpath(
            f"w:num[@w:numId='{node.get(qn('w:val'))}']/w:abstractNumId/@w:val"
        )
        return int(found[0]) if found else None

    @staticmethod
    def _abstract_list(numbering: etree._Element, ordered: bool) -> int:
        used = [int(value) for value in numbering.xpath("w:abstractNum/@w:abstractNumId")]
        number = max(used, default=-1) + 1
        levels = []
        for level in range(9):
            if ordered:
                kind = ("decimal", "lowerLetter", "lowerRoman")[level % 3]
                look = f'<w:numFmt w:val="{kind}"/><w:lvlText w:val="%{level + 1}."/>'
            else:
                look = f'<w:numFmt w:val="bullet"/><w:lvlText w:val="{_BULLETS[level % 3]}"/>'
            indent = 360 * (level + 1)
            levels.append(
                f'<w:lvl w:ilvl="{level}"><w:start w:val="1"/>{look}<w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{indent}" w:hanging="360"/></w:pPr></w:lvl>'
            )
        node = parse_xml(
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{number}">'
            f'<w:multiLevelType w:val="multilevel"/>{"".join(levels)}</w:abstractNum>'
        )
        first = numbering.find(qn("w:num"))
        if first is not None:
            first.addprevious(node)
        else:
            numbering.append(node)
        return number

    def save(self, title: str | None = None) -> bytes:
        if title:
            self.doc.core_properties.title = title[:255]
        buffer = io.BytesIO()
        self.doc.save(buffer)
        return buffer.getvalue()


class _Renderer:
    """Turns Markdown into Word blocks in front of an anchor element."""

    def __init__(self, writer: DocxWriter, anchor: etree._Element, base_style):
        self.w, self.anchor, self.base_style = writer, anchor, base_style
        self.doc = writer.doc
        self.shift = 0
        self.headings: list[tuple[int, str]] = []

    def run(self, markdown: str, whole_document: bool) -> None:
        stream = _MARKDOWN.parse(markdown)
        levels = [int(token.tag[1]) for token in stream if token.type == "heading_open"]
        has_title = bool(
            whole_document and stream and stream[0].tag == "h1" and levels.count(1) == 1 and len(stream) > 3
        )
        if whole_document and levels:
            rest = levels[1:] if has_title else levels
            self.shift = min(rest, default=1) - 1
        self.headings = [
            (int(token.tag[1]) - self.shift, _plain(stream[index + 1]))
            for index, token in enumerate(stream)
            if token.type == "heading_open" and not (has_title and index == 0)
        ]
        self._blocks(stream, has_title)

    def _paragraph(self, style=None) -> Paragraph:
        element = OxmlElement("w:p")
        self.anchor.addprevious(element)
        paragraph = Paragraph(element, self.doc._body)
        chosen = style if style is not None else self.base_style or self.w._paragraph_style("paragraph")
        if chosen is not None:
            paragraph.style = chosen
        return paragraph

    def _blocks(self, stream: list[Token], has_title: bool) -> None:
        lists: list[tuple[bool, int]] = []  # (ordered, number id) of the open lists
        fresh_item = False
        quote = 0
        index = 0
        while index < len(stream):
            token = stream[index]
            kind = token.type
            if kind == "heading_open":
                level = int(token.tag[1])
                if has_title and index == 0:
                    style = self.w._paragraph_style("title", "Title", "Heading 1")
                else:
                    level = min(max(level - self.shift, 1), 9)
                    style = self.w._paragraph_style(f"heading{level}", f"Heading {level}")
                paragraph = self._paragraph(style)
                if style is None:
                    paragraph.paragraph_format.keep_with_next = True
                self._inline(paragraph, stream[index + 1], bold=style is None)
                index += 3
                continue
            if kind in ("bullet_list_open", "ordered_list_open"):
                ordered = kind.startswith("ordered")
                lists.append(
                    (ordered, self.w.new_list(ordered, int(token.attrs.get("start", 1)), min(len(lists), 8)))
                )
            elif kind in ("bullet_list_close", "ordered_list_close"):
                lists.pop()
            elif kind == "list_item_open":
                fresh_item = True
            elif kind == "blockquote_open":
                quote += 1
            elif kind == "blockquote_close":
                quote -= 1
            elif kind == "paragraph_open":
                self._text_block(stream[index + 1], lists, fresh_item, quote)
                fresh_item = False
                index += 3
                continue
            elif kind in ("fence", "code_block"):
                self._code(token.content.rstrip("\n"))
            elif kind == "hr":
                self._rule()
            elif kind == "html_block":
                if _PAGE_BREAK.fullmatch(token.content):
                    self._paragraph().add_run().add_break(docx.enum.text.WD_BREAK.PAGE)
                elif not token.content.strip().startswith("<!--"):
                    self._paragraph().add_run(token.content.strip())
            elif kind == "table_open":
                end = next(i for i in range(index, len(stream)) if stream[i].type == "table_close")
                self._table(stream[index:end])
                index = end
            index += 1

    def _text_block(self, inline: Token, lists: list[tuple[bool, int]], fresh_item: bool, quote: int) -> None:
        if _PAGE_BREAK.fullmatch(inline.content):
            self._paragraph().add_run().add_break(docx.enum.text.WD_BREAK.PAGE)
            return
        if _TOC.fullmatch(inline.content):
            self._table_of_contents()
            return
        if lists:
            self._list_item(inline, lists, fresh_item)
            return
        if quote:
            style = self.w._paragraph_style("quote", "Quote", "Intense Quote")
            paragraph = self._paragraph(style)
            if style is None:
                paragraph.paragraph_format.left_indent = Cm(1)
            self._inline(paragraph, inline, italic=style is None)
            return
        self._inline(self._paragraph(), inline)

    def _list_item(self, inline: Token, lists: list[tuple[bool, int]], fresh_item: bool) -> None:
        ordered, number = lists[-1]
        depth = min(len(lists) - 1, 8)
        suffix = f" {depth + 1}" if depth else ""
        role, name = ("number", "List Number") if ordered else ("bullet", "List Bullet")
        style = self.w._paragraph_style(role if not depth else f"{role}{depth + 1}", name + suffix)
        numbered_by_style = (
            style is not None and style.element.find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None
        )
        if not fresh_item:
            # A further paragraph of the same list item: indented, without its own bullet.
            style = self.w._paragraph_style("list", "List Paragraph", "List Continue")
            paragraph = self._paragraph(style)
            paragraph.paragraph_format.left_indent = Cm(0.635 * (depth + 1))
        elif numbered_by_style and not ordered:
            paragraph = self._paragraph(style)
        else:
            fallback = self.w._paragraph_style("list", "List Paragraph")
            paragraph = self._paragraph(style if ordered and not depth and numbered_by_style else fallback)
            properties = paragraph._p.get_or_add_pPr().get_or_add_numPr()
            properties.get_or_add_ilvl().val = depth
            properties.get_or_add_numId().val = number
        if paragraph.style is None or paragraph.style.name in ("Normal", "List Paragraph"):
            paragraph.paragraph_format.space_after = Pt(3)
        self._inline(paragraph, inline)

    def _code(self, code: str) -> None:
        style = self.w._paragraph_style("code", "Code", "HTML Preformatted", "Source Code")
        paragraph = self._paragraph(style)
        for number, line in enumerate(code.split("\n")):
            run = paragraph.add_run()
            if number:
                run.add_break()
            run.add_text(line)
            if style is None:
                run.font.name, run.font.size = "Consolas", Pt(9)
        if style is None:
            shade = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F3F4F6"/>')
            paragraph._p.get_or_add_pPr().insert_element_before(
                shade, "w:tabs", "w:suppressAutoHyphens", "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr"
            )

    def _rule(self) -> None:
        border = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A6A6A6"/></w:pBdr>'
        )
        self._paragraph()._p.get_or_add_pPr().insert_element_before(
            border, "w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr"
        )

    def _table_of_contents(self) -> None:
        """A real table of contents. Word fills in page numbers, until then the headings are listed."""
        entries = [entry for entry in self.headings if entry[0] <= 3] or [(1, "")]
        for index, (level, text) in enumerate(entries):
            paragraph = self._paragraph(self.w._paragraph_style(f"toc{level}", f"TOC {level}"))
            if self.w._paragraph_style(f"toc{level}", f"TOC {level}") is None:
                paragraph.paragraph_format.left_indent = Cm(0.6 * (level - 1))
                paragraph.paragraph_format.space_after = Pt(2)
            if index == 0:
                _field_part(paragraph, "begin", dirty=True)
                instruction = OxmlElement("w:instrText")
                instruction.text = ' TOC \\o "1-3" \\h \\z \\u '
                instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                paragraph.add_run()._r.append(instruction)
                _field_part(paragraph, "separate")
            paragraph.add_run(text)
            if index == len(entries) - 1:
                _field_part(paragraph, "end")

    def _table(self, stream: list[Token]) -> None:
        rows: list[list[Token]] = []
        aligns: list[str] = []
        for index, token in enumerate(stream):
            if token.type == "tr_open":
                rows.append([])
            elif token.type in ("th_open", "td_open"):
                rows[-1].append(stream[index + 1])
                if len(rows) == 1:
                    aligns.append(str(token.attrs.get("style", "")).removeprefix("text-align:"))
        columns = len(rows[0])
        element = parse_xml(
            f'<w:tbl {nsdecls("w")}><w:tblPr><w:tblW w:type="pct" w:w="5000"/>'
            '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" '
            'w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid/></w:tbl>'
        )
        self.anchor.addprevious(element)
        table = Table(element, self.doc._body)
        lengths = [
            max((min(len(_plain(row[c])), 60) for row in rows if c < len(row)), default=1) + 4
            for c in range(columns)
        ]
        for length in lengths:
            table.add_column(Emu(self.w.text_width() * length // sum(lengths)))
        style = self.w._style(WD_STYLE_TYPE.TABLE, "table", *self._table_styles())
        if style is not None:
            table.style = style
        cell_style = self.w._paragraph_style("tabletext", "Table Text", "Tabellentext")
        for row_index, row in enumerate(rows):
            cells = table.add_row().cells
            properties = table.rows[-1]._tr.get_or_add_trPr()
            properties.append(OxmlElement("w:cantSplit"))
            if row_index == 0:
                properties.append(OxmlElement("w:tblHeader"))
            for column, inline in enumerate(row[:columns]):
                paragraph = cells[column].paragraphs[0]
                if cell_style is not None:
                    paragraph.style = cell_style
                else:
                    paragraph.paragraph_format.space_after = Pt(0)
                if aligns[column] in ("right", "center"):
                    names = docx.enum.text.WD_ALIGN_PARAGRAPH
                    paragraph.alignment = names.RIGHT if aligns[column] == "right" else names.CENTER
                self._inline(paragraph, inline, bold=row_index == 0 and style is None)
        if style is None:
            element.tblPr.append(
                parse_xml(
                    f"<w:tblBorders {nsdecls('w')}>"
                    + "".join(
                        f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
                        for side in ("top", "left", "bottom", "right", "insideH", "insideV")
                    )
                    + "</w:tblBorders>"
                )
            )
        gap = self._paragraph()
        gap.paragraph_format.space_after = Pt(4)

    def _table_styles(self) -> Iterator[str]:
        if self.w.is_blank:
            yield "Clean Table"
        # The look that the template already uses for its own tables fits best.
        for node in self.doc.element.body.iter(qn("w:tblStyle")):
            found = next((s for s in self.doc.styles if s.style_id == node.get(qn("w:val"))), None)
            if found is not None and found.name:
                yield found.name
        for style in self.doc.styles:
            if style.type == WD_STYLE_TYPE.TABLE and not style.builtin and style.name:
                yield style.name
        yield "Table Grid"

    # Text

    def _inline(self, paragraph: Paragraph, inline: Token, bold: bool = False, italic: bool = False) -> None:
        state = {"strong": int(bold), "em": int(italic), "s": 0}
        link: str | None = None

        def write(text: str, code: bool = False) -> None:
            if not text:
                return
            run = paragraph.add_run(text)
            run.bold = True if state["strong"] else None
            run.italic = True if state["em"] else None
            run.font.strike = True if state["s"] else None
            if code:
                run.font.name = "Consolas"
            if link:
                self._link(paragraph, run, link)

        for token in inline.children or []:
            kind = token.type
            if kind == "text":
                write(token.content)
            elif kind == "code_inline":
                write(token.content, code=True)
            elif kind.endswith("_open") and kind[:-5] in state:
                state[kind[:-5]] += 1
            elif kind.endswith("_close") and kind[:-6] in state:
                state[kind[:-6]] -= 1
            elif kind == "link_open":
                link = str(token.attrs.get("href", ""))
            elif kind == "link_close":
                link = None
            elif kind == "softbreak":
                write(" ")
            elif kind == "hardbreak":
                paragraph.add_run().add_break()
            elif kind == "image":
                self._image(paragraph, token)
            elif kind == "html_inline":
                if re.fullmatch(r"<br\s*/?>", token.content, re.I):
                    paragraph.add_run().add_break()
                elif not re.fullmatch(
                    r"</?(u|b|i|em|strong|span|sub|sup|p|div)\b[^>]*>", token.content, re.I
                ):
                    write(token.content)

    def _link(self, paragraph: Paragraph, run, url: str) -> None:
        if not url.startswith(("http://", "https://", "mailto:")):
            return
        relation = self.doc.part.relate_to(url, RT.HYPERLINK, is_external=True)
        node = OxmlElement("w:hyperlink")
        node.set(qn("r:id"), relation)
        run._r.addprevious(node)
        node.append(run._r)
        style = self.w._styles.get((WD_STYLE_TYPE.CHARACTER, "hyperlink"))
        if style is not None:
            run.style = style
        else:
            run.font.underline = True
            run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)

    def _image(self, paragraph: Paragraph, token: Token) -> None:
        data = self.w.images[str(token.attrs.get("src", ""))]
        try:
            shape = paragraph.add_run().add_picture(io.BytesIO(data))
        except (UnrecognizedImageError, ValueError, KeyError, ZeroDivisionError) as error:
            raise DocumentError(
                "Only PNG, JPEG, GIF, BMP and TIFF images can be placed in a document."
            ) from error
        limit = self.w.text_width()
        if shape.width > limit:
            shape.height = Emu(shape.height * limit // shape.width)
            shape.width = Emu(limit)
        tallest = int(Cm(20))
        if shape.height > tallest:
            shape.width = Emu(shape.width * tallest // shape.height)
            shape.height = Emu(tallest)
        for side in ("distT", "distB", "distL", "distR"):
            shape._inline.set(side, "0")
        shape._inline.docPr.set("descr", token.content or "")


def _plain(inline: Token) -> str:
    return "".join(child.content for child in inline.children or [] if child.type in ("text", "code_inline"))


def _own_nodes(paragraph: etree._Element) -> list[etree._Element]:
    """Text nodes of this paragraph, without those of text boxes that are anchored in it."""
    return [t for t in paragraph.iter(qn("w:t")) if next(t.iterancestors(qn("w:p"))) is paragraph]


def _own_text(paragraph: etree._Element) -> str:
    return "".join(node.text or "" for node in _own_nodes(paragraph))


def _split_lines(node: etree._Element) -> None:
    """Line breaks and tabs are elements in Word, not characters."""
    text = node.text or ""
    if text != text.strip():
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    if "\n" not in text and "\t" not in text:
        node.text = _CONTROL.sub("", text)
        return
    make: dict[str, Callable] = {"\n": lambda: OxmlElement("w:br"), "\t": lambda: OxmlElement("w:tab")}
    for piece in re.split(r"([\n\t])", _CONTROL.sub("", text)):
        if piece in make:
            node.addprevious(make[piece]())
        elif piece:
            part = OxmlElement("w:t")
            part.text = piece
            part.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            node.addprevious(part)
    node.getparent().remove(node)


def _field_part(paragraph: Paragraph, kind: str, dirty: bool = False) -> None:
    node = OxmlElement("w:fldChar")
    node.set(qn("w:fldCharType"), kind)
    if dirty:
        node.set(qn("w:dirty"), "true")
    paragraph.add_run()._r.append(node)


def _simple_field(paragraph: Paragraph, instruction: str) -> None:
    _field_part(paragraph, "begin")
    node = OxmlElement("w:instrText")
    node.text = f" {instruction} "
    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    paragraph.add_run()._r.append(node)
    _field_part(paragraph, "separate")
    paragraph.add_run("1")
    _field_part(paragraph, "end")


def _blank(language: str):
    """A plain, modern A4 document for requests without a template."""
    doc = docx.Document()
    doc.core_properties.author = doc.core_properties.comments = ""
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.5)
    section.top_margin, section.bottom_margin = Cm(2.5), Cm(2)

    defaults = doc.styles.element.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}")
    for node in defaults.findall(qn("w:lang")):
        node.set(qn("w:val"), language)

    def font(name: str, size: float, color: RGBColor | None = None, bold: bool | None = None) -> Any:
        style = doc.styles[name]
        fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        for key in list(fonts.attrib):
            del fonts.attrib[key]
        for key in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            fonts.set(qn(key), "Calibri")
        style.font.size = Pt(size)
        style.font.bold = bold
        if color is not None:
            style.font.color.rgb = color
        return style

    normal = font("Normal", 11)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.12
    title = font("Title", 26, _ACCENT, bold=True)
    title.paragraph_format.space_after = Pt(14)
    for border in title.element.iter(qn("w:pBdr")):
        border.getparent().remove(border)
        break
    for level, size, before in ((1, 17, 20), (2, 14, 14), (3, 12, 12), (4, 11, 10)):
        heading = font(f"Heading {level}", size, _ACCENT, bold=True)
        heading.font.italic = False
        heading.paragraph_format.space_before = Pt(before)
        heading.paragraph_format.space_after = Pt(4)
    for name in ("List Bullet", "List Bullet 2", "List Bullet 3", "List Number", "List Paragraph"):
        doc.styles[name].paragraph_format.space_after = Pt(3)
    quote = doc.styles["Quote"]
    quote.font.color.rgb = RGBColor(0x55, 0x5B, 0x66)
    quote.paragraph_format.left_indent = Cm(0.8)

    line = '<w:{0} w:val="single" w:sz="4" w:space="0" w:color="C9CED6"/>'
    doc.styles.element.append(
        parse_xml(
            f'<w:style {nsdecls("w")} w:type="table" w:customStyle="1" w:styleId="CleanTable">'
            '<w:name w:val="Clean Table"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>'
            f"{line.format('top')}{line.format('bottom')}{line.format('insideH')}</w:tblBorders>"
            '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
            '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>'
            '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr>'
            '<w:shd w:val="clear" w:color="auto" w:fill="1F3A5F"/></w:tcPr></w:tblStylePr></w:style>'
        )
    )
    footer = section.footer.paragraphs[0]
    footer.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.RIGHT
    _simple_field(footer, "PAGE")
    footer.add_run(" / ")
    _simple_field(footer, "NUMPAGES")
    for run in footer.runs:
        run.font.size = Pt(9)
    return doc

"""Reading and writing Office files as zip packages of XML parts.

Working on the parts directly keeps everything a template contains, including things that the higher level
libraries would drop when they save (shapes, slicers, form controls, newer conditional formats).
"""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from dataclasses import dataclass
from datetime import UTC, datetime
from typing import Any

from lxml import etree

from .errors import DocumentError

CT = "http://schemas.openxmlformats.org/package/2006/content-types"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MAX_PARTS = 10_000
_MAX_CELLS = 2_000_000  # Every cell costs about 1 KB of memory while a workbook is open.

MIME = {
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}
# Content type of the main part in each family, for the plain, non-template and macro-free file.
_PLAIN_MAIN = {kind: f"{mime}.main+xml" for kind, mime in MIME.items()}
_MAIN_TYPES = {
    **{main: (kind, False) for kind, main in _PLAIN_MAIN.items()},
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml": ("docx", False),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml": ("xlsx", False),
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml": ("pptx", False),
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml": ("pptx", False),
    "application/vnd.ms-word.document.macroEnabled.main+xml": ("docx", True),
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml": ("docx", True),
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml": ("xlsx", True),
    "application/vnd.ms-excel.template.macroEnabled.main+xml": ("xlsx", True),
    "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml": ("pptx", True),
    "application/vnd.ms-powerpoint.template.macroEnabled.main+xml": ("pptx", True),
    "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml": ("pptx", True),
}
_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)


def parse_xml(data: bytes) -> etree._Element:
    try:
        return etree.fromstring(data, _XML_PARSER)
    except etree.XMLSyntaxError as error:
        raise DocumentError(f"The file is damaged: {error}") from error


def to_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


@dataclass(frozen=True)
class OfficeFile:
    """A checked Office file. `data` always has the plain docx, xlsx or pptx type, also for templates."""

    name: str
    kind: str
    data: bytes
    has_macros: bool = False

    @property
    def stem(self) -> str:
        return re.sub(r"\.[A-Za-z]{4}$", "", self.name)


def open_office(name: str, data: bytes, max_unpacked: int = 500 * 1024 * 1024) -> OfficeFile:
    if data[:4] == b"\xd0\xcf\x11\xe0":
        if "EncryptedPackage".encode("utf-16-le") in data:
            raise DocumentError(f"{name} is password protected. Ask the user for a copy without a password.")
        raise DocumentError(
            f"{name} is in the old binary Office format. Ask the user to save it as .docx, .xlsx or .pptx."
        )
    package = Package.load(data, max_unpacked, name)
    main = package.main_part()
    content_type = package.content_type(main) if main else None
    if content_type not in _MAIN_TYPES:
        raise DocumentError(f"{name} is not a Word, Excel or PowerPoint file (.docx, .xlsx, .pptx).")
    if b"purl.oclc.org/ooxml" in package.read(main)[:4096]:
        raise DocumentError(
            f"{name} uses the rare 'Strict Open XML' variant. Ask the user to save it as a normal Office file."
        )
    kind, has_macros = _MAIN_TYPES[content_type]
    if kind == "xlsx" and package.count(b"<c ") > _MAX_CELLS:
        raise DocumentError(f"{name} has more than {_MAX_CELLS:,} cells. Ask the user for a smaller extract.")
    if content_type != _PLAIN_MAIN[kind]:
        package.set_content_type(main, _PLAIN_MAIN[kind])
        data = package.save()
    return OfficeFile(name, kind, data, has_macros)


class Package:
    def __init__(self, parts: dict[str, bytes]):
        self._parts = parts
        self._trees: dict[str, etree._Element] = {}

    @classmethod
    def load(cls, data: bytes, max_unpacked: int = 500 * 1024 * 1024, name: str = "The file") -> Package:
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                infos = [info for info in archive.infolist() if not info.is_dir()]
                if len(infos) > _MAX_PARTS or sum(info.file_size for info in infos) > max_unpacked:
                    raise DocumentError(f"{name} is too large when unpacked.")
                parts = {info.filename.lstrip("/"): archive.read(info) for info in infos}
        except (zipfile.BadZipFile, NotImplementedError, RuntimeError, EOFError) as error:
            raise DocumentError(f"{name} is not a readable Office file.") from error
        for part, content in parts.items():
            # The OOXML standard forbids document type definitions. They only serve entity attacks.
            if part.endswith((".xml", ".rels", ".vml")) and b"<!DOCTYPE" in content[:4096]:
                raise DocumentError(f"{name} contains a forbidden document type definition.")
        if "[Content_Types].xml" not in parts:
            raise DocumentError(f"{name} is not an Office file.")
        return cls(parts)

    def save(self) -> bytes:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for name in sorted(self.names(), key=lambda n: (n != "[Content_Types].xml", n != "_rels/.rels")):
                archive.writestr(name, self.read(name))
        return buffer.getvalue()

    def names(self) -> list[str]:
        return list(dict.fromkeys([*self._parts, *self._trees]))

    def __contains__(self, name: str) -> bool:
        return name in self._parts or name in self._trees

    def read(self, name: str) -> bytes:
        return to_xml(self._trees[name]) if name in self._trees else self._parts[name]

    def count(self, text: bytes) -> int:
        """How often a piece of XML occurs in all parts, without parsing them."""
        return sum(self.read(name).count(text) for name in self.names() if name.endswith(".xml"))

    def write(self, name: str, data: bytes) -> None:
        self._trees.pop(name, None)
        self._parts[name] = data

    def tree(self, name: str) -> etree._Element:
        """The parsed part. Changes to it are saved."""
        if name not in self._trees:
            self._trees[name] = parse_xml(self._parts[name])
        return self._trees[name]

    def add(self, name: str, content: bytes, content_type: str) -> None:
        self.write(name, content)
        self.set_content_type(name, content_type)

    def remove(self, name: str) -> None:
        self._parts.pop(name, None)
        self._trees.pop(name, None)
        types = self.tree("[Content_Types].xml")
        for node in types.findall(f"{{{CT}}}Override"):
            if node.get("PartName", "").lstrip("/") == name:
                types.remove(node)

    def content_type(self, name: str) -> str | None:
        types = self.tree("[Content_Types].xml")
        for node in types.findall(f"{{{CT}}}Override"):
            if node.get("PartName", "").lstrip("/").casefold() == name.casefold():
                return node.get("ContentType")
        extension = posixpath.splitext(name)[1].lstrip(".").casefold()
        for node in types.findall(f"{{{CT}}}Default"):
            if node.get("Extension", "").casefold() == extension:
                return node.get("ContentType")
        return None

    def set_content_type(self, name: str, content_type: str) -> None:
        types = self.tree("[Content_Types].xml")
        for node in types.findall(f"{{{CT}}}Override"):
            if node.get("PartName", "").lstrip("/").casefold() == name.casefold():
                node.set("ContentType", content_type)
                return
        etree.SubElement(types, f"{{{CT}}}Override", PartName=f"/{name}", ContentType=content_type)

    def free_name(self, pattern: str) -> str:
        """The first unused part name for a pattern such as 'xl/worksheets/sheet{}.xml'."""
        number = 1
        while pattern.format(number) in self:
            number += 1
        return pattern.format(number)

    # Relationships

    @staticmethod
    def rels_name(part: str) -> str:
        folder, base = posixpath.split(part)
        return posixpath.join(folder, "_rels", f"{base}.rels")

    def relationships(self, part: str) -> dict[str, tuple[str, str]]:
        """Relationship id -> (short type, target). Internal targets are full part names."""
        name = self.rels_name(part)
        if name not in self:
            return {}
        found = {}
        for node in self.tree(name).findall(f"{{{REL}}}Relationship"):
            target = node.get("Target", "")
            if node.get("TargetMode") != "External":
                joined = posixpath.join("/" + posixpath.dirname(part), target)
                target = posixpath.normpath(joined).lstrip("/")
            found[node.get("Id")] = (node.get("Type", "").rsplit("/", 1)[-1], target)
        return found

    def related(self, part: str, kind: str) -> list[str]:
        return [target for name, target in self.relationships(part).values() if name == kind]

    def relate(self, part: str, kind: str, target: str) -> str:
        name = self.rels_name(part)
        if name not in self:
            self.write(name, f'<Relationships xmlns="{REL}"/>'.encode())
        root = self.tree(name)
        used = {node.get("Id") for node in root}
        number = len(used) + 1
        while f"rId{number}" in used:
            number += 1
        relative = posixpath.relpath("/" + target, "/" + posixpath.dirname(part))
        etree.SubElement(
            root, f"{{{REL}}}Relationship", Id=f"rId{number}", Type=f"{R}/{kind}", Target=relative
        )
        return f"rId{number}"

    def unrelate(self, part: str, target: str) -> None:
        name = self.rels_name(part)
        ids = [key for key, (_, found) in self.relationships(part).items() if found == target]
        if ids:
            root = self.tree(name)
            for node in list(root):
                if node.get("Id") in ids:
                    root.remove(node)

    def main_part(self) -> str | None:
        root = self.rels_name("")
        if root not in self:
            return None
        found = self.related("", "officeDocument")
        return found[0] if found and found[0] in self else None


def update_properties(properties: Any, title: str | None, is_new: bool) -> None:
    """Set the file properties. The blank files of the libraries carry their own author and dates from 2013."""
    now = datetime.now(UTC).replace(tzinfo=None)
    if title:
        properties.title = title[:255]
    if is_new:
        properties.author = properties.last_modified_by = properties.comments = ""
        properties.created = now
    properties.modified = now


def without_macros(file: OfficeFile) -> OfficeFile:
    """New files are plain documents. Office refuses to open them if macro parts are left inside."""
    if not file.has_macros:
        return file
    package = Package.load(file.data)
    for name in package.names():
        kind = (package.content_type(name) or "").casefold()
        if (
            "vbaproject" in kind
            or "vbadata" in kind
            or "keymapcustomizations" in kind
            or "attachedtoolbars" in kind
        ):
            for owner in package.names():
                if not owner.endswith(".rels"):
                    package.unrelate(owner, name)
            package.remove(name)
            if package.rels_name(name) in package:
                package.remove(package.rels_name(name))
    return OfficeFile(file.name, file.kind, package.save(), True)

"""Templates that an admin places in a folder on the server.

A template is any Office file. An optional YAML file with the same name next to it describes the template:

    title: Angebot
    description: Angebot mit Positionstabelle, für Neukunden
    usage: Nettopreise eintragen, die Summen rechnet die Vorlage.
    keep_content: true
    placeholders:
      kunde.name: Firmenname des Kunden
    styles:
      table: Firmentabelle
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml

from .errors import DocumentError

log = logging.getLogger(__name__)
_SUFFIXES = {
    ".docx": "docx", ".dotx": "docx", ".docm": "docx", ".dotm": "docx",
    ".xlsx": "xlsx", ".xltx": "xlsx", ".xlsm": "xlsx", ".xltm": "xlsx",
    ".pptx": "pptx", ".potx": "pptx", ".pptm": "pptx", ".potm": "pptx",
}  # fmt: skip


@dataclass(frozen=True)
class Template:
    name: str
    path: Path
    kind: str
    title: str = ""
    description: str = ""
    usage: str = ""
    keep_content: bool | None = None
    placeholders: dict[str, str] = field(default_factory=dict)
    styles: dict[str, str] = field(default_factory=dict)


class TemplateStore:
    def __init__(self, folder: Path):
        self._folder = folder

    def all(self) -> list[Template]:
        if not self._folder.is_dir():
            return []
        root = self._folder.resolve()
        found = []
        for path in sorted(self._folder.rglob("*")):
            relative = path.relative_to(self._folder)
            hidden = any(part.startswith((".", "~$")) for part in relative.parts)
            if hidden or path.suffix.lower() not in _SUFFIXES or not path.is_file():
                continue
            if not path.resolve().is_relative_to(root):
                log.warning("Template %s points outside of the template folder and is ignored", relative)
                continue
            found.append(self._load(path, relative.as_posix()))
        return found

    @staticmethod
    def _load(path: Path, name: str) -> Template:
        details: dict[str, Any] = {}
        for suffix in (".yaml", ".yml"):
            sidecar = path.with_suffix(suffix)
            if sidecar.is_file():
                try:
                    loaded = yaml.safe_load(sidecar.read_text("utf-8"))
                except (yaml.YAMLError, OSError, UnicodeDecodeError) as error:
                    log.warning("%s cannot be read and is ignored: %s", sidecar, error)
                else:
                    if isinstance(loaded, dict):
                        details = loaded
                break

        def text(key: str) -> str:
            return " ".join(str(details.get(key) or "").split())

        def mapping(key: str) -> dict[str, str]:
            value = details.get(key)
            return {str(k): str(v) for k, v in value.items()} if isinstance(value, dict) else {}

        keep = details.get("keep_content")
        return Template(
            name=name,
            path=path,
            kind=_SUFFIXES[path.suffix.lower()],
            title=text("title"),
            description=text("description"),
            usage=text("usage"),
            keep_content=keep if isinstance(keep, bool) else None,
            placeholders=mapping("placeholders"),
            styles=mapping("styles"),
        )

    def find(self, wanted: str) -> Template | None:
        """By file name, path or title, with or without the file extension."""
        key = wanted.strip().casefold()
        everything = self.all()
        for select in (
            lambda t: {t.name.casefold()},
            lambda t: {t.path.name.casefold(), t.title.casefold()},
            lambda t: {t.path.stem.casefold(), str(Path(t.name).with_suffix("")).casefold()},
        ):
            matches = [template for template in everything if key and key in select(template)]
            if len(matches) > 1:
                names = ", ".join(template.name for template in matches)
                raise DocumentError(f"Several templates match {wanted!r}. Pass one of these names: {names}")
            if matches:
                return matches[0]
        return None

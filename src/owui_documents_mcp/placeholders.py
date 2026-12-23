"""{{placeholders}} in templates, shared by all three formats.

{{name}}         a value, also nested as {{customer.city}}
{{items.price}}  if `items` is a list, the table row with this placeholder repeats for every entry
{{items.#}}      the running number of the entry
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable
from typing import Any

from lxml import etree

from .errors import DocumentError

TOKEN = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_MISSING = object()


def tokens(text: str) -> list[str]:
    return TOKEN.findall(text)


def as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, list | tuple):
        if any(isinstance(entry, dict | list) for entry in value):
            raise DocumentError(
                "A list of objects fills table rows. Put placeholders such as {{items.name}} into one row of a "
                "table in the template."
            )
        return ", ".join(as_text(entry) for entry in value)
    if isinstance(value, dict):
        raise DocumentError(
            f"An object cannot be shown as text. Address its fields, for example {{{{name.{next(iter(value), 'field')}}}}}."
        )
    return str(value)


class Values:
    """The values for one document. Remembers what was used, so that gaps can be reported."""

    def __init__(self, data: dict[str, Any] | None):
        self.data = data or {}
        self.used: set[str] = set()
        self.unfilled: set[str] = set()

    def lookup(self, token: str, item: tuple[str, int, Any] | None = None) -> Any:
        """The value for a token, or the _MISSING marker. `item` is (list name, index, entry) inside a row."""
        if item and _head(token) == item[0].casefold() and "." in token:
            _, index, entry = item
            field = token.split(".", 1)[1].strip()
            if field == "#":
                return index + 1
            return _walk(entry, field)
        found = _walk(self.data, token)
        if found is not _MISSING:
            self.used.add(_head(token))
        return found

    def resolve(self, token: str, item: tuple[str, int, Any] | None = None) -> tuple[bool, Any]:
        value = self.lookup(token, item)
        if value is _MISSING:
            self.unfilled.add(token)
            return False, None
        return True, value

    def list_for(self, row_tokens: Iterable[str]) -> tuple[str, list[Any]] | None:
        """The list that a row with these tokens repeats over."""
        names = {}
        for token in row_tokens:
            if "." in token:
                entries = _walk(self.data, token.split(".", 1)[0])
                if isinstance(entries, list):
                    names[_head(token)] = entries
        if len(names) > 1:
            raise DocumentError(
                f"One table row can repeat over one list only, found {', '.join(sorted(names))}."
            )
        for name, entries in names.items():
            self.used.add(name)
            return name, entries
        return None

    def unused(self) -> list[str]:
        return [key for key in self.data if key.casefold() not in self.used]


def _head(token: str) -> str:
    return token.split(".", 1)[0].strip().casefold()


def _walk(data: Any, path: str) -> Any:
    if isinstance(data, dict):
        folded = {str(key).strip().casefold(): value for key, value in data.items()}
        if path.casefold() in folded:
            return folded[path.casefold()]
        head, dot, rest = path.partition(".")
        if dot and head.strip().casefold() in folded:
            return _walk(folded[head.strip().casefold()], rest.strip())
    return _MISSING


def replace_spans(nodes: list[etree._Element], spans: list[tuple[int, int, str]]) -> None:
    """Replace character spans in text that is spread over several nodes (runs).

    Office splits text into runs at will, so one placeholder often lies in several nodes. The new text takes the
    formatting of the run in which the span starts.
    """
    for start, end, new in sorted(spans, reverse=True):
        position = 0
        for node in nodes:
            text = node.text or ""
            left, right = max(start - position, 0), min(end - position, len(text))
            starts_here = position <= start < position + len(text)
            if starts_here or left < right:
                node.text = text[:left] + (new if starts_here else "") + text[max(right, left) :]
            position += len(text)


def substitute(nodes: list[etree._Element], values: Values, item: tuple[str, int, Any] | None = None) -> bool:
    """Fill all placeholders in the text of these nodes. Unknown ones stay visible."""
    text = "".join(node.text or "" for node in nodes)
    spans = []
    for match in TOKEN.finditer(text):
        found, value = values.resolve(match.group(1), item)
        if found:
            spans.append((match.start(), match.end(), as_text(value)))
    replace_spans(nodes, spans)
    return bool(spans)


def replace_literals(
    nodes: list[etree._Element], replacements: dict[str, str], count: Callable[[str], None]
) -> bool:
    """Replace exact text, for example to correct a finished document."""
    changed = False
    for old, new in replacements.items():
        if not old:
            raise DocumentError("The text to replace must not be empty.")
        text = "".join(node.text or "" for node in nodes)
        spans, position = [], text.find(old)
        while position >= 0:
            spans.append((position, position + len(old), new))
            count(old)
            position = text.find(old, position + len(old))
        replace_spans(nodes, spans)
        changed = changed or bool(spans)
    return changed

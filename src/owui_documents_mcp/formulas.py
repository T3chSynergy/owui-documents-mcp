"""Excel formulas: checking what a model wrote, showing what a file holds, moving references."""

from __future__ import annotations

import re
from collections.abc import Callable

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token
from openpyxl.utils import column_index_from_string, get_column_letter

from .errors import DocumentError

# Files always store English names. Models that chat in German like to write the German ones.
_GERMAN = {
    "SUMME": "SUM", "SUMMEWENN": "SUMIF", "SUMMEWENNS": "SUMIFS", "SUMMENPRODUKT": "SUMPRODUCT",
    "MITTELWERT": "AVERAGE", "MITTELWERTWENN": "AVERAGEIF", "MITTELWERTWENNS": "AVERAGEIFS",
    "ANZAHL": "COUNT", "ANZAHL2": "COUNTA", "ANZAHLLEEREZELLEN": "COUNTBLANK", "ZÄHLENWENN": "COUNTIF",
    "ZÄHLENWENNS": "COUNTIFS", "WENN": "IF", "WENNS": "IFS", "WENNFEHLER": "IFERROR", "WENNNV": "IFNA",
    "UND": "AND", "ODER": "OR", "NICHT": "NOT", "WAHR": "TRUE", "FALSCH": "FALSE", "SVERWEIS": "VLOOKUP",
    "WVERWEIS": "HLOOKUP", "XVERWEIS": "XLOOKUP", "VERWEIS": "LOOKUP", "VERGLEICH": "MATCH",
    "XVERGLEICH": "XMATCH", "BEREICH.VERSCHIEBEN": "OFFSET", "INDIREKT": "INDIRECT", "RUNDEN": "ROUND",
    "AUFRUNDEN": "ROUNDUP", "ABRUNDEN": "ROUNDDOWN", "GANZZAHL": "INT", "KÜRZEN": "TRUNC", "REST": "MOD",
    "POTENZ": "POWER", "WURZEL": "SQRT", "HEUTE": "TODAY", "JETZT": "NOW", "DATUM": "DATE", "JAHR": "YEAR",
    "MONAT": "MONTH", "TAG": "DAY", "WOCHENTAG": "WEEKDAY", "KALENDERWOCHE": "WEEKNUM",
    "ISOKALENDERWOCHE": "ISOWEEKNUM", "MONATSENDE": "EOMONTH", "EDATUM": "EDATE", "DATEDIF": "DATEDIF",
    "NETTOARBEITSTAGE": "NETWORKDAYS", "ARBEITSTAG": "WORKDAY", "LINKS": "LEFT", "RECHTS": "RIGHT",
    "TEIL": "MID", "LÄNGE": "LEN", "FINDEN": "FIND", "SUCHEN": "SEARCH", "ERSETZEN": "REPLACE",
    "WECHSELN": "SUBSTITUTE", "GLÄTTEN": "TRIM", "GROSS": "UPPER", "KLEIN": "LOWER", "VERKETTEN": "CONCATENATE",
    "TEXTKETTE": "CONCAT", "TEXTVERKETTEN": "TEXTJOIN", "WERT": "VALUE", "KGRÖSSTE": "LARGE",
    "KKLEINSTE": "SMALL", "RANG": "RANK", "TEILERGEBNIS": "SUBTOTAL", "EINDEUTIG": "UNIQUE",
    "SORTIEREN": "SORT", "ZEILE": "ROW", "SPALTE": "COLUMN", "ZEILEN": "ROWS", "SPALTEN": "COLUMNS",
    "ISTLEER": "ISBLANK", "ISTFEHLER": "ISERROR", "ISTZAHL": "ISNUMBER", "RMZ": "PMT", "BW": "PV",
    "ZW": "FV", "NBW": "NPV", "IKV": "IRR", "MAXWENNS": "MAXIFS", "MINWENNS": "MINIFS",
}  # fmt: skip

# Newer functions are stored with a prefix. Without it Excel shows #NAME?.
_PREFIXED = {
    **dict.fromkeys(
        "ACOT ARABIC BASE CEILING.MATH CHOOSECOLS CHOOSEROWS CONCAT DAYS DROP EXPAND FLOOR.MATH "
        "FORMULATEXT HSTACK IFNA IFS ISFORMULA ISOWEEKNUM MAXIFS MINIFS "
        "NUMBERVALUE PDURATION RANDARRAY RRI SEQUENCE SHEET SHEETS SORTBY STDEV.P STDEV.S SWITCH "
        "TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK "
        "WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR RANK.EQ RANK.AVG PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC "
        "QUARTILE.EXC MODE.SNGL MODE.MULT NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV T.TEST T.DIST T.INV "
        "CHISQ.TEST BINOM.DIST CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S FORECAST.LINEAR".split(),
        "_xlfn.",
    ),
    "FILTER": "_xlfn._xlws.",
    "SORT": "_xlfn._xlws.",
}
_SPILLING = {
    "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TEXTSPLIT", "VSTACK", "HSTACK", "TOCOL",
    "TOROW", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "WRAPROWS", "WRAPCOLS", "EXPAND",
}  # fmt: skip
_LAMBDAS = {"LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "ISOMITTED"}
# These reach out to the network or the file system as soon as a program calculates them.
_OUTSIDE = {"WEBSERVICE", "IMAGE", "RTD", "DDE", "CALL", "REGISTER.ID", "STOCKHISTORY"}

# The bracketed file name in [1]Sheet!A1 or 'http://host/[book.xlsx]Sheet'!A1, but not Table[Column]
_OTHER_BOOK = re.compile(r"\[([^\[\]]+)\][^\[\]'!,()]*'?!")

_CELL = r"(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})"
_REFERENCE = re.compile(
    rf"^(?P<sheet>(?:'(?:[^']|'')+'|[^'!]+)!)?(?:{_CELL}(?::{_CELL})?"
    r"|(?P<rows>\$?[0-9]{1,7}:\$?[0-9]{1,7})|(?P<cols>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}))(?P<spill>#?)$"
)


def _items(formula: str) -> list[Token]:
    return Tokenizer(formula).items


def _function(token: Token) -> str | None:
    if token.type == Token.FUNC and token.subtype == Token.OPEN:
        return token.value[:-1]
    return None


def _is_range(token: Token) -> bool:
    return token.type == Token.OPERAND and token.subtype == Token.RANGE


def prepare(formula: str, where: str) -> tuple[str, str | None]:
    """Turn a formula written by a model into its stored form. Returns it with an optional warning."""
    try:
        items = _items(formula)
    except Exception as error:
        raise DocumentError(f"{where}: {formula!r} is not a valid formula ({error}).") from error
    if not items:
        raise DocumentError(f"{where}: the formula is empty.")

    opened: list[str] = []
    result, warning = [], None
    for token in items:
        value = token.value
        if token.subtype == Token.OPEN:
            opened.append(token.type)
            if name := _function(token):
                bare = re.sub(r"^(_XLFN\.|_XLWS\.)+", "", name.upper())
                prefix = _PREFIXED.get(bare, "_xlfn." if bare != name.upper() else "")
                if bare in _GERMAN and _GERMAN[bare] != bare:
                    raise DocumentError(
                        f"{where}: formulas need English function names. Use {_GERMAN[bare]} instead of {bare}, "
                        "with commas between arguments. Excel shows them in the user's language."
                    )
                if bare in _OUTSIDE:
                    raise DocumentError(f"{where}: {bare} is not allowed because it contacts other systems.")
                if bare in _LAMBDAS:
                    raise DocumentError(f"{where}: {bare} cannot be written. Use helper cells instead.")
                if bare in _SPILLING:
                    warning = (
                        f"{where}: {bare} returns several cells. Excel may show only the first one until the "
                        "user confirms the formula once. Prefer ordinary formulas where possible."
                    )
                value = f"{prefix}{bare}("
        elif token.subtype == Token.CLOSE:
            if not opened:
                raise DocumentError(f"{where}: {formula!r} has unbalanced brackets.")
            opened.pop()
        elif token.type == Token.SEP and token.value == ";" and Token.ARRAY not in opened:
            raise DocumentError(f"{where}: separate arguments with commas, not semicolons: {formula!r}")
        elif token.type == Token.OPERAND and token.subtype == Token.ERROR:
            raise DocumentError(f"{where}: the formula contains the error value {token.value}.")
        elif _is_range(token) and (book := _OTHER_BOOK.search(value)) and not book.group(1).isdigit():
            raise DocumentError(f"{where}: a formula cannot refer to another file ({book.group(1)}).")
        result.append(value)
    if opened:
        raise DocumentError(f"{where}: {formula!r} has unbalanced brackets.")
    return "=" + "".join(result), warning


def display(formula: str) -> str:
    """The formula as Excel shows it, without storage prefixes."""
    return re.sub(r"_(xlfn|xlws|xlpm|xludf)\.", "", formula, flags=re.I)


def reaches_outside(formula: str) -> bool:
    upper = display(formula).upper()
    return bool(_OTHER_BOOK.search(formula)) or any(
        re.search(rf"(?<![A-Z0-9.]){re.escape(name)}\(", upper) for name in _OUTSIDE
    )


def _map_ranges(formula: str, change: Callable[[str], str]) -> str:
    try:
        items = _items(formula)
    except Exception:
        return formula
    return "=" + "".join(change(token.value) if _is_range(token) else token.value for token in items)


def pattern(formula: str, row: int, column: int) -> str:
    """A position independent form. Two cells share it exactly when one is a filled-down copy of the other."""

    def corner(fixed_col: str, col: str, fixed_row: str, line: str) -> str:
        index = column_index_from_string(col.upper())
        left = f"C{index}" if fixed_col else f"C[{index - column}]"
        right = f"R{line}" if fixed_row else f"R[{int(line) - row}]"
        return right + left

    def change(reference: str) -> str:
        match = _REFERENCE.match(reference)
        if not match or match.group("rows") or match.group("cols"):
            return reference
        groups = match.groups()
        text = (match.group("sheet") or "") + corner(*groups[1:5])
        return f"{text}:{corner(*groups[5:9])}" if groups[6] else text

    return _map_ranges(formula, change)


def insert_rows(formula: str, own_sheet: str, sheet: str, row: int, count: int) -> str:
    """Adjust a formula in `own_sheet` after `count` rows were inserted below `row` of `sheet`.

    A range that ends exactly at `row` grows with it, because `row` is the repeated line of a template and a
    total such as SUM(D10:D10) must cover all lines.
    """

    def moved(line: int) -> int:
        return line + count if line > row else line

    def change(reference: str) -> str:
        match = _REFERENCE.match(reference)
        if not match or match.group("cols"):
            return reference
        prefix = match.group("sheet") or ""
        target = prefix[:-1].strip("'").replace("''", "'") if prefix else own_sheet
        if target.casefold() != sheet.casefold():
            return reference
        if match.group("rows"):
            first, last = match.group("rows").split(":")
            start, end = int(first.strip("$")), int(last.strip("$"))
            new_end = end + count if end >= row >= start else moved(end)
            return (
                f"{prefix}{'$' * first.startswith('$')}{moved(start)}:{'$' * last.startswith('$')}{new_end}"
            )
        _, c1, col1, r1, row1, c2, col2, r2, row2 = match.groups()[:9]
        text = f"{prefix}{c1}{col1}{r1}{moved(int(row1))}"
        if col2:
            end = int(row2)
            new_end = end + count if end >= row >= int(row1) else moved(end)
            text += f":{c2}{col2}{r2}{new_end}"
        return text + match.group("spill")

    return _map_ranges(formula, change)


def translate(formula: str, down: int, right: int = 0) -> str:
    """Copy a formula by an offset, as filling down in Excel does."""

    def corner(fixed_col: str, col: str, fixed_row: str, line: str) -> str:
        index = column_index_from_string(col.upper()) + (0 if fixed_col else right)
        number = int(line) + (0 if fixed_row else down)
        if index < 1 or number < 1:
            return "#REF!"
        return f"{fixed_col}{get_column_letter(index)}{fixed_row}{number}"

    def change(reference: str) -> str:
        match = _REFERENCE.match(reference)
        if not match or match.group("rows") or match.group("cols"):
            return reference
        groups = match.groups()
        text = (match.group("sheet") or "") + corner(*groups[1:5])
        if groups[6]:
            text += ":" + corner(*groups[5:9])
        return text + match.group("spill")

    return _map_ranges(formula, change)

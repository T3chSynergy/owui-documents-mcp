import pytest

from owui_documents_mcp import formulas
from owui_documents_mcp.errors import DocumentError


@pytest.mark.parametrize(
    ("written", "stored"),
    [
        ("=SUM(A1:A3)", "=SUM(A1:A3)"),
        ("=xlookup(A1,B:B,C:C)", "=_xlfn.XLOOKUP(A1,B:B,C:C)"),
        ("=_xlfn.XLOOKUP(A1,B:B,C:C)", "=_xlfn.XLOOKUP(A1,B:B,C:C)"),
        ('=IF(A1>0,"a;b",SUM({1;2}))', '=IF(A1>0,"a;b",SUM({1;2}))'),
        ("='My Sheet'!A1*2", "='My Sheet'!A1*2"),
    ],
)
def test_prepare(written, stored):
    assert formulas.prepare(written, "S!A1")[0] == stored


@pytest.mark.parametrize(
    ("written", "hint"),
    [
        ("=SUMME(A1:A3)", "Use SUM"),
        ("=SUM(A1;A2)", "commas"),
        ("=SUM(A1", "unbalanced"),
        ('=WEBSERVICE("http://intern/")', "not allowed"),
        ("=LET(x,1,x)", "helper cells"),
        ("=A1+#REF!", "#REF!"),
        ("='http://intern/[a.xlsx]S'!A1", "another file"),
    ],
)
def test_prepare_explains_mistakes(written, hint):
    with pytest.raises(DocumentError, match=hint):
        formulas.prepare(written, "S!A1")


def test_dynamic_arrays_warn():
    formula, warning = formulas.prepare("=UNIQUE(A1:A9)", "S!B1")
    assert formula == "=_xlfn.UNIQUE(A1:A9)"
    assert "S!B1" in warning


def test_pattern_recognises_filled_down_copies():
    first = formulas.pattern("=B2*$C$1+SUM(A$1:A2)", 2, 4)
    assert first == formulas.pattern("=B3*$C$1+SUM(A$1:A3)", 3, 4)
    assert first != formulas.pattern("=B2*$C$2+SUM(A$1:A3)", 3, 4)


@pytest.mark.parametrize(
    ("before", "after"),
    [
        ("=SUM(D10:D10)", "=SUM(D10:D13)"),  # the repeated row itself grows
        ("=SUM(D2:D9)", "=SUM(D2:D9)"),
        ("=SUM(D2:D20)", "=SUM(D2:D23)"),
        ("=$D$12+D9", "=$D$15+D9"),
        ("=Other!D12+'Tab'!D12", "=Other!D12+'Tab'!D15"),
        ("=SUM($5:$12)+SUM(D:D)", "=SUM($5:$15)+SUM(D:D)"),
        ('=LOG10(5)&"D12"', '=LOG10(5)&"D12"'),
    ],
)
def test_insert_rows(before, after):
    assert formulas.insert_rows(before, "Tab", "Tab", 10, 3) == after


def test_translate():
    assert formulas.translate("=B2*$C$1+T[Menge]", 2) == "=B4*$C$1+T[Menge]"
    assert formulas.translate("=A1", -1) == "=#REF!"


@pytest.mark.parametrize(
    ("formula", "outside"),
    [
        ("[1]Tab!A1", True), ("'http://x/[a.xls]My Tab'!A1", True), ("_xlfn.WEBSERVICE(A1)", True),
        ("SUM(T[Menge])+Tab!A1", False), ("T[[#Totals],[a]]*'My Tab'!B2", False), ("MYIMAGE(A1)", False),
    ],
)  # fmt: skip
def test_reaches_outside(formula, outside):
    assert formulas.reaches_outside(formula) is outside

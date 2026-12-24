using OwuiDocumentsMcp.Excel;

namespace OwuiDocumentsMcp.Tests;

public sealed class FormulaTests
{
    [Theory]
    [InlineData("=SUM(A1:A3)", "SUM(A1:A3)")]
    [InlineData("=xlookup(A1,B:B,C:C)", "_xlfn.XLOOKUP(A1,B:B,C:C)")]
    [InlineData("=_xlfn.XLOOKUP(A1,B:B,C:C)", "_xlfn.XLOOKUP(A1,B:B,C:C)")]
    [InlineData("=AGGREGATE(9,6,A1:A3)", "_xlfn.AGGREGATE(9,6,A1:A3)")]
    [InlineData("=IF(A1>0,\"a;b\",SUM({1;2}))", "IF(A1>0,\"a;b\",SUM({1;2}))")]
    [InlineData("='My Sheet'!A1*2", "'My Sheet'!A1*2")]
    public void Formulas_are_stored_as_excel_expects(string written, string stored) =>
        Assert.Equal(stored, Formulas.Prepare(written, "S!A1").Formula.TrimStart('='));

    [Theory]
    [InlineData("=SUMME(A1:A3)", "Use SUM")]
    [InlineData("=SUM(A1;A2)", "commas")]
    [InlineData("=SUM(A1", "unbalanced")]
    [InlineData("=WEBSERVICE(\"http://intern/\")", "not allowed")]
    [InlineData("=LET(x,1,x)", "helper cells")]
    [InlineData("=A1+#REF!", "#REF!")]
    [InlineData("='http://intern/[a.xlsx]S'!A1", "another file")]
    [InlineData("=UMSATZ(A1)", "UMSATZ")]
    public void Mistakes_are_explained(string written, string hint) =>
        Assert.Contains(hint, Assert.Throws<DocumentException>(() => Formulas.Prepare(written, "S!A1")).Message, StringComparison.Ordinal);

    [Fact]
    public void Dynamic_arrays_warn()
    {
        var (formula, warning) = Formulas.Prepare("=UNIQUE(A1:A9)", "S!B1");
        Assert.Equal("_xlfn.UNIQUE(A1:A9)", formula.TrimStart('='));
        Assert.Contains("S!B1", warning!, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("=SUM(A1:A3*B1:B3)", true)]
    [InlineData("=IF(A:A = 1,2,3)", true)]
    [InlineData("=SUMPRODUCT((A1:A3=\"x\")*B1:B3)", false)]
    [InlineData("=SUM(A1:A3)*B1", false)]
    public void Operators_on_ranges_warn(string formula, bool isWarned) =>
        Assert.Equal(isWarned, Formulas.Prepare(formula, "S!D9").Warning?.Contains("SUMPRODUCT", StringComparison.Ordinal) == true);

    [Fact]
    public void Filled_down_copies_have_the_same_pattern()
    {
        var first = Formulas.Pattern("B2*$C$1+SUM(A$1:A2)", 2, 4);
        Assert.Equal(first, Formulas.Pattern("B3*$C$1+SUM(A$1:A3)", 3, 4));
        Assert.NotEqual(first, Formulas.Pattern("B2*$C$2+SUM(A$1:A3)", 3, 4));
        Assert.Equal(Formulas.Pattern("SUM(B:B)", 1, 4), Formulas.Pattern("SUM(C:C)", 1, 5));
        Assert.NotEqual(Formulas.Pattern("SUM(B:B)", 1, 4), Formulas.Pattern("SUM(B:B)", 1, 5));
    }

    [Theory]
    [InlineData("SUM(D10:D10)", "SUM(D10:D13)")] // Die wiederholte Zeile selbst wächst.
    [InlineData("SUM(D2:D9)", "SUM(D2:D9)")]
    [InlineData("SUM(D2:D20)", "SUM(D2:D23)")]
    [InlineData("$D$12+D9", "$D$15+D9")]
    [InlineData("Other!D12+'Tab'!D12", "Other!D12+'Tab'!D15")]
    [InlineData("SUM($5:$12)+SUM(D:D)", "SUM($5:$15)+SUM(D:D)")]
    [InlineData("LOG10(5)&\"D12\"", "LOG10(5)&\"D12\"")]
    public void References_follow_inserted_rows(string before, string after) =>
        Assert.Equal(after, Formulas.Shift(before, "Tab", LineShift.Insert("Tab", isColumn: false, 10, 3, isRepeat: true)));

    [Fact]
    public void References_follow_a_copy()
    {
        Assert.Equal("B4*$C$1+T[Menge]", Formulas.Translate("B2*$C$1+T[Menge]", 2));
        Assert.Equal("#REF!", Formulas.Translate("A1", -1));
        Assert.Equal("SUM(C:D,$B:$B,S!C:C)", Formulas.Translate("SUM(B:C,$B:$B,S!B:B)", 5, 1));
        Assert.Equal("SUM(4:5,$2:$2)", Formulas.Translate("SUM(2:3,$2:$2)", 2, 1));
    }

    [Theory]
    [InlineData("[1]Tab!A1", true)]
    [InlineData("'http://x/[a.xls]My Tab'!A1", true)]
    [InlineData("_xlfn.WEBSERVICE(A1)", true)]
    [InlineData("SUM(T[Menge])+Tab!A1", false)]
    [InlineData("T[[#Totals],[a]]*'My Tab'!B2", false)]
    [InlineData("MYIMAGE(A1)", false)]
    public void Formulas_that_contact_others_are_recognised(string formula, bool isOutside) =>
        Assert.Equal(isOutside, Formulas.ReachesOutside(formula));
}

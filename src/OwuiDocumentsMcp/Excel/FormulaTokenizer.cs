using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OwuiDocumentsMcp.Excel;

internal enum FormulaPart
{
    Text,
    Number,
    Logical,
    Error,
    Reference,
    Function,
    Group,
    Array,
    Close,
    Separator,
    RowSeparator,
    Prefix,
    Infix,
    Percent,
    Space,
}

/// <summary>Ein Bestandteil einer Formel. Aneinandergehängt ergeben alle wieder die Formel.</summary>
internal readonly record struct FormulaToken(FormulaPart Part, string Value)
{
    public bool Opens => Part is FormulaPart.Function or FormulaPart.Group or FormulaPart.Array;

    public bool IsOperand => Part is FormulaPart.Text or FormulaPart.Number or FormulaPart.Logical or FormulaPart.Error or FormulaPart.Reference;
}

/// <summary>Zerlegt eine Excel-Formel in A1-Schreibweise, ohne führendes "=".</summary>
internal sealed partial class FormulaTokenizer
{
    private static readonly string[] Errors =
        ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!"];

    private readonly string _formula;
    private readonly List<FormulaToken> _tokens = [];
    private readonly Stack<FormulaPart> _open = new();
    private readonly StringBuilder _current = new();
    private int _at;

    private FormulaTokenizer(string formula) => _formula = formula;

    /// <exception cref="FormatException">Die Formel ist nicht lesbar.</exception>
    public static List<FormulaToken> Split(string formula)
    {
        var tokenizer = new FormulaTokenizer(formula.StartsWith('=') ? formula[1..] : formula);
        tokenizer.Run();
        return tokenizer._tokens;
    }

    private void Run()
    {
        while (_at < _formula.Length)
        {
            var sign = _formula[_at];
            if (sign is '+' or '-' && ScientificStart().IsMatch(_current.ToString()))
            {
                _current.Append(sign);
                _at++;
                continue;
            }

            if (",;}) +-*/^&=><%\n\r\t".Contains(sign, StringComparison.Ordinal))
            {
                Finish();
            }

            switch (sign)
            {
                case '"':
                    Expect("");
                    _tokens.Add(new FormulaToken(FormulaPart.Text, Quoted('"')));
                    break;
                case '\'':
                    Expect(":");
                    _current.Append(Quoted('\''));
                    break;
                case '[':
                    _current.Append(Brackets());
                    break;
                case '#':
                    ErrorOrSpill();
                    break;
                case ' ' or '\n' or '\r' or '\t':
                    Space();
                    break;
                case '+' or '-' or '*' or '/' or '^' or '&' or '=' or '>' or '<' or '%':
                    Operator(sign);
                    break;
                case '{':
                    Expect("");
                    Open(FormulaPart.Array, "{");
                    break;
                case '(':
                    var name = FunctionName();
                    Open(name.Length > 0 ? FormulaPart.Function : FormulaPart.Group, name + "(");
                    break;
                case ')' or '}':
                    Close(sign);
                    break;
                case ',' or ';':
                    Separator(sign);
                    break;
                default:
                    _current.Append(sign);
                    _at++;
                    break;
            }
        }

        Finish();
    }

    private void Expect(string allowed)
    {
        if (_current.Length > 0 && !allowed.Contains(_current[^1], StringComparison.Ordinal))
        {
            throw new FormatException($"unexpected character at position {_at + 1}");
        }
    }

    private string Quoted(char quote)
    {
        var start = _at;
        for (_at++; _at < _formula.Length; _at++)
        {
            if (_formula[_at] != quote)
            {
                continue;
            }

            if (_at + 1 < _formula.Length && _formula[_at + 1] == quote)
            {
                _at++;
                continue;
            }

            _at++;
            return _formula[start.._at];
        }

        throw new FormatException(quote == '"' ? "a text is not closed with \"" : "a sheet name is not closed with '");
    }

    private string Brackets()
    {
        var (start, depth) = (_at, 0);
        for (; _at < _formula.Length; _at++)
        {
            depth += _formula[_at] switch { '[' => 1, ']' => -1, _ => 0 };
            if (depth == 0)
            {
                _at++;
                return _formula[start.._at];
            }
        }

        throw new FormatException("a [ is not closed");
    }

    private void ErrorOrSpill()
    {
        var rest = _formula.AsSpan(_at);
        foreach (var error in Errors)
        {
            if (rest.StartsWith(error, StringComparison.OrdinalIgnoreCase))
            {
                Expect("!");
                _tokens.Add(new FormulaToken(FormulaPart.Error, _current + error));
                _current.Clear();
                _at += error.Length;
                return;
            }
        }

        // A1# meint den ganzen Bereich, den eine Formel in A1 füllt.
        if (_current.Length == 0)
        {
            throw new FormatException($"unexpected # at position {_at + 1}");
        }

        _current.Append('#');
        _at++;
    }

    private void Space()
    {
        var start = _at;
        while (_at < _formula.Length && char.IsWhiteSpace(_formula[_at]))
        {
            _at++;
        }

        _tokens.Add(new FormulaToken(FormulaPart.Space, _formula[start.._at]));
    }

    private void Operator(char sign)
    {
        if (_formula.AsSpan(_at) is ['>', '=', ..] or ['<', '=', ..] or ['<', '>', ..])
        {
            _tokens.Add(new FormulaToken(FormulaPart.Infix, _formula.Substring(_at, 2)));
            _at += 2;
            return;
        }

        _at++;
        if (sign == '%')
        {
            _tokens.Add(new FormulaToken(FormulaPart.Percent, "%"));
            return;
        }

        var before = _tokens.FindLast(token => token.Part != FormulaPart.Space);
        var joins = sign is not ('+' or '-')
            || (before.Value is not null && (before.IsOperand || before.Part is FormulaPart.Close or FormulaPart.Percent));
        _tokens.Add(new FormulaToken(joins ? FormulaPart.Infix : FormulaPart.Prefix, sign.ToString()));
    }

    private void Open(FormulaPart part, string value)
    {
        _tokens.Add(new FormulaToken(part, value));
        _open.Push(part);
        _at++;
    }

    private void Close(char sign)
    {
        if (!_open.TryPop(out var opened) || opened == FormulaPart.Array != (sign == '}'))
        {
            throw new FormatException("the brackets are unbalanced");
        }

        _tokens.Add(new FormulaToken(FormulaPart.Close, sign.ToString()));
        _at++;
    }

    /// <summary>In A1:INDEX(…) ist nur der Teil nach dem Doppelpunkt der Funktionsname.</summary>
    private string FunctionName()
    {
        var name = _current.ToString();
        var cut = name.LastIndexOf(':');
        if (cut >= 0 && !name[(cut + 1)..].Contains('\''))
        {
            _current.Length = cut;
            Finish();
            _tokens.Add(new FormulaToken(FormulaPart.Infix, ":"));
            name = name[(cut + 1)..];
        }

        _current.Clear();
        return name;
    }

    private void Separator(char sign)
    {
        var part = sign == ';'
            ? FormulaPart.RowSeparator
            : _open.TryPeek(out var opened) && opened != FormulaPart.Group ? FormulaPart.Separator : FormulaPart.Infix;
        _tokens.Add(new FormulaToken(part, sign.ToString()));
        _at++;
    }

    private void Finish()
    {
        if (_current.Length == 0)
        {
            return;
        }

        var value = _current.ToString();
        _current.Clear();
        if (value[0] == ':')
        {
            // Zweite Hälfte eines Bereichs wie INDEX(…):A5
            _tokens.Add(new FormulaToken(FormulaPart.Infix, ":"));
            value = value[1..];
            if (value.Length == 0)
            {
                return;
            }
        }

        var part = value.ToUpperInvariant() is "TRUE" or "FALSE"
            ? FormulaPart.Logical
            : double.TryParse(value, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out _)
                ? FormulaPart.Number
                : FormulaPart.Reference;
        _tokens.Add(new FormulaToken(part, value));
    }

    /// <summary>Ob alle Klammern geschlossen sind. Offene fallen erst nach dem letzten Zeichen auf.</summary>
    public static bool IsBalanced(IEnumerable<FormulaToken> tokens) =>
        tokens.Sum(token => token.Opens ? 1 : token.Part == FormulaPart.Close ? -1 : 0) == 0;

    [GeneratedRegex(@"^[0-9]+(\.[0-9]*)?[Ee]$")]
    private static partial Regex ScientificStart();
}

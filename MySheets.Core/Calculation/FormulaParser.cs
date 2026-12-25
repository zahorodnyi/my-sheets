using System.Globalization;
using System.Text.RegularExpressions;
using MySheets.Core.Common;

namespace MySheets.Core.Calculation;

internal abstract record Expression {
    public IEnumerable<(string? Sheet, int Row, int Col)> References() {
        var pending = new Stack<Expression>();
        pending.Push(this);
        while (pending.TryPop(out var node)) {
            switch (node) {
                case Reference reference:
                    yield return (reference.Sheet, reference.Position.Row, reference.Position.Col);
                    break;
                case Area area:
                    foreach (var cell in area.Range.Cells()) yield return (area.Sheet, cell.Row, cell.Col);
                    break;
                case Unary unary:
                    pending.Push(unary.Operand);
                    break;
                case Binary binary:
                    pending.Push(binary.Right);
                    pending.Push(binary.Left);
                    break;
                case Call call:
                    foreach (var argument in call.Arguments) pending.Push(argument);
                    break;
            }
        }
    }
}

internal sealed record Literal(FormulaValue Value) : Expression;
internal sealed record Reference(string? Sheet, (int Row, int Col) Position) : Expression;
internal sealed record Area(string? Sheet, CellRange Range) : Expression;
internal sealed record Unary(string Operator, Expression Operand) : Expression;
internal sealed record Binary(string Operator, Expression Left, Expression Right) : Expression;
internal sealed record Call(string Name, Expression[] Arguments) : Expression;

internal sealed partial class FormulaParser {
    // The last alternative captures unexpected characters, including unmatched quotes.
    [GeneratedRegex(@"""(?:[^""]|"""")*""|(?:" + CellReferenceUtility.SheetPrefix + @")?\$?[A-Za-z]+\$?[0-9]+(?::\$?[A-Za-z]+\$?[0-9]+)?|\$?[A-Za-z]+|[0-9.]+|<>|<=|>=|\S")]
    private static partial Regex TokenRegex();

    private Match _token;
    private string Current => _token.Value;

    private FormulaParser(string expression) {
        _token = TokenRegex().Match(expression, expression.StartsWith('=') ? 1 : 0);
    }

    public static Expression? Parse(string expression) {
        try {
            var parser = new FormulaParser(expression);
            var result = parser.ParseExpression();
            return parser._token.Success ? null : result;
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException) {
            return null;
        }
    }

    private string Take() {
        if (!_token.Success) throw new FormatException("Missing operand.");
        string value = Current;
        _token = _token.NextMatch();
        return value;
    }

    private static (string? Sheet, string Address) SplitReference(string token) {
        int separator = token.LastIndexOf('!');
        return separator < 0 ? (null, token)
            : (CellReferenceUtility.UnquoteSheetName(token[..separator]), token[(separator + 1)..]);
    }

    private void ExpectClose() {
        if (Take() != ")") throw new FormatException("Expected closing parenthesis.");
    }

    private static int Precedence(string token) => token switch {
        "=" or "<>" or "<" or ">" or "<=" or ">=" => 1,
        "&" => 2,
        "+" or "-" => 3,
        "*" or "/" => 4,
        "^" => 6,
        _ => 0
    };

    private Expression ParseExpression(int minimum = 1, int depth = 0) {
        if (depth > 256) throw new FormatException("Formula nested too deeply.");
        string token = Take();
        Expression left;
        if (token is "+" or "-") {
            left = new Unary(token, ParseExpression(5, depth + 1));
        }
        else if (token == "(") {
            left = ParseExpression(1, depth + 1);
            ExpectClose();
        }
        else if (token.StartsWith('"') && token.Length >= 2) {
            left = new Literal(FormulaValue.String(token[1..^1].Replace("\"\"", "\"")));
        }
        else if (double.TryParse(token, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number)) {
            left = new Literal(FormulaValue.Numeric(number));
        }
        else if (bool.TryParse(token, out var flag)) {
            left = new Literal(FormulaValue.Logical(flag));
        }
        else if (Current == "(") {
            left = ParseCall(token.ToUpperInvariant(), depth + 1);
        }
        else {
            var (sheet, address) = SplitReference(token);
            left = new Reference(sheet, CellReferenceUtility.ParseReference(address));
        }

        while (Precedence(Current) >= minimum) {
            string op = Take();
            // Equal precedence binds on the right only for exponentiation.
            var right = ParseExpression(Precedence(op) + (op == "^" ? 0 : 1), depth + 1);
            left = new Binary(op, left, right);
        }
        return left;
    }

    private Call ParseCall(string name, int depth) {
        Take();
        var args = new List<Expression>();
        while (true) {
            // A range must occupy an entire argument, never part of a scalar expression.
            if (!Current.StartsWith('"') && Current.Contains(':')) {
                var (sheet, address) = SplitReference(Take());
                args.Add(new Area(sheet, CellRange.Parse(address)));
            }
            else {
                args.Add(ParseExpression(1, depth));
            }
            if (Current != ",") break;
            Take();
        }
        ExpectClose();
        bool valid = name switch {
            "SUM" or "AVERAGE" or "MIN" or "MAX" or "MEDIAN" or "AND" or "OR"
                or "COUNT" or "COUNTA" => args.Count >= 1,
            "COUNTIF" => args is [Area, not Area],
            "SUMIF" => args is [Area, not Area] or [Area, not Area, Area],
            "IF" => args.Count is 2 or 3 && !args.Any(a => a is Area),
            "IFERROR" or "ROUND" or "MOD" => args.Count == 2 && !args.Any(a => a is Area),
            "NOT" or "ABS" or "SQRT" => args.Count == 1 && args[0] is not Area,
            _ => false
        };
        if (!valid) throw new FormatException("Invalid function or arguments.");
        // Both dependency traversal and evaluation use the effective SUMIF rectangle.
        if (name == "SUMIF" && args is [Area criteria, _, Area sum]) {
            args[2] = sum with { Range = sum.Range.ResizeLike(criteria.Range) };
        }
        return new Call(name, args.ToArray());
    }
}

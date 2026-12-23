using System.Globalization;
using System.Text.RegularExpressions;
using MySheets.Core.Common;

namespace MySheets.Core.Calculation;

public partial class FormulaEvaluator {
    private enum Kind {
        Number, Reference, Range, BeginArguments, Function, Open, Close, Comma,
        Add, Subtract, Multiply, Divide, Negate
    }

    private readonly record struct Token(Kind Kind, string Text, double Number = 0) {
        public int Precedence => Kind switch {
            Kind.Negate => 3,
            Kind.Multiply or Kind.Divide => 2,
            Kind.Add or Kind.Subtract => 1,
            _ => 0
        };
    }

    // A null variable value marks a cell without a number: ranges skip it, single references read it as zero.
    public object Evaluate(string expression, Func<string, object?> getVariableValue) {
        if (string.IsNullOrEmpty(expression)) return string.Empty;
        try {
            return EvaluateRpn(ShuntingYard(Tokenize(expression)), getVariableValue);
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or ArithmeticException or InvalidCastException) {
            return "#ERROR!";
        }
    }

    internal bool IsValid(string expression) {
        try {
            ShuntingYard(Tokenize(expression));
            return true;
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException) {
            return false;
        }
    }

    // The final alternative captures unexpected characters so none are silently skipped.
    [GeneratedRegex(@"\$?[A-Za-z]+\$?[0-9]+:\$?[A-Za-z]+\$?[0-9]+|\$?[A-Za-z]+(?:\$?[0-9]+)?|[0-9.]+|\S")]
    private static partial Regex TokenRegex();

    private static IEnumerable<Token> Tokenize(string expression) {
        int start = expression.StartsWith('=') ? 1 : 0;
        foreach (Match match in TokenRegex().Matches(expression, start)) {
            string text = match.Value.ToUpperInvariant();
            if (double.TryParse(text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number)) {
                yield return new Token(Kind.Number, text, number);
                continue;
            }

            var kind = text switch {
                "+" => Kind.Add,
                "-" => Kind.Subtract,
                "*" => Kind.Multiply,
                "/" => Kind.Divide,
                "(" => Kind.Open,
                ")" => Kind.Close,
                "," => Kind.Comma,
                "SUM" or "AVERAGE" or "MAX" or "MIN" or "MEDIAN" => Kind.Function,
                _ when text.Contains(':') => Kind.Range,
                _ when text[0] == '$' || char.IsAsciiLetter(text[0]) => Kind.Reference,
                _ => throw new FormatException("Unknown token.")
            };
            if (kind is Kind.Reference or Kind.Range) {
                foreach (var reference in text.Split(':')) CellReferenceUtility.ParseReference(reference);
            }
            // Resolvers receive plain "A1" names, the same form that range expansion produces.
            if (kind == Kind.Reference) text = text.Replace("$", "");
            yield return new Token(kind, text);
        }
    }

    private static List<Token> ShuntingYard(IEnumerable<Token> tokens) {
        var output = new List<Token>();
        var operators = new Stack<Token>();
        bool needsOperand = true;
        bool needsOpen = false;

        void Flush(int precedence) {
            while (operators.TryPeek(out var top) && top.Precedence >= precedence) {
                output.Add(operators.Pop());
            }
        }

        foreach (var token in tokens) {
            if (needsOpen && token.Kind != Kind.Open) throw new FormatException("Expected function arguments.");
            if (needsOperand) {
                switch (token.Kind) {
                    case Kind.Add:
                        continue;
                    case Kind.Subtract:
                        operators.Push(token with { Kind = Kind.Negate });
                        continue;
                    case Kind.Function:
                        output.Add(token with { Kind = Kind.BeginArguments });
                        operators.Push(token);
                        needsOpen = true;
                        continue;
                    case Kind.Open:
                        if (!needsOpen) operators.Push(token);
                        needsOpen = false;
                        continue;
                    case Kind.Range:
                        if (!operators.TryPeek(out var parent) || parent.Kind != Kind.Function) {
                            throw new FormatException("Expected a function for this range.");
                        }
                        break;
                    case Kind.Reference:
                    case Kind.Number:
                        break;
                    default:
                        throw new FormatException("Expected an operand.");
                }
                output.Add(token);
                needsOperand = false;
            }
            else if (token.Kind is Kind.Comma or Kind.Close) {
                Flush(1);
                if (!operators.TryPop(out var opening)) throw new FormatException("Missing opening parenthesis.");
                if (token.Kind == Kind.Comma) {
                    if (opening.Kind != Kind.Function) throw new FormatException("Unexpected comma.");
                    operators.Push(opening);
                    needsOperand = true;
                }
                else if (opening.Kind == Kind.Function) {
                    output.Add(opening);
                }
            }
            else {
                if (token.Precedence == 0 || output[^1].Kind == Kind.Range) throw new FormatException("Invalid operator.");
                Flush(token.Precedence);
                operators.Push(token);
                needsOperand = true;
            }
        }

        Flush(1);
        if (needsOperand || operators.Count != 0) throw new FormatException("Incomplete expression.");
        return output;
    }

    private static object EvaluateRpn(List<Token> tokens, Func<string, object?> resolve) {
        var stack = new Stack<double>();
        var argumentStarts = new Stack<int>();
        foreach (var token in tokens) {
            switch (token.Kind) {
                case Kind.Number:
                    stack.Push(token.Number);
                    break;
                case Kind.Reference:
                    var value = resolve(token.Text);
                    if (value is "#CYCLE!" or "#ERROR!") return value;
                    stack.Push(Convert.ToDouble(value, CultureInfo.InvariantCulture));
                    break;
                case Kind.Range:
                    foreach (var (row, col) in CellReferenceUtility.ParseRange(token.Text)) {
                        var item = resolve(FormattableString.Invariant($"{CellReferenceUtility.GetColumnName(col)}{row + 1}"));
                        if (item is "#CYCLE!" or "#ERROR!") return item;
                        if (item is null) continue;
                        stack.Push(Convert.ToDouble(item, CultureInfo.InvariantCulture));
                    }
                    break;
                case Kind.BeginArguments:
                    argumentStarts.Push(stack.Count);
                    break;
                case Kind.Function:
                    var args = new double[stack.Count - argumentStarts.Pop()];
                    for (int i = args.Length - 1; i >= 0; i--) args[i] = stack.Pop();
                    stack.Push(Aggregate(token.Text, args));
                    break;
                case Kind.Negate:
                    stack.Push(-stack.Pop());
                    break;
                default:
                    double right = stack.Pop();
                    double left = stack.Pop();
                    stack.Push(token.Kind switch {
                        Kind.Add => left + right,
                        Kind.Subtract => left - right,
                        Kind.Multiply => left * right,
                        Kind.Divide when right != 0 => left / right,
                        _ => throw new FormatException("Invalid arithmetic.")
                    });
                    break;
            }
        }
        return stack.Pop();
    }

    private static double Aggregate(string function, double[] values) {
        if (values.Length == 0 && function != "SUM") {
            throw new ArithmeticException("No numeric values to aggregate.");
        }
        if (function == "MEDIAN") {
            Array.Sort(values);
            int mid = values.Length / 2;
            return values.Length % 2 == 0 ? (values[mid - 1] + values[mid]) / 2 : values[mid];
        }
        return function switch {
            "SUM" => values.Sum(),
            "AVERAGE" => values.Average(),
            "MIN" => values.Min(),
            "MAX" => values.Max(),
            _ => throw new FormatException("Unknown function.")
        };
    }
}

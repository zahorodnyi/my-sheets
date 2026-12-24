using MySheets.Core.Common;
using static MySheets.Core.Calculation.FormulaValue;

namespace MySheets.Core.Calculation;

public class FormulaEvaluator {
    public object Evaluate(string expression, Func<string, object?> getVariableValue) {
        if (string.IsNullOrEmpty(expression)) return string.Empty;
        var root = FormulaParser.Parse(expression);
        if (root == null) return Error.Result;

        FormulaValue Resolve(int row, int col) {
            string name = FormattableString.Invariant($"{CellReferenceUtility.GetColumnName(col)}{row + 1}");
            try {
                return FromObject(getVariableValue(name));
            }
            catch (Exception ex) when (ex is FormatException or ArgumentException or ArithmeticException or InvalidCastException) {
                return Error;
            }
        }
        return Evaluate(root, Resolve).Result;
    }

    internal bool IsValid(string expression) => FormulaParser.Parse(expression) != null;

    internal static FormulaValue Evaluate(Expression root, Func<int, int, FormulaValue> resolve) =>
        new Evaluation(resolve).Evaluate(root);

    private sealed class Evaluation(Func<int, int, FormulaValue> resolve) {
        public FormulaValue Evaluate(Expression expression) {
            switch (expression) {
                case Literal literal:
                    return literal.Value;
                case Reference reference:
                    return resolve(reference.Position.Row, reference.Position.Col);
                case Unary unary:
                    var value = Evaluate(unary.Operand).AsNumber(unary.Operand is Reference);
                    return value.IsError || unary.Operator == "+" ? value : Numeric(-value.Number);
                case Binary binary:
                    return EvaluateBinary(binary);
                case Call call:
                    return Aggregate(call);
                default:
                    return Error;
            }
        }

        private FormulaValue EvaluateBinary(Binary binary) {
            // Long left-associative chains need not consume the call stack.
            var pending = new Stack<Binary>();
            Expression first = binary;
            while (first is Binary next) {
                pending.Push(next);
                first = next.Left;
            }
            var left = Evaluate(first);
            while (pending.TryPop(out var operation)) {
                if (left.IsError) return left;
                var right = Evaluate(operation.Right);
                if (right.IsError) return right;
                left = Apply(operation, left, right);
            }
            return left;
        }

        private static FormulaValue Apply(Binary binary, FormulaValue left, FormulaValue right) {
            string op = binary.Operator;
            if (op == "&") return String(left.AsText() + right.AsText());
            if (op is "=" or "<>" or "<" or ">" or "<=" or ">=") return Logical(left.Compare(op, right));

            left = left.AsNumber(binary.Left is Reference);
            right = right.AsNumber(binary.Right is Reference);
            if (left.IsError || right.IsError) return Error;
            double a = left.Number, b = right.Number;
            return op switch {
                "+" => Numeric(a + b),
                "-" => Numeric(a - b),
                "*" => Numeric(a * b),
                "/" when b != 0 => Numeric(a / b),
                "^" => Numeric(Math.Pow(a, b)),
                _ => Error
            };
        }

        private IEnumerable<(FormulaValue Value, bool InRange)> Values(Call call) {
            foreach (var argument in call.Arguments) {
                if (argument is Area area) {
                    foreach (var (row, col) in area.Range.Cells()) yield return (resolve(row, col), true);
                }
                else {
                    var value = Evaluate(argument);
                    if (argument is Reference) value = value.AsNumber(true);
                    yield return (value, false);
                }
            }
        }

        private FormulaValue Aggregate(Call call) {
            var numbers = new List<double>();
            foreach (var (value, inRange) in Values(call)) {
                if (value.IsError) return value;
                if (inRange && value.Kind != ValueKind.Number) continue;
                var numeric = value.AsNumber(false);
                if (numeric.IsError) return numeric;
                numbers.Add(numeric.Number);
            }
            if (numbers.Count == 0 && call.Name != "SUM") return Error;
            if (call.Name == "MEDIAN") {
                numbers.Sort();
                int mid = numbers.Count / 2;
                return Numeric(numbers.Count % 2 == 0 ? (numbers[mid - 1] + numbers[mid]) / 2 : numbers[mid]);
            }
            return call.Name switch {
                "SUM" => Numeric(numbers.Sum()),
                "AVERAGE" => Numeric(numbers.Average()),
                "MIN" => Numeric(numbers.Min()),
                "MAX" => Numeric(numbers.Max()),
                _ => Error
            };
        }
    }
}

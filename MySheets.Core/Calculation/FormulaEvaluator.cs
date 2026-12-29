using MySheets.Core.Common;
using static MySheets.Core.Calculation.FormulaValue;

namespace MySheets.Core.Calculation;

public class FormulaEvaluator {
    public object Evaluate(string expression, Func<string, object?> getVariableValue) {
        if (string.IsNullOrEmpty(expression)) return string.Empty;
        var root = FormulaParser.Parse(expression);
        if (root == null) return Error.Result;

        FormulaValue Resolve(string? sheet, int row, int col) {
            string name = FormattableString.Invariant($"{CellReferenceUtility.GetColumnName(col)}{row + 1}");
            try {
                if (sheet != null) name = CellReferenceUtility.FormatSheetName(sheet) + "!" + name;
                return FromObject(getVariableValue(name));
            }
            catch (Exception ex) when (ex is FormatException or ArgumentException or ArithmeticException or InvalidCastException) {
                return Error;
            }
        }
        return Evaluate(root, Resolve).Result;
    }

    internal bool IsValid(string expression) => FormulaParser.Parse(expression) != null;

    internal static FormulaValue Evaluate(Expression root, Func<string?, int, int, FormulaValue> resolve,
        Func<string, bool>? sheetExists = null) {
        var result = new Evaluation(resolve, sheetExists).Evaluate(root);
        // Keep blanks distinct within expressions, but publish the same zero that the cell displays.
        return result.Kind == ValueKind.Blank ? Numeric(0) : result;
    }

    private sealed class Evaluation(Func<string?, int, int, FormulaValue> resolve, Func<string, bool>? sheetExists) {
        public FormulaValue Evaluate(Expression expression) {
            switch (expression) {
                case Literal literal:
                    return literal.Value;
                case Reference reference:
                    return resolve(reference.Sheet, reference.Position.Row, reference.Position.Col);
                case Unary unary:
                    var value = Evaluate(unary.Operand).AsNumber(unary.Operand is Reference);
                    return value.IsError || unary.Operator == "+" ? value : Numeric(-value.Number);
                case Binary binary:
                    return EvaluateBinary(binary);
                case Call call:
                    return call.Name switch {
                        "IF" or "IFERROR" or "NOT" => Conditional(call),
                        "AND" or "OR" => LogicalAggregate(call),
                        "COUNT" or "COUNTA" => Count(call),
                        "COUNTIF" or "SUMIF" => ConditionalAggregate(call),
                        "ROUND" or "ABS" or "SQRT" or "MOD" => MathFunction(call),
                        _ => Aggregate(call)
                    };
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

        private FormulaValue Conditional(Call call) {
            var args = call.Arguments;
            var first = Evaluate(args[0]);
            if (call.Name == "IFERROR") return first.Kind == ValueKind.Error ? Evaluate(args[1]) : first;
            if (first.IsError) return first;
            if (first.Kind == ValueKind.Text) return Error;
            if (call.Name == "NOT") return Logical(!first.IsTrue);
            if (first.IsTrue) return Evaluate(args[1]);
            return args.Length == 3 ? Evaluate(args[2]) : Logical(false);
        }

        private FormulaValue LogicalAggregate(Call call) {
            bool and = call.Name == "AND";
            bool result = and;
            bool found = false;
            foreach (var (value, source) in Values(call)) {
                if (value.IsError) return value;
                if (value.Kind == ValueKind.Blank) continue;
                if (value.Kind == ValueKind.Text) {
                    if (source is Area or Reference) continue;
                    return Error;
                }
                // Even a decisive result must not hide an error in a later argument.
                found = true;
                result = and ? result && value.IsTrue : result || value.IsTrue;
            }
            return found ? Logical(result) : Error;
        }

        private FormulaValue MathFunction(Call call) {
            var args = call.Arguments;
            var first = Evaluate(args[0]).AsNumber(false);
            if (first.IsError) return first;
            double number = first.Number;
            if (call.Name == "ABS") return Numeric(Math.Abs(number));
            if (call.Name == "SQRT") return Numeric(Math.Sqrt(number));

            var second = Evaluate(args[1]).AsNumber(false);
            if (second.IsError) return second;
            if (call.Name == "MOD") {
                double divisor = second.Number;
                if (divisor == 0) return Error;
                double remainder = number % divisor;
                if (remainder != 0 && Math.Sign(remainder) != Math.Sign(divisor)) remainder += divisor;
                return Numeric(remainder);
            }
            return Round(number, Math.Truncate(second.Number));
        }

        private static FormulaValue Round(double number, double digits) {
            if (digits is >= 0 and <= 15) {
                return Numeric(Math.Round(number, (int)digits, MidpointRounding.AwayFromZero));
            }
            if (digits < -308) return Numeric(0);
            if (digits < 0) {
                double scale = Math.Pow(10, -digits);
                return Numeric(Math.Round(number / scale, MidpointRounding.AwayFromZero) * scale);
            }
            // Math.Round only accepts 0..15 digits, but tiny values can still have
            // significant digits beyond that. Split the scale to avoid overflowing it.
            if (digits > 323) return Numeric(number);
            double factor = Math.Pow(10, Math.Min(digits, 308));
            double extra = Math.Pow(10, Math.Max(digits - 308, 0));
            double scaled = number * factor * extra;
            if (Math.Abs(scaled) >= 1e16) return Numeric(number);
            return Numeric(Math.Round(scaled, MidpointRounding.AwayFromZero) / extra / factor);
        }

        private IEnumerable<(FormulaValue Value, Expression Source)> Values(Call call) {
            foreach (var argument in call.Arguments) {
                if (argument is Area area) {
                    foreach (var (row, col) in area.Range.Cells()) yield return (resolve(area.Sheet, row, col), area);
                }
                else {
                    yield return (Evaluate(argument), argument);
                }
            }
        }

        private FormulaValue Aggregate(Call call) {
            var numbers = new List<double>();
            foreach (var (value, source) in Values(call)) {
                if (value.IsError) return value;
                if (source is Area && value.Kind != ValueKind.Number) continue;
                var numeric = value.AsNumber(source is Reference);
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

        // Counting and filtering can ignore individual cell errors, but a missing source is not a range.
        private bool MissingSource(Expression argument) {
            var name = argument switch {
                Area area => area.Sheet,
                Reference reference => reference.Sheet,
                _ => null
            };
            return name != null && sheetExists?.Invoke(name) == false;
        }

        private FormulaValue Count(Call call) {
            if (call.Arguments.Any(MissingSource)) return Error;
            double count = 0;
            foreach (var (value, source) in Values(call)) {
                if (value.Kind == ValueKind.Cycle) return value;
                bool direct = source is not (Area or Reference);
                if (call.Name == "COUNT") {
                    if (value.Kind == ValueKind.Number || (direct && !value.AsNumber(false).IsError)) count++;
                }
                else if (value.Kind != ValueKind.Blank || direct) {
                    count++;
                }
            }
            return Numeric(count);
        }

        private FormulaValue ConditionalAggregate(Call call) {
            var args = call.Arguments;
            if (args.Any(MissingSource)) return Error;
            var area = (Area)args[0];
            var range = area.Range;
            var criteria = Evaluate(args[1]);
            if (criteria.IsError) return criteria;
            var condition = Criterion.Parse(criteria);
            var sum = args.Length == 3 ? (Area)args[2] : area;
            double total = 0;
            foreach (var (row, col) in range.Cells()) {
                var value = resolve(area.Sheet, row, col);
                if (value.Kind == ValueKind.Cycle) return value;
                if (!condition.Matches(value)) continue;
                if (call.Name == "COUNTIF") {
                    total++;
                    continue;
                }
                if (args.Length == 3) {
                    value = resolve(sum.Sheet, sum.Range.Top + (row - range.Top), sum.Range.Left + (col - range.Left));
                }
                if (value.IsError) return value;
                if (value.Kind == ValueKind.Number) total += value.Number;
            }
            return Numeric(total);
        }
    }
}

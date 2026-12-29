using MySheets.Core.Calculation;

namespace MySheets.Tests;

internal static class FormulaTestHelper {
    public static object Evaluate(string formula, Func<string?, int, int, FormulaValue>? resolve = null) {
        var root = FormulaParser.Parse(formula);
        Assert.NotNull(root);
        return FormulaEvaluator.Evaluate(root, resolve ?? ((_, _, _) => default), _ => false).Result;
    }
}

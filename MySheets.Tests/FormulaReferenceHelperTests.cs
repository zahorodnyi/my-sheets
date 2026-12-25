using MySheets.UI.Views;

namespace MySheets.Tests;

public class FormulaReferenceHelperTests {
    [Fact]
    public void SheetNamesAreNotReplacementTargets() {
        Assert.Null(FormulaReferenceHelper.GetTokenContext("=Sheet2!A1", 7));
        Assert.Null(FormulaReferenceHelper.GetTokenContext("='Q1 ''26'!A1", 4));
        Assert.Equal((8, 2), FormulaReferenceHelper.GetTokenContext("=Sheet2!A1", 10));
    }

    [Theory]
    [InlineData("=A1<")]
    [InlineData("=A1> ")]
    [InlineData("=A1^")]
    [InlineData("=A1&")]
    [InlineData("=A1=")]
    [InlineData("=\"say \"\"hi\"\"\"&")]
    public void OperatorsAllowInsertion(string text) {
        Assert.Equal((text.Length, 0), FormulaReferenceHelper.GetTokenContext(text, text.Length));
    }

    [Theory]
    [InlineData("=\"B2")]
    [InlineData("=IF(A1,\"A1:B2")]
    [InlineData("=\"say \"\"hi\"\" &")]
    [InlineData("=\"<")]
    public void NoReplacementOrInsertionWithinLiteral(string prefix) {
        Assert.Null(FormulaReferenceHelper.GetTokenContext(prefix, prefix.Length));
        Assert.Null(FormulaReferenceHelper.GetTokenContext(prefix + "\"&B1", prefix.Length));
    }
}

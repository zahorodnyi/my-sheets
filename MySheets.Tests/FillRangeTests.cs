using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class FillRangeTests {
    private readonly SheetViewModel _sheet = new("Fill");
    private CellViewModel Cell(int row, int col) => _sheet.Rows[row].Cells[col];

    [Theory]
    [InlineData(true, true, "1", "2", "3", "4", "C3:C6")]
    [InlineData(true, false, "1", "2", "0", "-1", "C1:C4")]
    [InlineData(false, true, "10", "20", "30", "40", "C3:F3")]
    [InlineData(false, false, "10", "20", "0", "-10", "A3:D3")]
    [InlineData(false, true, "2", "-1", "-4", "-7", "C3:F3")]
    [InlineData(true, true, "0.1", "0.2", "0.3", "0.4", "C3:C6")]
    [InlineData(true, false, "0.2", "0.3", "0.1", "0", "C1:C4")]
    public void ExtrapolatesSeriesInEitherDirection(bool vertical, bool forward, string first, string second,
        string next, string final, string address) {
        CellViewModel At(int i) => vertical ? Cell(i, 2) : Cell(2, i);
        At(2).Expression = first;
        At(3).Expression = second;
        At(2).IsBold = true;
        _sheet.StartSelection(At(3).Row, At(3).Col);
        _sheet.UpdateSelection(2, 2);
        var end = At(forward ? 5 : 0);
        _sheet.FillRange(end.Row, end.Col);
        Assert.Equal(address, _sheet.CurrentAddress);
        Assert.Equal(next, At(forward ? 4 : 1).Expression);
        Assert.Equal(final, end.Expression);
        Assert.True(At(forward ? 4 : 0).IsBold);
        Assert.False(At(forward ? 5 : 1).IsBold);
        Assert.Equal(first, At(2).Expression);
        Assert.Equal(second, At(3).Expression);
    }

    [Theory]
    [InlineData("1,3,5", "7,9,11")]
    [InlineData("0.1,0.2,0.3,0.4", "0.5,0.6,0.7")]
    [InlineData("1,10,1", "1,10,1")]
    [InlineData("1,2,10", "1,2,10")]
    [InlineData("1,3,6,7", "1,3,6")]
    [InlineData("1,=1+2,5", "1,=1+2,5")]
    public void OnlyExtrapolatesWhenEverySourceCellFitsTheSeries(string pattern, string expected) {
        var values = pattern.Split(',');
        for (int i = 0; i < values.Length; i++) Cell(i, 0).Expression = values[i];
        _sheet.StartSelection(0, 0);
        _sheet.UpdateSelection(values.Length - 1, 0);
        _sheet.FillRange(values.Length + 2, 0);
        Assert.Equal(expected.Split(','), Enumerable.Range(values.Length, 3).Select(i => Cell(i, 0).Expression));
    }

    [Fact]
    public void ColumnsRepeatOrExtrapolateIndependentlyAndUndoTogether() {
        Cell(0, 0).Expression = "5";
        Cell(1, 0).Expression = "7";
        Cell(0, 1).Expression = "=A1+$A$2";
        Cell(1, 1).Expression = "=$A2+A$1";
        Cell(0, 1).FontSize = 30;
        Cell(0, 1).SetBackgroundColor("#123456");
        Cell(0, 2).Expression = "True";
        Cell(1, 2).Expression = "2026-12-24";
        Cell(2, 1).Expression = "old";
        Cell(4, 2).IsItalic = true;
        _sheet.StartSelection(0, 0);
        _sheet.UpdateSelection(1, 2);
        _sheet.FillRange(4, 2);
        Assert.Equal("A1:C5", _sheet.CurrentAddress);
        Assert.Equal("13", Cell(4, 0).Expression);
        Assert.Equal("=A3+$A$2", Cell(2, 1).Expression);
        Assert.Equal("=$A4+A$1", Cell(3, 1).Expression);
        Assert.Equal("=A5+$A$2", Cell(4, 1).Expression);
        Assert.Equal("True", Cell(4, 2).Expression);
        Assert.Equal("2026-12-24", Cell(3, 2).Expression);
        Assert.Equal("#123456", Cell(4, 1).BackgroundColor);
        Assert.Equal(42, _sheet.Rows[2].Height);
        Assert.Equal(25, _sheet.Rows[3].Height);
        Assert.False(Cell(4, 2).IsItalic);

        _sheet.Undo();
        Assert.Equal("old", Cell(2, 1).Expression);
        Assert.Empty(Cell(4, 0).Expression);
        Assert.True(Cell(4, 2).IsItalic);
        Assert.Equal(25, _sheet.Rows[2].Height);
        _sheet.Redo();
        Assert.Equal("=A3+$A$2", Cell(2, 1).Expression);
        Assert.Equal(42, _sheet.Rows[4].Height);
        Assert.False(Cell(4, 2).IsItalic);
    }

    [Fact]
    public void LeftFillRepeatsMixedPatternBackwardsAndShiftsEachFormula() {
        Cell(1, 3).Expression = "text";
        Cell(1, 4).Expression = "=D$1+$A1";
        Cell(2, 3).Expression = "'123";
        Cell(2, 0).Expression = "to clear";
        _sheet.StartSelection(1, 3);
        _sheet.UpdateSelection(2, 4);
        _sheet.FillRange(1, 0);
        Assert.Equal("=B$1+$A1", Cell(1, 2).Expression);
        Assert.Equal("text", Cell(1, 1).Expression);
        Assert.Equal("=#REF!+$A1", Cell(1, 0).Expression);
        Assert.Equal("#ERROR!", Cell(1, 0).Value);
        Assert.Equal("'123", Cell(2, 1).Expression);
        Assert.Empty(Cell(2, 0).Expression);
    }

    [Fact]
    public void SingleNumberCopiesAndManualHeightIsPreserved() {
        _sheet.Rows[0].Height = 60;
        _sheet.Rows[0].IsHeightManual = true;
        Cell(2, 0).Expression = "5";
        Cell(2, 1).Expression = "=A3";
        _sheet.StartSelection(2, 0);
        _sheet.UpdateSelection(2, 1);
        _sheet.FillRange(0, 0);
        Assert.Equal("5", Cell(0, 0).Expression);
        Assert.Equal("=A1", Cell(0, 1).Expression);
        Assert.Equal(60, _sheet.Rows[0].Height);
    }
}

using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class RemovedCellUndoTests {
    private readonly SheetViewModel _sheet = new("Sheet");
    private CellViewModel Total => _sheet.Rows[0].Cells[0];
    private CellViewModel Last => _sheet.Rows[^1].Cells[^1];

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public void UndoAndRedoLeaveARemovedOrReplacedCellAlone(bool row, bool addAgain) {
        Total.Expression = "=SUM(X49:Y50)";
        _sheet.Rows[48].Cells[23].Expression = "5";
        Last.Expression = "7";
        Last.Expression = "8";
        _sheet.StartSelection(49, 24);
        _sheet.ApplyStyleToSelection(cell => cell.IsBold = true);
        _sheet.SetFontSizeForSelection(30);
        Assert.Equal("13", Total.Value);

        if (row) _sheet.RemoveRow();
        else _sheet.RemoveColumn();
        if (addAgain && row) _sheet.AddRow();
        else if (addAgain) _sheet.AddColumn();
        int cells = _sheet.Worksheet.Cells.Count();
        Assert.Equal("5", Total.Value);

        for (int i = 0; i < 3; i++) _sheet.Undo();
        AssertUnchanged();
        for (int i = 0; i < 3; i++) _sheet.Redo();
        AssertUnchanged();

        for (int i = 0; i < 5; i++) _sheet.Undo();
        Assert.Empty(_sheet.Rows[48].Cells[23].Expression);

        void AssertUnchanged() {
            Assert.Equal("5", Total.Value);
            Assert.Equal(cells, _sheet.Worksheet.Cells.Count());
            Assert.Empty(Last.Expression);
            Assert.False(Last.IsBold);
            Assert.Equal(12, Last.FontSize);
            if (row) Assert.Equal(25, _sheet.Rows[^1].Height);
        }
    }
}

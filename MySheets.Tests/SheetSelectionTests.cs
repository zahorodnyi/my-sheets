using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class SheetSelectionTests {
    private readonly SheetViewModel _sheet = new("Sheet");

    [Fact]
    public void RemovingTheLastRowAndColumnKeepsTheSelectionInsideTheGrid() {
        _sheet.StartSelection(49, 24);
        _sheet.UpdateSelection(47, 22);
        _sheet.RemoveRow();
        _sheet.RemoveColumn();
        Assert.Same(_sheet.Rows[48].Cells[23], _sheet.SelectedCell);
        Assert.Equal("W48:X49", _sheet.CurrentAddress);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RemovingEveryRowOrColumnClearsTheSelection(bool rows) {
        _sheet.StartSelection(1, 1);
        while (rows && _sheet.Rows.Count > 0) _sheet.RemoveRow();
        while (!rows && _sheet.ColumnHeaders.Count > 0) _sheet.RemoveColumn();
        Assert.False(_sheet.HasSelection);
        Assert.Empty(_sheet.CurrentAddress);
    }
}

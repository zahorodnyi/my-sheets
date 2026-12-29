using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class RowHeightTests {
    private const double DefaultHeight = 25;

    [Fact]
    public void UndoAndRedoRestoreFontSizeRowHeightAndSelectionTogether() {
        var sheet = new SheetViewModel("Sheet");
        sheet.StartSelection(0, 0);
        sheet.UpdateSelection(1, 1);

        sheet.SetFontSizeForSelection(30);
        AssertRows(30, HeightFor(30));

        sheet.Undo();
        AssertRows(12, DefaultHeight);
        Assert.False(sheet.History.CanUndo);

        sheet.Redo();
        AssertRows(30, HeightFor(30));

        void AssertRows(double fontSize, double height) {
            Assert.All(sheet.Rows.Take(2), row => {
                Assert.Equal(fontSize, row.Cells[0].FontSize);
                Assert.Equal(height, row.Height);
            });
            Assert.Equal(2 * height, sheet.SelectionBounds.Height);
        }
    }

    [Fact]
    public void UndoMovesASelectionBelowTheResizedRow() {
        var sheet = new SheetViewModel("Sheet");
        SetFontSize(sheet, 0, 0, 30);
        sheet.StartSelection(1, 0);
        Assert.Equal(HeightFor(30), sheet.SelectionBounds.Y);

        sheet.Undo();
        Assert.Equal(DefaultHeight, sheet.SelectionBounds.Y);

        sheet.Redo();
        Assert.Equal(HeightFor(30), sheet.SelectionBounds.Y);
    }

    [Fact]
    public void RowKeepsTheHeightItsLargestFontNeeds() {
        var sheet = new SheetViewModel("Sheet");
        var row = sheet.Rows[0];
        SetFontSize(sheet, 0, 0, 30);
        SetFontSize(sheet, 0, 1, 30);

        SetFontSize(sheet, 0, 0, 12);
        Assert.Equal(HeightFor(30), row.Height);

        SetFontSize(sheet, 0, 1, 20);
        Assert.Equal(HeightFor(20), row.Height);

        SetFontSize(sheet, 0, 1, 12);
        Assert.Equal(DefaultHeight, row.Height);

        sheet.Undo();
        Assert.Equal(HeightFor(20), row.Height);
        sheet.Undo();
        Assert.Equal(HeightFor(30), row.Height);
    }

    [Fact]
    public void ManualRowHeightGrowsButNeverShrinks() {
        var sheet = new SheetViewModel("Sheet");
        var row = sheet.Rows[0];
        row.Height = 35;
        row.IsHeightManual = true;

        SetFontSize(sheet, 0, 0, 20);
        Assert.Equal(35, row.Height);

        SetFontSize(sheet, 0, 0, 30);
        Assert.Equal(HeightFor(30), row.Height);

        sheet.Undo();
        Assert.Equal(35, row.Height);
    }

    [Fact]
    public void UndoAndRedoKeepAHeightTheUserSetAfterwards() {
        var sheet = new SheetViewModel("Sheet");
        var row = sheet.Rows[0];
        SetFontSize(sheet, 0, 0, 30);
        row.Height = 100;
        row.IsHeightManual = true;

        sheet.Undo();
        Assert.Equal(12, row.Cells[0].FontSize);
        Assert.Equal(100, row.Height);

        sheet.Redo();
        Assert.Equal(100, row.Height);
    }

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void OnlyHeightsTheUserChangedStayManualAfterReopening(string extension) {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        try {
            var window = new MainWindowViewModel();
            var sheet = window.ActiveSheet!;
            SetFontSize(sheet, 0, 0, 30);
            SetFontSize(sheet, 2, 0, 18);
            sheet.Rows[1].Height = 60;
            sheet.Rows[1].IsHeightManual = true;
            window.SaveWorkbook(path);
            window.LoadWorkbook(path);

            sheet = window.ActiveSheet!;
            Assert.Same(sheet.Rows[1], Assert.Single(sheet.Rows, row => row.IsHeightManual));
            Assert.Equal(60, sheet.Rows[1].Height, 2);
            Assert.Equal(HeightFor(30), sheet.Rows[0].Height, 2);
            SetFontSize(sheet, 0, 0, 12);
            Assert.Equal(DefaultHeight, sheet.Rows[0].Height);
        }
        finally {
            File.Delete(path);
        }
    }

    private static double HeightFor(double fontSize) => fontSize * 1.4;

    private static void SetFontSize(SheetViewModel sheet, int row, int col, double size) {
        sheet.StartSelection(row, col);
        sheet.SetFontSizeForSelection(size);
    }
}

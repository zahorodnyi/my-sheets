using Avalonia.Layout;
using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class UnsavedChangesTests {
    public static TheoryData<string, Action<SheetViewModel>> Edits => new() {
        { "expression", sheet => sheet.SelectedCell!.Expression = "=1+2" },
        { "font size", sheet => sheet.SetFontSizeForSelection(20) },
        { "bold", sheet => sheet.ApplyStyleToSelection(cell => cell.IsBold = true) },
        { "italic", sheet => sheet.ApplyStyleToSelection(cell => cell.IsItalic = true) },
        { "text color", sheet => sheet.ApplyStyleToSelection(cell => cell.SetTextColor("#CC0000")) },
        { "fill color", sheet => sheet.ApplyStyleToSelection(cell => cell.SetBackgroundColor("#D9EAD3")) },
        { "borders", sheet => sheet.ApplyBorderSelection("All") },
        { "alignment", sheet => sheet.ApplyStyleToSelection(cell => cell.CellAlignment = HorizontalAlignment.Right) },
        { "paste", sheet => sheet.PasteData("1\t2") },
        { "add row", sheet => sheet.AddRow() },
        { "remove row", sheet => sheet.RemoveRow() },
        { "add column", sheet => sheet.AddColumn() },
        { "remove column", sheet => sheet.RemoveColumn() },
        { "resize row", sheet => sheet.Rows[3].Height = 60 },
        { "resize column", sheet => sheet.ColumnHeaders[3].Width = 200 },
        { "resize added row", sheet => ResizeAfterSave(sheet, () => sheet.AddRow(), () => sheet.Rows[^1].Height = 60) },
        { "resize added column", sheet => ResizeAfterSave(sheet, () => sheet.AddColumn(), () => sheet.ColumnHeaders[^1].Width = 200) }
    };

    private static void ResizeAfterSave(SheetViewModel sheet, Action add, Action resize) {
        add();
        sheet.HasUnsavedChanges = false;
        resize();
    }

    [Fact]
    public void NewSheetIsClean() {
        Assert.False(new SheetViewModel("Sheet").HasUnsavedChanges);
        Assert.False(new MainWindowViewModel().ActiveSheet!.HasUnsavedChanges);
    }

    [Theory]
    [MemberData(nameof(Edits), DisableDiscoveryEnumeration = true)]
    public void EditMarksSheetDirty(string name, Action<SheetViewModel> edit) {
        var sheet = new SheetViewModel(name);
        sheet.StartSelection(0, 0);
        Assert.False(sheet.HasUnsavedChanges);

        edit(sheet);

        Assert.True(sheet.HasUnsavedChanges);
    }

    [Fact]
    public void ClearingContentMarksSheetDirtyOnlyWhenSomethingWasCleared() {
        var sheet = new SheetViewModel("Sheet");
        sheet.StartSelection(0, 0);
        sheet.ClearSelectionContent();
        Assert.False(sheet.HasUnsavedChanges);

        sheet.SelectedCell!.Expression = "1";
        sheet.HasUnsavedChanges = false;
        sheet.ClearSelectionContent();
        Assert.True(sheet.HasUnsavedChanges);
    }

    [Fact]
    public void SelectingCopyingAndReapplyingTheSameValuesKeepsSheetClean() {
        var sheet = new SheetViewModel("Sheet");
        sheet.StartSelection(1, 1);
        sheet.UpdateSelection(3, 3);
        sheet.CopySelection();
        sheet.SelectedCell!.Expression = string.Empty;
        sheet.ApplyStyleToSelection(cell => cell.IsBold = false);

        Assert.False(sheet.HasUnsavedChanges);
    }

    [Fact]
    public void ToolbarCommandsWithoutASelectionChangeNothing() {
        var viewModel = new MainWindowViewModel();
        var sheet = viewModel.ActiveSheet!;
        sheet.Worksheet.SetCell(0, 0, "0.5");
        Assert.Null(sheet.SelectedCell);

        viewModel.ApplyNumberFormatCommand.Execute("0%");
        viewModel.CurrentFontSize = 30;
        sheet.ToggleBold();
        sheet.ApplyBorderSelection("All");
        sheet.ClearSelectionContent();

        var cell = sheet.Rows[0].Cells[0];
        Assert.Equal("0.5", cell.Value);
        Assert.Equal(12, cell.FontSize);
        Assert.False(cell.IsBold);
        Assert.Equal(default, cell.BorderThickness);
        Assert.False(viewModel.HasUnsavedChanges);
        Assert.False(sheet.History.CanUndo);
    }

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void SavingAndLoadingLeaveSheetCleanUntilTheNextEdit(string extension) {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        try {
            var viewModel = new MainWindowViewModel();
            var sheet = viewModel.ActiveSheet!;
            sheet.Rows[0].Cells[0].Expression = "12";
            sheet.Rows[10].Height = 40;
            sheet.AddRow();
            viewModel.SaveData(path);
            Assert.False(sheet.HasUnsavedChanges);

            sheet.Undo();
            Assert.True(sheet.HasUnsavedChanges);
            viewModel.SaveCurrentSheet();
            Assert.False(sheet.HasUnsavedChanges);
            sheet.Redo();
            Assert.True(sheet.HasUnsavedChanges);
            viewModel.SaveCurrentSheet();

            viewModel.LoadData(path);
            var loaded = viewModel.ActiveSheet!;
            Assert.NotSame(sheet, loaded);
            Assert.False(loaded.HasUnsavedChanges);
            Assert.Equal("12", loaded.Rows[0].Cells[0].Expression);
            loaded.Rows[0].Cells[0].Expression = "13";
            Assert.True(loaded.HasUnsavedChanges);
            Assert.False(sheet.HasUnsavedChanges);
        }
        finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void FailedSaveKeepsSheetDirty() {
        var viewModel = new MainWindowViewModel();
        var sheet = viewModel.ActiveSheet!;
        sheet.Rows[0].Cells[0].Expression = "12";
        var missingFolder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString(), "sheet.json");

        Assert.ThrowsAny<IOException>(() => viewModel.SaveData(missingFolder));

        Assert.True(sheet.HasUnsavedChanges);
        Assert.Null(sheet.FilePath);
    }
}

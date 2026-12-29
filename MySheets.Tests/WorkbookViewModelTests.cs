using Avalonia.Media;
using MySheets.UI.ViewModels;

namespace MySheets.Tests;

public sealed class WorkbookViewModelTests : IDisposable {
    private readonly MainWindowViewModel _vm = new();
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public async Task SaveOpenRenameAndRemoveOperateOnOneWorkbook(string extension) {
        var path = _temp.PathTo("Report" + extension);
        var first = _vm.ActiveSheet!;
        first.Rows[0].Cells[0].Expression = "=Sheet2!A1+1";
        _vm.AddNewSheet();
        var second = _vm.ActiveSheet!;
        second.Rows[0].Cells[0].Expression = "4";
        _vm.SaveWorkbook(path);
        Assert.False(_vm.HasUnsavedChanges);
        Assert.Equal(path, _vm.WorkbookFilePath);
        Assert.Contains(Path.GetFileName(path), _vm.WindowTitle);

        _vm.RenameSheet(second, "My Budget");
        Assert.True(_vm.HasUnsavedChanges);
        Assert.Equal("='My Budget'!A1+1", first.Rows[0].Cells[0].Expression);
        _vm.ActiveSheet = first;
        _vm.SaveWorkbook(path);
        _vm.LoadWorkbook(path);
        Assert.False(_vm.HasUnsavedChanges);
        Assert.Same(_vm.Sheets[0], _vm.ActiveSheet);
        Assert.Equal(["Sheet1", "My Budget"], _vm.Sheets.Select(sheet => sheet.Name));
        Assert.Equal(_vm.Workbook.Sheets, _vm.Sheets.Select(sheet => sheet.Worksheet));
        var total = _vm.Sheets[0].Rows[0].Cells[0];
        Assert.Equal("5", total.Value);
        await _vm.CloseSheetAsync(_vm.Sheets[1]);
        Assert.Equal("#ERROR!", total.Value);
        Assert.True(_vm.HasUnsavedChanges);
        _vm.SaveWorkbook(path);
        _vm.LoadWorkbook(path);
        Assert.Single(_vm.Sheets);
        Assert.Equal("#ERROR!", _vm.Sheets[0].Rows[0].Cells[0].Value);
    }

    [Fact]
    public void UndoAndRedoKeepRenamedReferencesInGroupedEdits() {
        var first = _vm.ActiveSheet!;
        _vm.AddNewSheet();
        var source = _vm.ActiveSheet!;
        source.Rows[0].Cells[0].Expression = "4";
        first.StartSelection(0, 0);
        first.PasteData("=Sheet2!A1\tSheet2!A1");
        first.Rows[0].Cells[0].Expression = "0";
        _vm.RenameSheet(source, "My Budget");
        first.Undo();
        Assert.Equal("4", first.Rows[0].Cells[0].Value);
        first.Undo();
        first.Redo();
        Assert.Equal("='My Budget'!A1", first.Rows[0].Cells[0].Expression);
        Assert.Equal("Sheet2!A1", first.Rows[0].Cells[1].Expression);
    }

    [Fact]
    public void InvalidColorsInAFileFallBackToTheDefaults() {
        var path = _temp.PathTo("colors.json");
        File.WriteAllText(path, """[{"Row":0,"Col":0,"Expression":"x","TextColor":"nope","BackgroundColor":"#12"}]""");
        _vm.LoadWorkbook(path);
        var cell = _vm.ActiveSheet!.Rows[0].Cells[0];
        Assert.Same(Brushes.Black, cell.Foreground);
        Assert.Same(Brushes.Transparent, cell.Background);
    }

    [Fact]
    public void CombinedGridLimitIsCheckedBeforeReplacingOpenTabs() {
        var path = _temp.PathTo("large.json");
        File.WriteAllText(path, """
            {"Sheets":[
              {"SheetName":"One","RowHeights":{"2000":25}},
              {"SheetName":"Two","RowHeights":{"2000":25}}
            ]}
            """);
        var original = _vm.ActiveSheet;
        Assert.Throws<SheetTooLargeException>(() => _vm.LoadWorkbook(path));
        Assert.Same(original, Assert.Single(_vm.Sheets));
        Assert.Null(_vm.WorkbookFilePath);
    }
}

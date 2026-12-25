using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.Views;

namespace MySheets.Tests;

public sealed class WorkbookViewModelTests : IDisposable {
    private readonly MainWindowViewModel _vm = new();
    private readonly string _directory = Directory.CreateTempSubdirectory().FullName;

    public void Dispose() => Directory.Delete(_directory, true);

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public async Task SaveOpenRenameAndRemoveOperateOnOneWorkbook(string extension) {
        var path = Path.Combine(_directory, "Report" + extension);
        var first = _vm.ActiveSheet!;
        first.Rows[0].Cells[0].Expression = "=Sheet2!A1+1";
        _vm.AddNewSheet();
        var second = _vm.ActiveSheet!;
        second.Rows[0].Cells[0].Expression = "4";
        _vm.SaveData(path);
        Assert.False(_vm.HasUnsavedChanges);
        Assert.All(_vm.Sheets, tab => Assert.Equal(path, tab.FilePath));
        Assert.Contains(Path.GetFileName(path), _vm.WindowTitle);

        _vm.RenameSheet(second, "My Budget");
        Assert.True(_vm.HasUnsavedChanges);
        Assert.Equal("='My Budget'!A1+1", first.Rows[0].Cells[0].Expression);
        _vm.ActiveSheet = first;
        _vm.SaveCurrentSheet();
        _vm.LoadData(path);
        Assert.False(_vm.HasUnsavedChanges);
        Assert.Same(_vm.Sheets[0], _vm.ActiveSheet);
        Assert.Equal(["Sheet1", "My Budget"], _vm.Sheets.Select(sheet => sheet.Name));
        Assert.Equal(_vm.Workbook.Sheets, _vm.Sheets.Select(sheet => sheet.Worksheet));
        var total = _vm.Sheets[0].Rows[0].Cells[0];
        Assert.Equal("5", total.Value);
        await _vm.CloseSheetAsync(_vm.Sheets[1]);
        Assert.Equal("#ERROR!", total.Value);
        Assert.True(_vm.HasUnsavedChanges);
        _vm.SaveCurrentSheet();
        _vm.LoadData(path);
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
    public void CombinedGridLimitIsCheckedBeforeReplacingOpenTabs() {
        var path = Path.Combine(_directory, "large.json");
        File.WriteAllText(path, """
            {"Sheets":[
              {"SheetName":"One","RowHeights":{"2000":25}},
              {"SheetName":"Two","RowHeights":{"2000":25}}
            ]}
            """);
        var original = _vm.ActiveSheet;
        Assert.Throws<SheetTooLargeException>(() => _vm.LoadData(path));
        Assert.Same(original, Assert.Single(_vm.Sheets));
        Assert.Null(_vm.WorkbookFilePath);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void DoubleClickRenameRejectsDuplicatesAndSupportsEscape(bool cancel) {
        _vm.AddNewSheet();
        var window = new MainWindow { DataContext = _vm, Width = 1000, Height = 600 };
        window.Show();
        try {
            _vm.ActiveSheet!.StartSelection(0, 0);
            Dispatcher.UIThread.RunJobs();
            var view = window.GetVisualDescendants().OfType<SheetView>().Single();
            var handle = view.FindControl<Border>("FillHandle")!;
            Assert.True(handle.IsVisible);
            AvaloniaHeadlessPlatform.ForceRenderTimerTick();
            var tab = window.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "Sheet2");
            var point = tab.TranslatePoint(new Point(5, 5), window)!.Value;
            for (int i = 0; i < 2; i++) {
                window.MouseDown(point, MouseButton.Left);
                window.MouseUp(point, MouseButton.Left);
                Dispatcher.UIThread.RunJobs();
            }
            Dispatcher.UIThread.RunJobs();
            var dialog = Assert.IsType<RenameSheetDialog>(Assert.Single(window.OwnedWindows));
            Assert.False(handle.IsVisible);
            var input = dialog.FindControl<TextBox>("SheetName")!;
            input.Text = "sheet1";
            dialog.KeyPressQwerty(PhysicalKey.Enter, RawInputModifiers.None);
            Dispatcher.UIThread.RunJobs();
            Assert.True(dialog.FindControl<TextBlock>("Error")!.IsVisible);
            Assert.Equal("Sheet2", tab.Text);

            input.Text = "Q1 Budget";
            dialog.KeyPressQwerty(cancel ? PhysicalKey.Escape : PhysicalKey.Enter, RawInputModifiers.None);
            Dispatcher.UIThread.RunJobs();
            Assert.Empty(window.OwnedWindows);
            Assert.Equal(cancel ? "Sheet2" : "Q1 Budget", tab.Text);
            Assert.Equal(!cancel, _vm.HasUnsavedChanges);
            Assert.True(handle.IsVisible);
        }
        finally {
            window.DataContext = null;
            window.Close();
        }
    }
}

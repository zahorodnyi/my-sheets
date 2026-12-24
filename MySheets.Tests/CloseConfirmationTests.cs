using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public sealed class CloseConfirmationTests : IDisposable {
    private readonly string _folder = Directory.CreateTempSubdirectory().FullName;
    private readonly FakeDialogs _dialogs = new();
    private readonly MainWindowViewModel _viewModel;

    public CloseConfirmationTests() {
        _viewModel = new MainWindowViewModel { Dialogs = _dialogs };
    }

    public void Dispose() => Directory.Delete(_folder, true);

    private string PathTo(string file) => Path.Combine(_folder, file);

    private SheetViewModel AddSheet(bool dirty) {
        _viewModel.AddNewSheet();
        var sheet = _viewModel.ActiveSheet!;
        if (dirty) {
            sheet.Rows[0].Cells[0].Expression = "1";
        }
        return sheet;
    }

    [Fact]
    public async Task CleanSheetClosesWithoutAsking() {
        var sheet = AddSheet(dirty: false);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.DoesNotContain(sheet, _viewModel.Sheets);
        Assert.Empty(_dialogs.Asked);
    }

    [Fact]
    public async Task CancelKeepsDirtySheetOpen() {
        var sheet = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Cancel);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Contains(sheet, _viewModel.Sheets);
        Assert.True(sheet.HasUnsavedChanges);
    }

    [Fact]
    public async Task DirtySheetStaysOpenWhenNobodyCanBeAsked() {
        var sheet = AddSheet(dirty: true);
        _viewModel.Dialogs = null;

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Contains(sheet, _viewModel.Sheets);
    }

    [Fact]
    public async Task DiscardClosesBackgroundSheetAndReturnsToTheActiveOne() {
        var sheet = AddSheet(dirty: true);
        AddSheet(dirty: false);
        var active = AddSheet(dirty: false);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Discard);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.DoesNotContain(sheet, _viewModel.Sheets);
        Assert.Same(active, _viewModel.ActiveSheet);
        Assert.Equal(0, _dialogs.PickerCount);
    }

    [Fact]
    public async Task SaveAsksForPathOnlyWhenSheetHasNone() {
        var sheet = AddSheet(dirty: true);
        _viewModel.SaveSheet(sheet, PathTo("known.json"));
        sheet.Rows[0].Cells[0].Expression = "2";
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        await _viewModel.CloseSheetAsync(sheet);
        Assert.DoesNotContain(sheet, _viewModel.Sheets);
        Assert.Equal(0, _dialogs.PickerCount);
        _viewModel.LoadData(PathTo("known.json"));
        Assert.Equal("2", _viewModel.ActiveSheet!.Rows[0].Cells[0].Expression);

        var untitled = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(PathTo("picked.json"));
        await _viewModel.CloseSheetAsync(untitled);
        Assert.DoesNotContain(untitled, _viewModel.Sheets);
        Assert.True(File.Exists(PathTo("picked.json")));
    }

    [Fact]
    public async Task CancelledSavePickerKeepsSheetOpen() {
        var sheet = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(null);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Contains(sheet, _viewModel.Sheets);
        Assert.True(sheet.HasUnsavedChanges);
    }

    [Fact]
    public async Task FailedSaveAsksAgainWithTheErrorAndKeepsSheetOpen() {
        var sheet = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(PathTo("missing/sheet.json"));
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Cancel);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Contains(sheet, _viewModel.Sheets);
        Assert.True(sheet.HasUnsavedChanges);
        Assert.Equal(2, _dialogs.Asked.Count);
        Assert.Null(_dialogs.Asked[0].Error);
        Assert.NotNull(_dialogs.Asked[1].Error);
    }

    [Fact]
    public async Task ClosingAllAsksAboutEveryDirtySheet() {
        var first = AddSheet(dirty: true);
        AddSheet(dirty: false);
        var second = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(PathTo("first.json"));
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Discard);

        Assert.True(await _viewModel.ConfirmCloseAllAsync());

        Assert.Equal([first, second], _dialogs.Asked.Select(asked => asked.Sheet));
        Assert.False(first.HasUnsavedChanges);
    }

    [Fact]
    public async Task CancellingOneSheetStopsClosingAllAndDiscardsNothing() {
        var first = AddSheet(dirty: true);
        var second = AddSheet(dirty: true);
        AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Discard);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Cancel);

        Assert.False(await _viewModel.ConfirmCloseAllAsync());

        Assert.Equal([first, second], _dialogs.Asked.Select(asked => asked.Sheet));
        Assert.Equal(4, _viewModel.Sheets.Count);
        Assert.True(first.HasUnsavedChanges);
        Assert.Same(second, _viewModel.ActiveSheet);
    }

    private sealed class FakeDialogs : IUnsavedChangesDialogs {
        public Queue<UnsavedChangesChoice> Choices { get; } = new();
        public Queue<string?> Paths { get; } = new();
        public List<(SheetViewModel Sheet, string? Error)> Asked { get; } = [];
        public int PickerCount { get; private set; }

        public Task<UnsavedChangesChoice> AskToSaveAsync(SheetViewModel sheet, string? saveError) {
            Asked.Add((sheet, saveError));
            return Task.FromResult(Choices.Dequeue());
        }

        public Task<string?> PickSavePathAsync(SheetViewModel sheet) {
            PickerCount++;
            return Task.FromResult(Paths.Dequeue());
        }
    }
}

using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public sealed class CloseConfirmationTests : IDisposable {
    private readonly TempDirectory _temp = new();
    private readonly FakeDialogs _dialogs = new();
    private readonly MainWindowViewModel _viewModel;

    public CloseConfirmationTests() {
        _viewModel = new MainWindowViewModel { Dialogs = _dialogs };
    }

    public void Dispose() => _temp.Dispose();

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

    [Theory]
    [InlineData(0, 1)]
    [InlineData(1, 2)]
    [InlineData(2, 1)]
    public async Task ClosingTheActiveTabActivatesTheNextOneOrThePreviousAtTheEnd(int closed, int expected) {
        AddSheet(dirty: false);
        AddSheet(dirty: false);
        var tabs = _viewModel.Sheets.ToArray();
        _viewModel.ActiveSheet = tabs[closed];

        await _viewModel.CloseSheetAsync(tabs[closed]);

        Assert.Same(tabs[expected], _viewModel.ActiveSheet);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ClosingLastSheetSavesItAndAsksForPathOnlyWhenWorkbookHasNone(bool saved) {
        string path = _temp.PathTo("report.json");
        var sheet = _viewModel.ActiveSheet!;
        if (saved) _viewModel.SaveWorkbook(path);
        sheet.Rows[0].Cells[0].Expression = "2";
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        if (!saved) _dialogs.Paths.Enqueue(path);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Null(Assert.Single(_dialogs.Asked).RemovedSheet);
        Assert.Empty(_viewModel.Sheets);
        Assert.False(_viewModel.HasUnsavedChanges);
        Assert.Equal(saved ? 0 : 1, _dialogs.PickerCount);
        _viewModel.LoadWorkbook(path);
        Assert.Equal("2", _viewModel.ActiveSheet!.Rows[0].Cells[0].Expression);
    }

    [Theory]
    [InlineData("report.xlsx")]
    [InlineData("report.json")]
    public async Task RemoveAndSaveWritesOnlyRemainingSheetsAndDoesNotPromptAgain(string file) {
        string path = _temp.PathTo(file);
        var first = _viewModel.ActiveSheet!;
        var second = AddSheet(dirty: true);
        _viewModel.SaveWorkbook(path);
        first.Rows[0].Cells[0].Expression = "keep";
        second.Rows[0].Cells[0].Expression = "discard";
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);

        await _viewModel.CloseSheetAsync(second);

        Assert.Same(first, Assert.Single(_viewModel.Sheets));
        Assert.False(_viewModel.HasUnsavedChanges);
        Assert.True(await _viewModel.ConfirmCloseAllAsync());
        Assert.Equal("Sheet2", Assert.Single(_dialogs.Asked).RemovedSheet);
        Assert.Equal(0, _dialogs.PickerCount);
        _viewModel.LoadWorkbook(path);
        Assert.Equal("Sheet1", Assert.Single(_viewModel.Sheets).Name);
        Assert.Equal("keep", _viewModel.ActiveSheet!.Rows[0].Cells[0].Expression);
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
        var total = _viewModel.ActiveSheet!.Rows[0].Cells[0];
        total.Expression = "=Sheet2!A1+1";
        var sheet = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(_temp.PathTo("missing/sheet.json"));
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Cancel);

        await _viewModel.CloseSheetAsync(sheet);

        Assert.Contains(sheet, _viewModel.Sheets);
        Assert.True(sheet.HasUnsavedChanges);
        sheet.Rows[0].Cells[0].Expression = "5";
        Assert.Equal("6", total.Value);
        Assert.Equal(2, _dialogs.Asked.Count);
        Assert.Null(_dialogs.Asked[0].Error);
        Assert.NotNull(_dialogs.Asked[1].Error);
    }

    [Fact]
    public async Task ClosingAllPromptsOnceAndSavesEveryDirtyTab() {
        var first = AddSheet(dirty: true);
        var second = AddSheet(dirty: true);
        string path = _temp.PathTo("report.json");
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        _dialogs.Paths.Enqueue(path);

        Assert.True(await _viewModel.ConfirmCloseAllAsync());

        Assert.Null(Assert.Single(_dialogs.Asked).RemovedSheet);
        Assert.False(first.HasUnsavedChanges);
        Assert.False(second.HasUnsavedChanges);
        _viewModel.LoadWorkbook(path);
        Assert.Same(_viewModel.Sheets[0], _viewModel.ActiveSheet);
        Assert.Equal("1", _viewModel.Sheets[1].Rows[0].Cells[0].Expression);
        Assert.Equal("1", _viewModel.Sheets[2].Rows[0].Cells[0].Expression);
    }

    [Fact]
    public async Task CancelKeepsAllDirtyTabsOpenAndSelectedTabUnchanged() {
        var first = AddSheet(dirty: true);
        var second = AddSheet(dirty: true);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Cancel);

        Assert.False(await _viewModel.ConfirmCloseAllAsync());

        Assert.Single(_dialogs.Asked);
        Assert.Equal(3, _viewModel.Sheets.Count);
        Assert.True(first.HasUnsavedChanges);
        Assert.True(second.HasUnsavedChanges);
        Assert.Same(second, _viewModel.ActiveSheet);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StructuralChangesPromptOnceAndUseTheWorkbookPath(bool remove) {
        var path = _temp.PathTo("report.json");
        if (remove) AddSheet(dirty: false);
        _viewModel.SaveWorkbook(path);
        if (remove) await _viewModel.CloseSheetAsync(_viewModel.ActiveSheet!);
        else AddSheet(dirty: false);

        Assert.All(_viewModel.Sheets, sheet => Assert.False(sheet.HasUnsavedChanges));
        Assert.True(_viewModel.HasUnsavedChanges);
        _dialogs.Choices.Enqueue(UnsavedChangesChoice.Save);
        Assert.True(await _viewModel.ConfirmCloseAllAsync());

        Assert.Single(_dialogs.Asked);
        Assert.Equal(0, _dialogs.PickerCount);
        Assert.False(_viewModel.HasUnsavedChanges);
        _viewModel.LoadWorkbook(path);
        Assert.Equal(remove ? 1 : 2, _viewModel.Sheets.Count);
    }

    private sealed class FakeDialogs : IUnsavedChangesDialogs {
        public Queue<UnsavedChangesChoice> Choices { get; } = new();
        public Queue<string?> Paths { get; } = new();
        public List<(string? RemovedSheet, string? Error)> Asked { get; } = [];
        public int PickerCount { get; private set; }

        public Task<UnsavedChangesChoice> AskToSaveAsync(string? removedSheet, string? saveError) {
            Asked.Add((removedSheet, saveError));
            return Task.FromResult(Choices.Dequeue());
        }

        public Task<string?> PickSavePathAsync() {
            PickerCount++;
            return Task.FromResult(Paths.Dequeue());
        }
    }
}

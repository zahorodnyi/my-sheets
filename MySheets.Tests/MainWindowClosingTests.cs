using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

namespace MySheets.Tests;

public class MainWindowClosingTests {
    private readonly MainWindowViewModel _viewModel = new();
    private readonly MainWindow _window;
    private bool _isClosed;

    public MainWindowClosingTests() {
        _window = new MainWindow { DataContext = _viewModel, Width = 1000, Height = 600 };
        _window.Closed += (_, _) => _isClosed = true;
        _window.Show();
        Dispatcher.UIThread.RunJobs();
    }

    private SheetViewModel Sheet => _viewModel.ActiveSheet!;
    private UnsavedChangesDialog? Dialog => _window.OwnedWindows.OfType<UnsavedChangesDialog>().SingleOrDefault();

    private static void Click(Button button) {
        // Hit testing needs a rendered frame.
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        var window = (Window)TopLevel.GetTopLevel(button)!;
        var center = button.TranslatePoint(new Point(button.Bounds.Width / 2, button.Bounds.Height / 2), window)!.Value;
        window.MouseDown(center, MouseButton.Left);
        window.MouseUp(center, MouseButton.Left);
        Dispatcher.UIThread.RunJobs();
    }

    private void Answer(string buttonName) => Click(Dialog!.FindControl<Button>(buttonName)!);

    private void CloseWindow() {
        _window.Close();
        Dispatcher.UIThread.RunJobs();
    }

    [AvaloniaFact]
    public void SelectingCellsAndSwitchingTabsKeepsSheetsClean() {
        var first = Sheet;
        first.StartSelection(0, 0);
        Dispatcher.UIThread.RunJobs();
        _viewModel.AddNewSheet();
        Dispatcher.UIThread.RunJobs();
        Sheet.StartSelection(2, 2);
        _viewModel.ActiveSheet = first;
        Dispatcher.UIThread.RunJobs();

        Assert.All(_viewModel.Sheets, sheet => Assert.False(sheet.HasUnsavedChanges));
        CloseWindow();
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void TabShowsMarkerOnlyWhileSheetIsDirty() {
        var marker = _window.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "•");
        Assert.False(marker.IsVisible);

        Sheet.AddRow();
        Assert.True(marker.IsVisible);

        Sheet.HasUnsavedChanges = false;
        Assert.False(marker.IsVisible);
    }

    [AvaloniaFact]
    public void ClosingDirtyWindowWaitsForAnAnswer() {
        Sheet.AddRow();
        CloseWindow();
        Assert.NotNull(Dialog);
        Assert.False(_isClosed);

        // Closing again while the question is open must not bypass or repeat it.
        CloseWindow();
        Assert.False(_isClosed);
        Assert.True(Dialog!.FindControl<Button>("SaveButton")!.IsFocused);

        Dialog.KeyPressQwerty(PhysicalKey.Escape, RawInputModifiers.None);
        Dispatcher.UIThread.RunJobs();
        Assert.Null(Dialog);
        Assert.False(_isClosed);

        CloseWindow();
        Answer("DiscardButton");
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void ClosingWindowCountsTextStillBeingTyped() {
        Sheet.StartSelection(0, 0);
        _window.GetVisualDescendants().OfType<SheetView>().Single().Focus();
        _window.KeyTextInput("5");

        CloseWindow();

        Assert.False(_isClosed);
        Assert.Equal("5", Sheet.Rows[0].Cells[0].Expression);
        Answer("DiscardButton");
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void RemovingADirtyTabDefaultsToCancelAndExplainsWhatWillBeSaved() {
        _viewModel.AddNewSheet();
        Sheet.AddRow();
        Dispatcher.UIThread.RunJobs();
        Click(_window.GetVisualDescendants().OfType<Button>()
            .Single(button => button.Classes.Contains("close") && button.DataContext == Sheet));

        var dialog = Dialog;
        Assert.NotNull(dialog);
        Assert.True(dialog.FindControl<Button>("CancelButton")!.IsFocused);
        Assert.Equal("Remove and Save", dialog.FindControl<Button>("SaveButton")!.Content);
        Assert.Contains("Sheet2", dialog.FindControl<TextBlock>("Question")!.Text);
        Answer("CancelButton");
        Assert.Equal(2, _viewModel.Sheets.Count);
        CloseWindow();
        Answer("DiscardButton");
    }

    [AvaloniaFact]
    public void TabCloseButtonAsksOnlyForDirtySheet() {
        var sheet = Sheet;
        _viewModel.AddNewSheet();
        sheet.AddRow();
        Dispatcher.UIThread.RunJobs();
        Button CloseButton(SheetViewModel target) => _window.GetVisualDescendants().OfType<Button>()
            .Single(button => button.Classes.Contains("close") && button.DataContext == target);

        Click(CloseButton(Sheet));
        Assert.Same(sheet, Assert.Single(_viewModel.Sheets));

        Click(CloseButton(sheet));
        Answer("CancelButton");
        Assert.Same(sheet, Assert.Single(_viewModel.Sheets));

        Click(CloseButton(sheet));
        Answer("DiscardButton");
        Assert.Empty(_viewModel.Sheets);
    }
}

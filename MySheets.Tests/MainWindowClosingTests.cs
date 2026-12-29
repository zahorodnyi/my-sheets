using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

namespace MySheets.Tests;

public sealed class MainWindowClosingTests : MainWindowTestBase {
    private bool _isClosed;

    public MainWindowClosingTests() {
        Window.Closed += (_, _) => _isClosed = true;
    }

    private UnsavedChangesDialog? Dialog => Window.OwnedWindows.OfType<UnsavedChangesDialog>().SingleOrDefault();

    private void Answer(string buttonName) => Click(Dialog!.FindControl<Button>(buttonName)!);

    private void CloseWindow() {
        Window.Close();
        Settle();
    }

    [AvaloniaFact]
    public void SelectingCellsAndSwitchingTabsKeepsSheetsClean() {
        var first = Sheet;
        first.StartSelection(0, 0);
        Settle();
        ViewModel.AddNewSheet();
        Settle();
        Sheet.StartSelection(2, 2);
        ViewModel.ActiveSheet = first;
        Settle();

        Assert.All(ViewModel.Sheets, sheet => Assert.False(sheet.HasUnsavedChanges));
        CloseWindow();
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void TabShowsMarkerOnlyWhileSheetIsDirty() {
        var marker = Window.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "•");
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
        Settle();
        Assert.Null(Dialog);
        Assert.False(_isClosed);

        CloseWindow();
        Answer("DiscardButton");
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void ClosingWindowCountsTextStillBeingTyped() {
        Sheet.StartSelection(0, 0);
        View.Focus();
        Type("5");

        CloseWindow();

        Assert.False(_isClosed);
        Assert.Equal("5", Sheet.Rows[0].Cells[0].Expression);
        Answer("DiscardButton");
        Assert.True(_isClosed);
    }

    [AvaloniaFact]
    public void RemovingADirtyTabDefaultsToCancelAndExplainsWhatWillBeSaved() {
        ViewModel.AddNewSheet();
        Sheet.AddRow();
        Settle();
        Click(Window.GetVisualDescendants().OfType<Button>()
            .Single(button => button.Classes.Contains("close") && button.DataContext == Sheet));

        var dialog = Dialog;
        Assert.NotNull(dialog);
        Assert.True(dialog.FindControl<Button>("CancelButton")!.IsFocused);
        Assert.Equal("Remove and Save", dialog.FindControl<Button>("SaveButton")!.Content);
        Assert.Contains("Sheet2", dialog.FindControl<TextBlock>("Question")!.Text);
        Answer("CancelButton");
        Assert.Equal(2, ViewModel.Sheets.Count);
        CloseWindow();
        Answer("DiscardButton");
    }

    [AvaloniaFact]
    public void TabCloseButtonAsksOnlyForDirtySheet() {
        var sheet = Sheet;
        ViewModel.AddNewSheet();
        sheet.AddRow();
        Settle();
        Button CloseButton(SheetViewModel target) => Window.GetVisualDescendants().OfType<Button>()
            .Single(button => button.Classes.Contains("close") && button.DataContext == target);

        Click(CloseButton(Sheet));
        Assert.Same(sheet, Assert.Single(ViewModel.Sheets));

        Click(CloseButton(sheet));
        Answer("CancelButton");
        Assert.Same(sheet, Assert.Single(ViewModel.Sheets));

        Click(CloseButton(sheet));
        Answer("DiscardButton");
        Assert.Empty(ViewModel.Sheets);
    }
}

using System.Reflection;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.Views;

namespace MySheets.Tests;

public sealed class SheetInteractionTests : MainWindowTestBase {
    private TextBox Editor => View.FindControl<TextBox>("FloatingEditor")!;
    private TextBox Bar => Window.FindControl<TextBox>("FormulaBar")!;
    private Border Handle => View.FindControl<Border>("FillHandle")!;
    private Control Preview => View.FindControl<Control>("FillPreview")!;

    public SheetInteractionTests() {
        Sheet.StartSelection(0, 0);
        View.Focus();
        Settle();
    }

    [AvaloniaFact]
    public void ShiftArrowsKeepTheAnchorAndScrollTheMovingEdge() {
        Sheet.StartSelection(1, 1);
        var anchor = Sheet.SelectedCell;
        Press(PhysicalKey.ArrowUp, RawInputModifiers.Shift);
        Press(PhysicalKey.ArrowLeft, RawInputModifiers.Shift);
        Assert.Equal("A1:B2", Sheet.CurrentAddress);
        Press(PhysicalKey.ArrowRight, RawInputModifiers.Shift);
        Press(PhysicalKey.ArrowDown, RawInputModifiers.Shift);
        Assert.Equal("B2", Sheet.CurrentAddress);
        for (int i = 0; i < 12; i++) Press(PhysicalKey.ArrowRight, RawInputModifiers.Shift);
        Assert.Equal("B2:N2", Sheet.CurrentAddress);
        Assert.Same(anchor, Sheet.SelectedCell);
        Assert.True(View.FindControl<ScrollViewer>("MainScrollViewer")!.Offset.X > 0);
    }

    [AvaloniaFact]
    public void TabClampsAtEdgesAndF2PlacesCaretAtEnd() {
        Press(PhysicalKey.Tab, RawInputModifiers.Shift);
        Assert.Equal("A1", Sheet.CurrentAddress);
        Press(PhysicalKey.Tab);
        Assert.Equal("B1", Sheet.CurrentAddress);
        Sheet.SelectedCell!.Expression = "hello";
        Press(PhysicalKey.F2);
        Assert.True(Editor.IsFocused);
        Assert.Equal(5, Editor.CaretIndex);
        Assert.False(Handle.IsVisible);
        Press(PhysicalKey.Escape);
        Sheet.StartSelection(0, 24);
        Press(PhysicalKey.Tab);
        Assert.Equal("Y1", Sheet.CurrentAddress);
        Assert.True(View.FindControl<ScrollViewer>("MainScrollViewer")!.Offset.X > 0);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void NavigationKeysAreNotHandledByAnEmptyGrid(bool removeRows) {
        while (removeRows && Sheet.Rows.Count > 0) Sheet.RemoveRow();
        while (!removeRows && Sheet.ColumnHeaders.Count > 0) Sheet.RemoveColumn();
        Settle();
        var arrow = new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = Key.Down };
        View.RaiseEvent(arrow);
        Assert.False(arrow.Handled);
        Assert.True(View.IsFocused);
        Press(PhysicalKey.Tab);
        Assert.False(View.IsFocused);
    }

    [AvaloniaTheory]
    [InlineData(true, true)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(false, false)]
    public void TabCommitsFromEitherEditorAndReturnsFocusToSheet(bool bar, bool backwards) {
        Sheet.StartSelection(0, 1);
        if (bar) Bar.Focus();
        else Press(PhysicalKey.F2);
        Type("=1+2");
        Press(PhysicalKey.Tab, backwards ? RawInputModifiers.Shift : RawInputModifiers.None);
        Assert.Equal("=1+2", Sheet.Rows[0].Cells[1].Expression);
        Assert.Equal(backwards ? "A1" : "C1", Sheet.CurrentAddress);
        Assert.True(View.IsFocused);
        Assert.False(Editor.IsVisible);
        Sheet.Undo();
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaTheory]
    [InlineData(RawInputModifiers.Control)]
    [InlineData(RawInputModifiers.Meta)]
    public void FormatCutAndPasteActOnTheWholeSelection(RawInputModifiers modifier) {
        Sheet.Rows[0].Cells[0].Expression = "=C1";
        Sheet.Rows[0].Cells[1].Expression = "text";
        Sheet.UpdateSelection(0, 1);
        Press(PhysicalKey.B, modifier);
        Press(PhysicalKey.I, modifier);
        Assert.True(Sheet.Rows[0].Cells[0].IsBold);
        Assert.True(Sheet.Rows[0].Cells[1].IsItalic);
        Press(PhysicalKey.X, modifier);
        Assert.Empty(Sheet.Rows[0].Cells[0].Expression);
        Assert.Empty(Sheet.Rows[0].Cells[1].Expression);
        Assert.False(Sheet.Rows[0].Cells[0].IsBold);
        Sheet.StartSelection(1, 0);
        Press(PhysicalKey.V, modifier);
        Assert.Equal("=C1", Sheet.SelectedCell!.Expression);
        Assert.True(Sheet.SelectedCell.IsBold);
        Assert.Equal("text", Sheet.Rows[1].Cells[1].Expression);
        Press(PhysicalKey.C, modifier);
        Sheet.StartSelection(2, 0);
        Press(PhysicalKey.V, modifier);
        Assert.Equal("=C2", Sheet.SelectedCell!.Expression);
    }

    [AvaloniaTheory]
    [InlineData("FormulaBar")]
    [InlineData("FloatingEditor")]
    [InlineData("FontSizeEditor")]
    public void TextBoxesKeepTheirOwnShortcuts(string name) {
        Sheet.SelectedCell!.Expression = "unchanged";
        if (name == "FloatingEditor") Press(PhysicalKey.F2);
        var box = name == "FloatingEditor" ? Editor : Window.FindControl<TextBox>(name)!;
        box.Focus();
        Settle();
        Press(PhysicalKey.B, RawInputModifiers.Control);
        Press(PhysicalKey.I, RawInputModifiers.Control);
        Press(PhysicalKey.ArrowRight, RawInputModifiers.Shift);
        Press(PhysicalKey.X, RawInputModifiers.Control);
        Assert.Equal("A1", Sheet.CurrentAddress);
        Assert.False(Sheet.SelectedCell.IsBold);
        Assert.False(Sheet.SelectedCell.IsItalic);
        Assert.Equal("unchanged", Sheet.SelectedCell.Expression);
        Assert.True(box.IsFocused);
    }

    [AvaloniaTheory]
    [InlineData(PhysicalKey.Tab, RawInputModifiers.None)]
    [InlineData(PhysicalKey.Tab, RawInputModifiers.Shift)]
    [InlineData(PhysicalKey.S, RawInputModifiers.Control)]
    [InlineData(PhysicalKey.S, RawInputModifiers.Meta | RawInputModifiers.Shift)]
    public void InvalidEditBlocksNavigationFormattingAndSave(PhysicalKey key, RawInputModifiers modifiers) {
        Bar.Focus();
        Type("=1+");
        Press(key, modifiers);
        var popup = View.FindControl<Grid>("ValidationPopup")!;
        Assert.True(popup.IsVisible);
        Press(PhysicalKey.B, RawInputModifiers.Control);
        Press(PhysicalKey.Tab);
        Press(PhysicalKey.ArrowDown, RawInputModifiers.Shift);
        Press(PhysicalKey.S, RawInputModifiers.Control);
        Assert.True(popup.IsVisible);
        Assert.False(Handle.IsVisible);
        Assert.Equal("A1", Sheet.CurrentAddress);
        Assert.False(Sheet.History.CanUndo);
        Assert.True(Editor.IsVisible);
        Assert.Equal("=1+", Editor.Text);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveCommitsTheBufferBeforeWriting(bool bar) {
        using var temp = new TempDirectory();
        string path = temp.PathTo("book.json");
        ViewModel.WorkbookFilePath = path;
        if (bar) Bar.Focus();
        else Press(PhysicalKey.F2);
        Type("typed value");
        Press(PhysicalKey.S, bar ? RawInputModifiers.Control : RawInputModifiers.Meta);
        Assert.False(Editor.IsVisible);
        Assert.Equal("typed value", Sheet.SelectedCell!.Expression);
        Assert.False(Sheet.HasUnsavedChanges);
        Assert.Contains("typed value", File.ReadAllText(path));
    }

    private sealed class SavePathDialog(string path) : IUnsavedChangesDialogs {
        public Task<string?> PickSavePathAsync() => Task.FromResult<string?>(path);
        public Task<UnsavedChangesChoice> AskToSaveAsync(string? removedSheet, string? saveError) =>
            throw new InvalidOperationException("Unexpected close prompt");
    }

    [AvaloniaFact]
    public void SaveAsCommitsToTheChosenPathWithoutOverwritingTheOriginal() {
        using var temp = new TempDirectory();
        string original = temp.PathTo("original.json");
        string copy = temp.PathTo("copy.json");
        ViewModel.SaveWorkbook(original);
        string before = File.ReadAllText(original);
        ViewModel.Dialogs = new SavePathDialog(copy);
        Bar.Focus();
        Type("new value");
        Press(PhysicalKey.S, RawInputModifiers.Control | RawInputModifiers.Shift);
        Assert.Equal(copy, ViewModel.WorkbookFilePath);
        Assert.Contains("new value", File.ReadAllText(copy));
        Assert.Equal(before, File.ReadAllText(original));
        Assert.False(Editor.IsVisible);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WindowModalsBlockSheetActionsEvenWhenKeysAreSentToTheSheet(bool unsaved) {
        Sheet.SelectedCell!.Expression = "keep";
        Task<UnsavedChangesChoice>? choice = null;
        if (unsaved) choice = Window.AskToSaveAsync(null, null);
        else Window.OpenFile("missing.json");
        Settle();
        Assert.False(Handle.IsVisible);
        foreach (var key in new[] { Key.B, Key.X, Key.S, Key.F2, Key.Tab, Key.Right }) {
            View.RaiseEvent(new KeyEventArgs {
                RoutedEvent = InputElement.KeyDownEvent,
                Key = key,
                KeyModifiers = key is Key.B or Key.X or Key.S ? KeyModifiers.Control : KeyModifiers.None
            });
        }
        Assert.Equal("keep", Sheet.SelectedCell.Expression);
        Assert.False(Sheet.SelectedCell.IsBold);
        Assert.True(Sheet.HasUnsavedChanges);
        Assert.False(Editor.IsVisible);
        Assert.Equal("A1", Sheet.CurrentAddress);
        if (choice != null) {
            Window.OwnedWindows.Single().Close();
            Assert.Equal(UnsavedChangesChoice.Cancel, await choice);
        }
        else Press(PhysicalKey.Enter);
        Settle();
        Assert.Empty(Window.OwnedWindows);
        Assert.False(Editor.IsVisible);
        Assert.True(Handle.IsVisible);
    }

    [AvaloniaFact]
    public void HandleTracksSelectionResizeHistoryAndEditing() {
        Point HandleCenter() => Handle.TranslatePoint(new Point(4, 4), View.FindControl<Canvas>("OverlayCanvas")!)!.Value;
        void CheckPosition() {
            Settle();
            Assert.True(Handle.IsVisible);
            Assert.Equal(Sheet.SelectionBounds.BottomRight, HandleCenter());
        }
        CheckPosition();
        Sheet.StartSelection(1, 1);
        Sheet.UpdateSelection(2, 2);
        Sheet.ColumnHeaders[0].Width = 160;
        Sheet.Rows[0].Height = 40;
        CheckPosition();
        Assert.Equal(new Point(400, 90), HandleCenter());
        Sheet.SetFontSizeForSelection(30);
        CheckPosition();
        Sheet.Undo();
        CheckPosition();
        Sheet.Redo();
        CheckPosition();
        Bar.Focus();
        Settle();
        Assert.False(Handle.IsVisible);
        Press(PhysicalKey.Escape);
        CheckPosition();
        while (Sheet.Rows.Count > 0) Sheet.RemoveRow();
        Assert.False(Handle.IsVisible);
    }

    [AvaloniaFact]
    public void DraggingHeaderEdgesCommitsTheEditAndStopsAtTheSmallestSize() {
        Type("5");
        DragEdge("ColHeaderScrollViewer", new Point(118, 10), new Vector(40, 0));
        Assert.Equal("5", Sheet.Rows[0].Cells[0].Expression);
        Assert.False(Editor.IsVisible);
        Assert.Equal(160, Sheet.ColumnHeaders[0].Width);
        DragEdge("ColHeaderScrollViewer", new Point(158, 10), new Vector(-300, 0));
        Assert.Equal(30, Sheet.ColumnHeaders[0].Width);

        DragEdge("RowHeaderScrollViewer", new Point(10, 23), new Vector(0, 15));
        Assert.Equal(40, Sheet.Rows[0].Height);
        DragEdge("RowHeaderScrollViewer", new Point(10, 38), new Vector(0, -100));
        Assert.Equal(20, Sheet.Rows[0].Height);
        Assert.True(Sheet.Rows[0].IsHeightManual);

        void DragEdge(string header, Point edge, Vector distance) {
            var start = View.FindControl<Control>(header)!.TranslatePoint(edge, Window)!.Value;
            Window.MouseDown(start, MouseButton.Left);
            Window.MouseMove(start + distance, RawInputModifiers.LeftMouseButton);
            Window.MouseUp(start + distance, MouseButton.Left);
            Settle();
        }
    }

    [AvaloniaTheory]
    [InlineData(1, 18)]
    [InlineData(1.25, 12)]
    [InlineData(1.5, 12)]
    public void ClicksSelectionAndEditorMatchTheCellsAtFractionalSizes(double scaling, double fontSize) {
        SetRenderScaling(scaling);
        Sheet.UpdateSelection(13, 0);
        Sheet.SetFontSizeForSelection(fontSize);
        Sheet.ColumnHeaders[0].Width = 90.3;
        Settle();
        var panel = View.FindControl<Panel>("CellPanel")!;
        var cell = Sheet.Rows[13].Cells[1];
        var control = View.GetVisualDescendants().OfType<TextBlock>().Single(text => text.DataContext == cell).GetVisualParent()!;
        var bounds = new Rect(control.TranslatePoint(default, panel)!.Value, control.Bounds.Size);

        var point = panel.TranslatePoint(bounds.TopLeft + new Point(1, 1), Window)!.Value;
        Click(point);
        Assert.Same(cell, Sheet.SelectedCell);
        AssertClose(bounds, Sheet.SelectionBounds);
        Press(PhysicalKey.F2);
        AssertClose(bounds, Editor.Bounds);

        static void AssertClose(Rect expected, Rect actual) {
            Assert.Equal(expected.X, actual.X, 3);
            Assert.Equal(expected.Y, actual.Y, 3);
            Assert.Equal(expected.Width, actual.Width, 3);
            Assert.Equal(expected.Height, actual.Height, 3);
        }
    }

    [AvaloniaTheory]
    [InlineData(1.25)]
    [InlineData(1.5)]
    public void TheFirstPixelOfACellBelongsToThatCell(double scaling) {
        SetRenderScaling(scaling);
        Settle();
        var panel = View.FindControl<Panel>("CellPanel")!;
        double height = Math.Ceiling(25 * scaling) / scaling;
        for (int row = 1; row <= 10; row++) {
            var point = panel.TranslatePoint(new Point(280, row * height), Window)!.Value;
            Click(point);
            Assert.Equal($"C{row + 1}", Sheet.CurrentAddress);
        }

        Window.MouseDown(panel.TranslatePoint(new Point(280, 30), Window)!.Value, MouseButton.Left);
        var outside = panel.TranslatePoint(new Point(280, -0.0005), Window)!.Value;
        Window.MouseMove(outside, RawInputModifiers.LeftMouseButton);
        Window.MouseUp(outside, MouseButton.Left);
        Assert.Equal("C2", Sheet.CurrentAddress);
    }

    [AvaloniaFact]
    public void ScaleChangeHidesTheReferenceOutline() {
        Type("=");
        var point = View.FindControl<Panel>("CellPanel")!.TranslatePoint(new Point(130, 330), Window)!.Value;
        Click(point);
        Assert.True(Sheet.IsRefSelectionVisible);
        SetRenderScaling(1.25);
        Assert.False(Sheet.IsRefSelectionVisible);
        Assert.Equal("=B14", Editor.Text);
    }

    // The headless platform has no public way to change the scaling of a window.
    private void SetRenderScaling(double scaling) {
        var platform = Window.PlatformImpl!;
        var type = platform.GetType();
        type.GetField("<RenderScaling>k__BackingField", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(platform, scaling);
        ((Action<double>)type.GetProperty("ScalingChanged")!.GetValue(platform)!)(scaling);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void DragBackOrEscapeCancelsFillWithoutAnEdit(bool escape) {
        Sheet.Worksheet.SetCell(0, 0, "keep");
        Settle();
        bool captureLost = false;
        Handle.PointerCaptureLost += (_, _) => captureLost = true;
        var start = Handle.TranslatePoint(new Point(4, 4), Window)!.Value;
        var end = start + new Vector(10, 55);
        Window.MouseDown(start, MouseButton.Left);
        Window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        Settle();
        Assert.True(Preview.IsVisible);
        if (escape) {
            Press(PhysicalKey.Escape);
            Assert.True(captureLost);
        }
        else {
            end = start - new Vector(10, 10);
            Window.MouseMove(end, RawInputModifiers.LeftMouseButton);
            Settle();
        }
        Assert.False(Preview.IsVisible);
        Window.MouseUp(end, MouseButton.Left);
        Settle();
        Assert.True(captureLost);
        Assert.True(Handle.IsVisible);
        Assert.Equal("A1", Sheet.CurrentAddress);
        Assert.Empty(Sheet.Rows[1].Cells[0].Expression);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void DragAboveFirstRowDoesNotScrollBackToTheAnchor() {
        Sheet.UpdateSelection(0, 11);
        var viewer = View.FindControl<ScrollViewer>("MainScrollViewer")!;
        viewer.Offset = new Vector(600, 0);
        Settle();
        var start = Handle.TranslatePoint(new Point(4, 4), Window)!.Value;
        var end = start - new Vector(10, 35);
        Window.MouseDown(start, MouseButton.Left);
        Window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        Window.MouseUp(end, MouseButton.Left);
        Settle();
        Assert.Equal(600, viewer.Offset.X);
        Assert.Equal("A1:L1", Sheet.CurrentAddress);
    }

    [AvaloniaTheory]
    [InlineData(10, 55, "A1:A4", 3, 0)]
    [InlineData(140, 10, "A1:C1", 0, 2)]
    public void DragPreviewsAndFillsOnlyTheDominantAxis(double dx, double dy, string range, int row, int col) {
        Sheet.SelectedCell!.Expression = "5";
        Settle();
        var start = Handle.TranslatePoint(new Point(4, 4), Window)!.Value;
        var end = start + new Vector(dx, dy);
        Window.MouseDown(start, MouseButton.Left);
        Window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        Settle();
        Assert.True(Preview.IsVisible);
        Assert.Equal(row == 0 ? 240 : 120, Preview.Width);
        Assert.Equal(row == 0 ? 25 : 75, Preview.Height);
        Assert.Empty(Sheet.Rows[row].Cells[col].Expression);
        Window.MouseUp(end, MouseButton.Left);
        Settle();
        Assert.False(Preview.IsVisible);
        Assert.Equal(range, Sheet.CurrentAddress);
        Assert.Equal("5", Sheet.Rows[row].Cells[col].Expression);
        Assert.Empty(Sheet.Rows[1].Cells[1].Expression);
        Sheet.Undo();
        Assert.Empty(Sheet.Rows[row].Cells[col].Expression);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void DoubleClickRenameRejectsDuplicatesAndSupportsEscape(bool cancel) {
        ViewModel.AddNewSheet();
        Sheet.StartSelection(0, 0);
        Settle();
        var handle = Handle;
        Assert.True(handle.IsVisible);
        var tab = Window.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "Sheet2");
        Click(tab);
        Click(tab);
        var dialog = Assert.IsType<RenameSheetDialog>(Assert.Single(Window.OwnedWindows));
        Assert.False(handle.IsVisible);
        var input = dialog.FindControl<TextBox>("SheetName")!;
        input.Text = "sheet1";
        dialog.KeyPressQwerty(PhysicalKey.Enter, RawInputModifiers.None);
        Settle();
        Assert.True(dialog.FindControl<TextBlock>("Error")!.IsVisible);
        Assert.Equal("Sheet2", tab.Text);

        input.Text = "Q1 Budget";
        dialog.KeyPressQwerty(cancel ? PhysicalKey.Escape : PhysicalKey.Enter, RawInputModifiers.None);
        Settle();
        Assert.Empty(Window.OwnedWindows);
        Assert.Equal(cancel ? "Sheet2" : "Q1 Budget", tab.Text);
        Assert.Equal(!cancel, ViewModel.HasUnsavedChanges);
        Assert.True(handle.IsVisible);
    }
}

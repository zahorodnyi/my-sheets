using System.Reflection;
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

public sealed class SheetInteractionTests : IDisposable {
    private readonly MainWindowViewModel _main = new();
    private readonly MainWindow _window;
    private SheetViewModel Sheet => _main.ActiveSheet!;
    private SheetView View => _window.GetVisualDescendants().OfType<SheetView>().Single();
    private TextBox Editor => View.FindControl<TextBox>("FloatingEditor")!;
    private TextBox Bar => _window.FindControl<TextBox>("FormulaBar")!;
    private Border Handle => View.FindControl<Border>("FillHandle")!;
    private Control Preview => View.FindControl<Control>("FillPreview")!;

    public SheetInteractionTests() {
        _window = new MainWindow { DataContext = _main, Width = 1200, Height = 600 };
        _window.Show();
        Sheet.StartSelection(0, 0);
        View.Focus();
        Settle();
    }

    public void Dispose() {
        _window.DataContext = null;
        _window.Close();
    }

    private static void Settle() => Dispatcher.UIThread.RunJobs();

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
        _window.KeyTextInput("=1+2");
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
        var box = name == "FloatingEditor" ? Editor : _window.FindControl<TextBox>(name)!;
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
        _window.KeyTextInput("=1+");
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
        string path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.json");
        try {
            _main.WorkbookFilePath = path;
            if (bar) Bar.Focus();
            else Press(PhysicalKey.F2);
            _window.KeyTextInput("typed value");
            Press(PhysicalKey.S, bar ? RawInputModifiers.Control : RawInputModifiers.Meta);
            Assert.False(Editor.IsVisible);
            Assert.Equal("typed value", Sheet.SelectedCell!.Expression);
            Assert.False(Sheet.HasUnsavedChanges);
            Assert.Contains("typed value", File.ReadAllText(path));
        }
        finally {
            File.Delete(path);
        }
    }

    private sealed class SavePathDialog(string path) : IUnsavedChangesDialogs {
        public Task<string?> PickSavePathAsync() => Task.FromResult<string?>(path);
        public Task<UnsavedChangesChoice> AskToSaveAsync(string? removedSheet, string? saveError) =>
            throw new InvalidOperationException("Unexpected close prompt");
    }

    [AvaloniaFact]
    public void SaveAsCommitsToTheChosenPathWithoutOverwritingTheOriginal() {
        string original = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.json");
        string copy = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.json");
        try {
            _main.SaveWorkbook(original);
            string before = File.ReadAllText(original);
            _main.Dialogs = new SavePathDialog(copy);
            Bar.Focus();
            _window.KeyTextInput("new value");
            Press(PhysicalKey.S, RawInputModifiers.Control | RawInputModifiers.Shift);
            Assert.Equal(copy, _main.WorkbookFilePath);
            Assert.Contains("new value", File.ReadAllText(copy));
            Assert.Equal(before, File.ReadAllText(original));
            Assert.False(Editor.IsVisible);
        }
        finally {
            File.Delete(original);
            File.Delete(copy);
        }
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WindowModalsBlockSheetActionsEvenWhenKeysAreSentToTheSheet(bool unsaved) {
        Sheet.SelectedCell!.Expression = "keep";
        Task<UnsavedChangesChoice>? choice = null;
        if (unsaved) choice = _window.AskToSaveAsync(null, null);
        else _window.OpenFile(Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.json"));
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
            _window.OwnedWindows.Single().Close();
            Assert.Equal(UnsavedChangesChoice.Cancel, await choice);
        }
        else Press(PhysicalKey.Enter);
        Settle();
        Assert.Empty(_window.OwnedWindows);
        Assert.False(Editor.IsVisible);
        Assert.True(Handle.IsVisible);
    }

    private void Press(PhysicalKey key, RawInputModifiers modifiers = RawInputModifiers.None) {
        _window.KeyPressQwerty(key, modifiers);
        _window.KeyReleaseQwerty(key, modifiers);
        Settle();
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
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        var panel = View.FindControl<Panel>("CellPanel")!;
        var cell = Sheet.Rows[13].Cells[1];
        var control = View.GetVisualDescendants().OfType<TextBlock>().Single(text => text.DataContext == cell).GetVisualParent()!;
        var bounds = new Rect(control.TranslatePoint(default, panel)!.Value, control.Bounds.Size);

        var point = panel.TranslatePoint(bounds.TopLeft + new Point(1, 1), _window)!.Value;
        _window.MouseDown(point, MouseButton.Left);
        _window.MouseUp(point, MouseButton.Left);
        Settle();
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
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        var panel = View.FindControl<Panel>("CellPanel")!;
        double height = Math.Ceiling(25 * scaling) / scaling;
        for (int row = 1; row <= 10; row++) {
            var point = panel.TranslatePoint(new Point(280, row * height), _window)!.Value;
            _window.MouseDown(point, MouseButton.Left);
            _window.MouseUp(point, MouseButton.Left);
            Assert.Equal($"C{row + 1}", Sheet.CurrentAddress);
        }

        _window.MouseDown(panel.TranslatePoint(new Point(280, 30), _window)!.Value, MouseButton.Left);
        var outside = panel.TranslatePoint(new Point(280, -0.0005), _window)!.Value;
        _window.MouseMove(outside, RawInputModifiers.LeftMouseButton);
        _window.MouseUp(outside, MouseButton.Left);
        Assert.Equal("C2", Sheet.CurrentAddress);
    }

    [AvaloniaFact]
    public void ScaleChangeHidesTheReferenceOutline() {
        _window.KeyTextInput("=");
        var point = View.FindControl<Panel>("CellPanel")!.TranslatePoint(new Point(130, 330), _window)!.Value;
        _window.MouseDown(point, MouseButton.Left);
        _window.MouseUp(point, MouseButton.Left);
        Assert.True(Sheet.IsRefSelectionVisible);
        SetRenderScaling(1.25);
        Assert.False(Sheet.IsRefSelectionVisible);
        Assert.Equal("=B14", Editor.Text);
    }

    // The headless platform has no public way to change the scaling of a window.
    private void SetRenderScaling(double scaling) {
        var platform = _window.PlatformImpl!;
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
        var start = Handle.TranslatePoint(new Point(4, 4), _window)!.Value;
        var end = start + new Vector(10, 55);
        _window.MouseDown(start, MouseButton.Left);
        _window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        Settle();
        Assert.True(Preview.IsVisible);
        if (escape) {
            Press(PhysicalKey.Escape);
            Assert.True(captureLost);
        }
        else {
            end = start - new Vector(10, 10);
            _window.MouseMove(end, RawInputModifiers.LeftMouseButton);
            Settle();
        }
        Assert.False(Preview.IsVisible);
        _window.MouseUp(end, MouseButton.Left);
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
        var start = Handle.TranslatePoint(new Point(4, 4), _window)!.Value;
        var end = start - new Vector(10, 35);
        _window.MouseDown(start, MouseButton.Left);
        _window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        _window.MouseUp(end, MouseButton.Left);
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
        var start = Handle.TranslatePoint(new Point(4, 4), _window)!.Value;
        var end = start + new Vector(dx, dy);
        _window.MouseDown(start, MouseButton.Left);
        _window.MouseMove(end, RawInputModifiers.LeftMouseButton);
        Settle();
        Assert.True(Preview.IsVisible);
        Assert.Equal(row == 0 ? 240 : 120, Preview.Width);
        Assert.Equal(row == 0 ? 25 : 75, Preview.Height);
        Assert.Empty(Sheet.Rows[row].Cells[col].Expression);
        _window.MouseUp(end, MouseButton.Left);
        Settle();
        Assert.False(Preview.IsVisible);
        Assert.Equal(range, Sheet.CurrentAddress);
        Assert.Equal("5", Sheet.Rows[row].Cells[col].Expression);
        Assert.Empty(Sheet.Rows[1].Cells[1].Expression);
        Sheet.Undo();
        Assert.Empty(Sheet.Rows[row].Cells[col].Expression);
    }
}

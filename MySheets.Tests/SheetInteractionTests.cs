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

    private void Press(PhysicalKey key, RawInputModifiers modifiers = RawInputModifiers.None) {
        _window.KeyPressQwerty(key, modifiers);
        _window.KeyReleaseQwerty(key, modifiers);
        Settle();
    }

    [AvaloniaFact]
    public void HandleTracksSelectionResizeHistoryAndEditing() {
        void CheckPosition() {
            Settle();
            Assert.True(Handle.IsVisible);
            Assert.Equal(Sheet.SelectionX + Sheet.SelectionWidth, Canvas.GetLeft(Handle) + 4);
            Assert.Equal(Sheet.SelectionY + Sheet.SelectionHeight, Canvas.GetTop(Handle) + 4);
        }
        CheckPosition();
        Sheet.StartSelection(1, 1);
        Sheet.UpdateSelection(2, 2);
        Sheet.ColumnHeaders[0].Width = 160;
        Sheet.Rows[0].Height = 40;
        CheckPosition();
        Assert.Equal(400, Canvas.GetLeft(Handle) + 4);
        Assert.Equal(90, Canvas.GetTop(Handle) + 4);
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
        Sheet.IsSelectionVisible = false;
        Assert.False(Handle.IsVisible);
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

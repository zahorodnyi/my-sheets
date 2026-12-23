using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.Tests;
using MySheets.UI;
using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

[assembly: AvaloniaTestApplication(typeof(HeadlessAppBuilder))]

namespace MySheets.Tests;

public static class HeadlessAppBuilder {
    public static AppBuilder BuildAvaloniaApp() =>
        AppBuilder.Configure<App>().UseHeadless(new AvaloniaHeadlessPlatformOptions());
}

public class FormulaBarEditingTests {
    private readonly MainWindowViewModel _viewModel = new();
    private readonly MainWindow _window;

    public FormulaBarEditingTests() {
        _window = new MainWindow { DataContext = _viewModel, Width = 1200, Height = 600 };
        _window.Show();
        Sheet.StartSelection(0, 0);
        View.Focus();
        Settle();
    }

    private SheetViewModel Sheet => _viewModel.ActiveSheet!;
    private CellViewModel A1 => Sheet.Rows[0].Cells[0];
    private SheetView View => _window.GetVisualDescendants().OfType<SheetView>().Single();
    private TextBox FormulaBar => _window.FindControl<TextBox>("FormulaBar")!;
    private TextBox FloatingEditor => View.FindControl<TextBox>("FloatingEditor")!;
    private bool IsErrorVisible => View.FindControl<Grid>("ValidationPopup")!.IsVisible;

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void TypingStaysInTheBufferUntilEnterRecordsOneEdit(bool useFormulaBar) {
        if (useFormulaBar) {
            Focus(FormulaBar);
        }
        foreach (char key in "=1+2") {
            Type(key.ToString());
            Assert.Equal(string.Empty, A1.Expression);
            Assert.False(Sheet.History.CanUndo);
            Assert.Equal(FloatingEditor.Text, FormulaBar.Text);
        }
        Assert.Equal("=1+2", FormulaBar.Text);

        Press(PhysicalKey.Enter);
        Assert.Equal("=1+2", A1.Expression);
        Assert.Equal(3d, A1.Value);
        Assert.Same(Sheet.Rows[1].Cells[0], Sheet.SelectedCell);
        Assert.Equal(string.Empty, FormulaBar.Text);

        Sheet.Undo();
        Assert.Equal(string.Empty, A1.Expression);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void EscapeDiscardsTheBufferWithoutTouchingHistory(bool useFormulaBar) {
        Commit("5");
        if (useFormulaBar) {
            Focus(FormulaBar);
        }
        Type("=1+");
        Press(PhysicalKey.Escape);

        Assert.Equal("5", A1.Expression);
        Assert.Equal("5", FormulaBar.Text);
        Assert.Equal("5", FloatingEditor.Text);
        Assert.False(FloatingEditor.IsVisible);
        Sheet.Undo();
        Assert.Equal(string.Empty, A1.Expression);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void InvalidFormulaNeverReachesTheModel() {
        Type("=1+");
        Press(PhysicalKey.Enter);
        Assert.True(IsErrorVisible);
        Assert.Equal("=1+", FormulaBar.Text);
        Assert.Equal(string.Empty, A1.Expression);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void MovingBetweenEditorsKeepsTheBuffer() {
        Type("=1+");
        Focus(FormulaBar);
        Assert.False(IsErrorVisible);
        Assert.Equal("=1+", FormulaBar.Text);
        FormulaBar.CaretIndex = 3;
        Type("2");
        Focus(FloatingEditor);
        Assert.Equal("=1+2", FloatingEditor.Text);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void LeavingTheFormulaBarCommitsOnce() {
        Focus(FormulaBar);
        Type("12");
        Focus(_window.GetVisualDescendants().OfType<Button>().First());
        Assert.Equal("12", A1.Expression);
        Assert.False(FloatingEditor.IsVisible);
        Sheet.Undo();
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void FormulaBarContextMenuKeepsTheEditOpen() {
        Focus(FormulaBar);
        Type("12");
        FormulaBar.ContextFlyout!.ShowAt(FormulaBar);
        Settle();
        Assert.True(FloatingEditor.IsVisible);
        Assert.False(Sheet.History.CanUndo);
        FormulaBar.ContextFlyout.Hide();
        Settle();
        Assert.True(FloatingEditor.IsVisible);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void UndoShortcutWhileEditingLeavesCommittedCellsAlone(bool useFormulaBar) {
        Commit("5");
        Sheet.StartSelection(0, 1);
        if (useFormulaBar) {
            Focus(FormulaBar);
        }
        Type("7");
        Press(PhysicalKey.Z, RawInputModifiers.Control);
        Press(PhysicalKey.Z, RawInputModifiers.Control);
        Assert.Equal("5", A1.Expression);
        Assert.Equal(string.Empty, FloatingEditor.Text);
        Assert.Equal(string.Empty, FormulaBar.Text);
        Assert.True(FloatingEditor.IsVisible);
    }

    [AvaloniaFact]
    public void InsertedFunctionIsCancelledOrCommittedAsOneEdit() {
        Commit("5");
        InsertSum();
        Assert.Equal("=SUM()", FormulaBar.Text);
        Assert.Equal(5, FloatingEditor.CaretIndex);
        Assert.Equal("5", A1.Expression);
        Press(PhysicalKey.Escape);
        Assert.Equal("5", A1.Expression);
        Assert.Equal("5", FormulaBar.Text);

        InsertSum();
        Type("B1:B2");
        Press(PhysicalKey.Enter);
        Assert.Equal("=SUM(B1:B2)", A1.Expression);
        Sheet.Undo();
        Assert.Equal("5", A1.Expression);
    }

    [AvaloniaFact]
    public void ClickedReferenceIsInsertedIntoTheFormulaBarBuffer() {
        Focus(FormulaBar);
        Type("=");
        var panel = View.FindControl<Panel>("CellPanel")!;
        double x = Sheet.ColumnHeaders[0].Width + 5;
        double y = Sheet.Rows[0].Height + 5;
        var point = panel.TranslatePoint(new Point(x, y), _window)!.Value;
        _window.MouseDown(point, MouseButton.Left);
        _window.MouseUp(point, MouseButton.Left);
        Settle();
        Assert.Equal("=B2", FormulaBar.Text);
        Assert.Equal("=B2", FloatingEditor.Text);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void FormulaBarFollowsSelectionHistoryClearingAndSheets() {
        Commit("5");
        Assert.Equal("5", FormulaBar.Text);
        Sheet.StartSelection(0, 1);
        Assert.Equal(string.Empty, FormulaBar.Text);
        Sheet.StartSelection(0, 0);
        Assert.Equal("5", FormulaBar.Text);
        Press(PhysicalKey.Delete);
        Assert.Equal(string.Empty, FormulaBar.Text);
        Sheet.Undo();
        Assert.Equal("5", FormulaBar.Text);
        Sheet.Redo();
        Assert.Equal(string.Empty, FormulaBar.Text);
        Sheet.Undo();

        var first = Sheet;
        _viewModel.AddNewSheet();
        Settle();
        Assert.Equal(string.Empty, FormulaBar.Text);
        _viewModel.ActiveSheet = first;
        Settle();
        Assert.Equal("5", FormulaBar.Text);
        _viewModel.Sheets.ToList().ForEach(_viewModel.CloseSheet);
        Settle();
        Assert.True(string.IsNullOrEmpty(FormulaBar.Text));
    }

    [AvaloniaFact]
    public void HistoryKeepsAHundredEdits() {
        for (int i = 1; i <= 101; i++) {
            A1.Expression = i.ToString();
        }
        while (Sheet.History.CanUndo) {
            Sheet.Undo();
        }
        Assert.Equal("1", A1.Expression);
    }

    [AvaloniaFact]
    public void FormulaBarFillsTheWindowWidth() {
        double width = FormulaBar.Bounds.Width;
        _window.Width += 200;
        Settle();
        Assert.Equal(width + 200, FormulaBar.Bounds.Width, 1);
    }

    private void Commit(string text) {
        A1.Expression = text;
        Settle();
    }

    private void InsertSum() {
        var button = _window.GetVisualDescendants().OfType<Button>()
            .Single(item => Equals(ToolTip.GetTip(item), "Functions"));
        button.Focus();
        button.Flyout!.ShowAt(button);
        Settle();
        var item = ((MenuFlyout)button.Flyout).Items.OfType<MenuItem>().First();
        item.Focus();
        Press(PhysicalKey.Enter);
        Assert.False(button.Flyout.IsOpen);
    }

    private static void Focus(Control control) {
        Assert.True(control.Focus());
        Settle();
    }

    private void Type(string text) {
        _window.KeyTextInput(text);
        Settle();
    }

    private void Press(PhysicalKey key, RawInputModifiers modifiers = RawInputModifiers.None) {
        _window.KeyPressQwerty(key, modifiers);
        _window.KeyReleaseQwerty(key, modifiers);
        Settle();
    }

    private static void Settle() => Dispatcher.UIThread.RunJobs();
}

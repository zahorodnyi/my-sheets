using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Styling;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public sealed class FormulaBarEditingTests : MainWindowTestBase {
    public FormulaBarEditingTests() {
        Sheet.StartSelection(0, 0);
        View.Focus();
        Settle();
    }

    private CellViewModel A1 => Sheet.Rows[0].Cells[0];
    private TextBox FormulaBar => Window.FindControl<TextBox>("FormulaBar")!;
    private TextBox FloatingEditor => View.FindControl<TextBox>("FloatingEditor")!;
    private Button FunctionsButton => Window.GetVisualDescendants().OfType<Button>()
        .Single(button => Equals(ToolTip.GetTip(button), "Functions"));
    private Button ErrorButton => View.FindControl<Grid>("ValidationPopup")!.GetVisualDescendants().OfType<Button>().Single();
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
        Assert.Equal("3", A1.Value);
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

    [AvaloniaTheory]
    [InlineData(false, PhysicalKey.Escape)]
    [InlineData(false, PhysicalKey.Enter)]
    [InlineData(true, PhysicalKey.Escape)]
    [InlineData(true, PhysicalKey.Enter)]
    public void DismissingTheErrorReturnsToTheEditorThatWasInUse(bool useFormulaBar, PhysicalKey key) {
        var editor = StartInvalidEdit(useFormulaBar);
        Press(PhysicalKey.Enter);
        Assert.True(IsErrorVisible);
        Assert.True(ErrorButton.IsFocused);

        Press(key);
        Assert.False(IsErrorVisible);
        Assert.True(editor.IsFocused);
        Assert.Equal("=1+", editor.Text);
        Type("2");
        Press(PhysicalKey.Enter);
        Assert.Equal("=1+2", A1.Expression);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClickingOkReturnsToTheEditorAfterFocusWasLost(bool useFormulaBar) {
        var editor = StartInvalidEdit(useFormulaBar);
        Click(FunctionsButton);
        Assert.True(IsErrorVisible);
        Assert.False(FunctionsButton.Flyout!.IsOpen);
        Assert.True(ErrorButton.IsFocused);
        Click(ErrorButton);
        Assert.False(IsErrorVisible);
        Assert.True(editor.IsFocused);
        Assert.Equal("=1+", editor.Text);
    }

    [AvaloniaFact]
    public void KeysDoNotReachTheEditorOrTheSheetBehindTheError() {
        Commit("5");
        Sheet.StartSelection(0, 1);
        var editor = StartInvalidEdit(false);
        Press(PhysicalKey.Enter);
        Type("9");
        Assert.Equal("=1+", editor.Text);
        Press(PhysicalKey.Z, RawInputModifiers.Control);
        Assert.True(IsErrorVisible);
        Assert.Equal("=1+", editor.Text);
        Assert.Equal("5", A1.Expression);
    }

    [AvaloniaFact]
    public void ClickingTheFormulaBarDismissesTheErrorAndKeepsTheBuffer() {
        StartInvalidEdit(false);
        Press(PhysicalKey.Enter);
        Click(FormulaBar);
        Assert.False(IsErrorVisible);
        Assert.True(FormulaBar.IsFocused);
        Assert.Equal("=1+", FormulaBar.Text);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void SwitchingSheetsDropsTheInvalidEditAndItsError(bool useFormulaBar) {
        var first = Sheet;
        ViewModel.AddNewSheet();
        ViewModel.ActiveSheet = first;
        Settle();
        View.Focus();
        StartInvalidEdit(useFormulaBar);
        Click(Window.GetVisualDescendants().OfType<ListBoxItem>().Last());
        Assert.NotSame(first, Sheet);
        Assert.False(IsErrorVisible);
        Assert.Equal(string.Empty, FormulaBar.Text);
        Assert.False(first.History.CanUndo);
    }

    [AvaloniaFact]
    public void ClosingTheSheetDropsItsError() {
        ViewModel.AddNewSheet();
        Sheet.StartSelection(0, 0);
        Settle();
        View.Focus();
        StartInvalidEdit(false);
        Press(PhysicalKey.Enter);
        Assert.True(IsErrorVisible);
        Assert.True(ViewModel.CloseSheetAsync(Sheet).IsCompletedSuccessfully);
        Settle();
        Assert.False(IsErrorVisible);
    }

    [AvaloniaFact]
    public void FormulaBarDropsTextTypedWithoutASelectedCell() {
        ViewModel.AddNewSheet();
        Settle();
        Assert.Null(Sheet.SelectedCell);
        Focus(FormulaBar);
        Type("12");
        Focus(FunctionsButton);
        Assert.Equal(string.Empty, FormulaBar.Text);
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
        Focus(Window.GetVisualDescendants().OfType<Button>().First());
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
    public void NumberFormatToolsUpdateCellTextAndLeaveTheFormulaBarIntact() {
        Button Tool(string tip) => Window.GetVisualDescendants().OfType<Button>()
            .Single(button => Equals(ToolTip.GetTip(button), tip));

        Commit("=15/100");
        var display = View.GetVisualDescendants().OfType<TextBlock>().Single(text => text.DataContext == A1);
        Assert.Equal("0.15", display.Text);
        Click(Tool("Format as percent"));
        Assert.Equal("15%", display.Text);
        Click(Tool("Increase decimal places"));
        Assert.Equal("15.0%", display.Text);
        Click(Tool("Decrease decimal places"));
        Assert.Equal("15%", display.Text);

        var formats = Tool("Number format");
        Click(formats);
        var menu = Assert.IsType<MenuFlyout>(formats.Flyout);
        var currency = menu.Items.OfType<MenuItem>().Single(item => Equals(item.CommandParameter, "$#,##0.00"));
        Focus(currency);
        Press(PhysicalKey.Enter);
        Assert.Equal("$0.15", display.Text);
        Assert.Equal("=15/100", FormulaBar.Text);
        Sheet.Undo();
        Settle();
        Assert.Equal("15%", display.Text);
    }

    [AvaloniaFact]
    public void FunctionsMenuOffersEverySupportedFunction() {
        var flyout = Assert.IsType<MenuFlyout>(FunctionsButton.Flyout);
        string[] expected = [
            "SUM", "AVERAGE", "MEDIAN", "MAX", "MIN",
            "IF", "IFERROR", "AND", "OR", "NOT",
            "COUNT", "COUNTA", "COUNTIF", "SUMIF",
            "ROUND", "ABS", "SQRT", "MOD"
        ];
        var items = flyout.Items.OfType<MenuItem>().ToArray();
        Assert.Equal(expected, items.Select(item => item.Header));
    }

    [AvaloniaTheory]
    [InlineData("IF", "1,TRUE,FALSE", "TRUE")]
    [InlineData("NOT", "TRUE", "FALSE")]
    [InlineData("COUNTIF", "B1:B2,1", "0")]
    [InlineData("MOD", "-7,3", "2")]
    public void MenuFunctionStartsAnEditAndDisplaysTheResult(string name, string arguments, string expected) {
        InsertFunction(name);
        Assert.Equal($"={name}()", FormulaBar.Text);
        Assert.Equal(name.Length + 2, FloatingEditor.CaretIndex);
        Type(arguments);
        Press(PhysicalKey.Enter);
        Assert.Equal($"={name}({arguments})", A1.Expression);
        Assert.Equal(expected, A1.Value);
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
        Click(CellPoint(1, 1));
        Assert.Equal("=B2", FormulaBar.Text);
        Assert.Equal("=B2", FloatingEditor.Text);
        Assert.False(Sheet.History.CanUndo);
    }

    [AvaloniaFact]
    public void ClickedReferenceReplacesTheOneAtTheCaret() {
        Type("=A1+B2");
        Click(CellPoint(2, 2));
        Assert.Equal("=A1+C3", FloatingEditor.Text);
        FloatingEditor.CaretIndex = 3;
        Click(CellPoint(3, 3));
        Assert.Equal("=D4+C3", FloatingEditor.Text);
        Assert.Equal(3, FloatingEditor.CaretIndex);
    }

    [AvaloniaFact]
    public void DraggedRangeIsInsertedIntoTheFormulaBarBuffer() {
        Focus(FormulaBar);
        Type("=SUM(");
        Window.MouseDown(CellPoint(1, 1), MouseButton.Left);
        Window.MouseMove(CellPoint(2, 2), RawInputModifiers.LeftMouseButton);
        Window.MouseMove(CellPoint(3, 2), RawInputModifiers.LeftMouseButton);
        Window.MouseUp(CellPoint(3, 2), MouseButton.Left);
        Settle();
        Assert.Equal("=SUM(B2:C4", FormulaBar.Text);
        Assert.Equal("=SUM(B2:C4", FloatingEditor.Text);
        Assert.True(FormulaBar.IsFocused);
        Assert.False(Sheet.History.CanUndo);
        Type(")");
        Press(PhysicalKey.Enter);
        Assert.Equal("=SUM(B2:C4)", A1.Expression);
    }

    [AvaloniaTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void TypingAfterAClickedReferenceRemovesItsHighlight(bool useFormulaBar) {
        if (useFormulaBar) {
            Focus(FormulaBar);
        }
        Type("=");
        Click(CellPoint(1, 1));
        Assert.True(Sheet.IsRefSelectionVisible);
        Assert.Equal(new Rect(120, 25, 120, 25), Sheet.RefSelectionBounds);
        Type("+1");
        Assert.False(Sheet.IsRefSelectionVisible);
        Assert.Equal("=B2+1", FormulaBar.Text);
    }

    [AvaloniaFact]
    public void ChangingTheSelectionOrSheetFromCodeRemovesTheReferenceHighlight() {
        var sheet = Sheet;
        Type("=");
        Click(CellPoint(1, 1));
        Assert.True(sheet.IsRefSelectionVisible);
        sheet.StartSelection(2, 2);
        Assert.False(sheet.IsRefSelectionVisible);

        View.Focus();
        Type("=");
        Click(CellPoint(1, 1));
        Assert.True(sheet.IsRefSelectionVisible);
        ViewModel.AddNewSheet();
        Settle();
        ViewModel.ActiveSheet = sheet;
        Settle();
        Assert.False(sheet.IsRefSelectionVisible);
    }

    [AvaloniaTheory]
    [InlineData(RawInputModifiers.Control | RawInputModifiers.Alt, "€")]
    [InlineData(RawInputModifiers.Control, "")]
    public void AltGrTypesIntoTheSheetButShortcutsDoNot(RawInputModifiers modifiers, string expected) {
        Window.KeyPressQwerty(PhysicalKey.E, modifiers);
        Type("€");
        Assert.Equal(expected, FormulaBar.Text);
        Assert.Equal(expected.Length > 0, FloatingEditor.IsVisible);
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
        ViewModel.AddNewSheet();
        Settle();
        Assert.Equal(string.Empty, FormulaBar.Text);
        ViewModel.ActiveSheet = first;
        Settle();
        Assert.Equal("5", FormulaBar.Text);
        foreach (var sheet in ViewModel.Sheets.ToList()) {
            sheet.HasUnsavedChanges = false;
            Assert.True(ViewModel.CloseSheetAsync(sheet).IsCompletedSuccessfully);
        }
        Settle();
        Assert.True(string.IsNullOrEmpty(FormulaBar.Text));
    }

    [AvaloniaFact]
    public void AppKeepsTheLightThemeItsColorsAreMadeFor() =>
        Assert.Equal(ThemeVariant.Light, Application.Current!.RequestedThemeVariant);

    [AvaloniaFact]
    public void FormulaBarFillsTheWindowWidth() {
        double width = FormulaBar.Bounds.Width;
        Window.Width += 200;
        Settle();
        Assert.Equal(width + 200, FormulaBar.Bounds.Width, 1);
    }

    private void Commit(string text) {
        A1.Expression = text;
        Settle();
    }

    private TextBox StartInvalidEdit(bool useFormulaBar) {
        if (useFormulaBar) {
            Focus(FormulaBar);
        }
        Type("=1+");
        return useFormulaBar ? FormulaBar : FloatingEditor;
    }

    private Point CellPoint(int row, int col) {
        double x = Sheet.ColumnHeaders.Take(col).Sum(column => column.Width) + 5;
        double y = Sheet.Rows.Take(row).Sum(item => item.Height) + 5;
        return View.FindControl<Panel>("CellPanel")!.TranslatePoint(new Point(x, y), Window)!.Value;
    }

    private void InsertSum() => InsertFunction(null);

    private void InsertFunction(string? name) {
        var button = FunctionsButton;
        button.Focus();
        button.Flyout!.ShowAt(button);
        Settle();
        var items = ((MenuFlyout)button.Flyout).Items.OfType<MenuItem>();
        var item = name == null ? items.First() : items.Single(item => Equals(item.Header, name));
        item.Focus();
        Press(PhysicalKey.Enter);
        Assert.False(button.Flyout.IsOpen);
    }

    private static void Focus(Control control) {
        Assert.True(control.Focus());
        Settle();
    }
}

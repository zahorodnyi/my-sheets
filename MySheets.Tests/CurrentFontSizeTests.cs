using System.Globalization;
using Avalonia.Controls;
using Avalonia.Headless.XUnit;
using Avalonia.Input;

namespace MySheets.Tests;

public sealed class CurrentFontSizeTests : MainWindowTestBase {
    private readonly CultureInfo _culture = CultureInfo.CurrentCulture;

    public CurrentFontSizeTests() {
        Sheet.StartSelection(0, 0);
        Settle();
    }

    public override void Dispose() {
        base.Dispose();
        CultureInfo.CurrentCulture = _culture;
    }

    private TextBox Toolbar => Window.FindControl<TextBox>("FontSizeEditor")!;

    [AvaloniaFact]
    public void ToolbarFollowsPastingOverTheSelectedCell() {
        Sheet.Rows[0].Cells[0].Expression = "large";
        Sheet.Rows[0].Cells[0].FontSize = 30;
        string text = Sheet.CopySelection();
        Sheet.StartSelection(1, 0);
        AssertToolbar("12");

        Sheet.PasteData(text);
        AssertToolbar("30");
    }

    [AvaloniaFact]
    public void ToolbarShowsOnlyTheSelectedCellOfTheActiveSheet() {
        var first = Sheet;
        first.Rows[0].Cells[1].FontSize = 20;
        AssertToolbar("12");
        first.StartSelection(0, 1);
        AssertToolbar("20");

        ViewModel.AddNewSheet();
        AssertToolbar("12");
        first.Rows[0].Cells[1].FontSize = 24;
        AssertToolbar("12");

        ViewModel.ActiveSheet = first;
        AssertToolbar("24");
        first.Rows[0].Cells[1].FontSize = 18;
        AssertToolbar("18");
    }

    [AvaloniaFact]
    public void ToolbarFollowsUndoAndRedoAfterTypingASize() {
        TypeSize("30");
        Assert.Equal(30, Sheet.SelectedCell!.FontSize);

        Sheet.Undo();
        AssertToolbar("12");
        Sheet.Redo();
        AssertToolbar("30");
    }

    [AvaloniaTheory]
    [InlineData("en-US", "20.5", 20.5)]
    [InlineData("uk-UA", "20,5", 20.5)]
    [InlineData("en-US", "500", 72)]
    public void EnterAppliesTheSizeAndReturnsFocusToTheSheet(string culture, string text, double expected) {
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        TypeSize(text);
        Assert.Equal(expected, Sheet.SelectedCell!.FontSize);
        AssertToolbar(expected == 72 ? "72" : text);

        Press(PhysicalKey.ArrowDown);
        Assert.Equal("A2", Sheet.CurrentAddress);
    }

    [AvaloniaTheory]
    [InlineData("en-US", "12,5")]
    [InlineData("uk-UA", "12.5")]
    [InlineData("en-US", "0")]
    [InlineData("en-US", "large")]
    public void EnterResetsAnInvalidSizeAndReturnsFocusToTheSheet(string culture, string text) {
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
        TypeSize(text);
        Assert.Equal(12, Sheet.SelectedCell!.FontSize);
        Assert.False(Sheet.History.CanUndo);
        AssertToolbar("12");
        Assert.True(View.IsFocused);
    }

    [AvaloniaFact]
    public void ButtonsStopAtTheLimits() {
        ViewModel.CurrentFontSize = 71.5;
        ViewModel.IncreaseFontSizeCommand.Execute(null);
        Assert.Equal(72, ViewModel.CurrentFontSize);
        ViewModel.CurrentFontSize = 6.5;
        ViewModel.DecreaseFontSizeCommand.Execute(null);
        Assert.Equal(6, ViewModel.CurrentFontSize);
    }

    private void TypeSize(string text) {
        Toolbar.Focus();
        Toolbar.Text = text;
        Press(PhysicalKey.Enter);
    }

    private void AssertToolbar(string expected) {
        Settle();
        Assert.Equal(expected, Toolbar.Text);
    }
}

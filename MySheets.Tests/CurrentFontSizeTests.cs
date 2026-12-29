using System.Globalization;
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

public sealed class CurrentFontSizeTests : IDisposable {
    private readonly MainWindowViewModel _main = new();
    private readonly MainWindow _window;
    private readonly CultureInfo _culture = CultureInfo.CurrentCulture;

    public CurrentFontSizeTests() {
        _window = new MainWindow { DataContext = _main };
        _window.Show();
        Sheet.StartSelection(0, 0);
        Settle();
    }

    public void Dispose() {
        _window.DataContext = null;
        _window.Close();
        CultureInfo.CurrentCulture = _culture;
    }

    private SheetViewModel Sheet => _main.ActiveSheet!;
    private TextBox Toolbar => _window.FindControl<TextBox>("FontSizeEditor")!;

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

        _main.AddNewSheet();
        AssertToolbar("12");
        first.Rows[0].Cells[1].FontSize = 24;
        AssertToolbar("12");

        _main.ActiveSheet = first;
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

        _window.KeyPressQwerty(PhysicalKey.ArrowDown, RawInputModifiers.None);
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
        Assert.True(_window.GetVisualDescendants().OfType<SheetView>().Single().IsFocused);
    }

    [AvaloniaFact]
    public void ButtonsStopAtTheLimits() {
        _main.CurrentFontSize = 71.5;
        _main.IncreaseFontSizeCommand.Execute(null);
        Assert.Equal(72, _main.CurrentFontSize);
        _main.CurrentFontSize = 6.5;
        _main.DecreaseFontSizeCommand.Execute(null);
        Assert.Equal(6, _main.CurrentFontSize);
    }

    private void TypeSize(string text) {
        Toolbar.Focus();
        Toolbar.Text = text;
        _window.KeyPressQwerty(PhysicalKey.Enter, RawInputModifiers.None);
        Settle();
    }

    private void AssertToolbar(string expected) {
        Settle();
        Assert.Equal(expected, Toolbar.Text);
    }

    private static void Settle() => Dispatcher.UIThread.RunJobs();
}

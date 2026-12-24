using Avalonia.Controls;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.Views;

namespace MySheets.Tests;

public class CurrentFontSizeTests {
    [Fact]
    public void UndoAndRedoNotifyCurrentFontSize() {
        var main = new MainWindowViewModel();
        var sheet = main.ActiveSheet!;
        sheet.StartSelection(0, 0);
        main.CurrentFontSize = 30;
        var sizes = ObserveCurrentFontSize(main);

        sheet.Undo();
        Assert.Equal([12], sizes);

        sheet.Redo();
        Assert.Equal([12, 30], sizes);
    }

    [Fact]
    public void PastingOverTheSelectedCellNotifiesCurrentFontSize() {
        var main = new MainWindowViewModel();
        var sheet = main.ActiveSheet!;
        sheet.Rows[0].Cells[0].Expression = "large";
        sheet.Rows[0].Cells[0].FontSize = 30;
        sheet.StartSelection(0, 0);
        string text = sheet.CopySelection();
        sheet.StartSelection(1, 0);
        var sizes = ObserveCurrentFontSize(main);

        sheet.PasteData(text);

        Assert.Equal(30, sizes.LastOrDefault());
    }

    [Fact]
    public void OnlyTheSelectedCellOfTheActiveSheetIsObserved() {
        var main = new MainWindowViewModel();
        var firstSheet = main.ActiveSheet!;
        firstSheet.StartSelection(0, 0);
        firstSheet.StartSelection(0, 1);
        var sizes = ObserveCurrentFontSize(main);

        firstSheet.Rows[0].Cells[0].FontSize = 20;
        Assert.Empty(sizes);

        main.AddNewSheet();
        sizes.Clear();
        firstSheet.Rows[0].Cells[1].FontSize = 20;
        firstSheet.StartSelection(0, 0);
        Assert.Empty(sizes);

        main.ActiveSheet = firstSheet;
        sizes.Clear();
        firstSheet.Rows[0].Cells[0].FontSize = 18;
        Assert.Equal([18], sizes);
    }

    [AvaloniaFact]
    public void ToolbarTextFollowsUndoAndRedoAfterTypingASize() {
        var main = new MainWindowViewModel();
        var window = new MainWindow { DataContext = main };
        window.Show();
        main.ActiveSheet!.StartSelection(0, 0);
        Dispatcher.UIThread.RunJobs();
        var toolbar = window.GetVisualDescendants().OfType<TextBox>().First(box => box.Text == "12");

        toolbar.Focus();
        toolbar.Text = "30";
        toolbar.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = Key.Enter });
        Assert.Equal(30, main.ActiveSheet.SelectedCell!.FontSize);

        main.ActiveSheet.Undo();
        Dispatcher.UIThread.RunJobs();
        Assert.Equal("12", toolbar.Text);

        main.ActiveSheet.Redo();
        Dispatcher.UIThread.RunJobs();
        Assert.Equal("30", toolbar.Text);
        window.DataContext = null;
        window.Close();
    }

    private static List<double> ObserveCurrentFontSize(MainWindowViewModel main) {
        var sizes = new List<double>();
        main.PropertyChanged += (_, e) => {
            if (e.PropertyName == nameof(MainWindowViewModel.CurrentFontSize)) {
                sizes.Add(main.CurrentFontSize);
            }
        };
        return sizes;
    }
}

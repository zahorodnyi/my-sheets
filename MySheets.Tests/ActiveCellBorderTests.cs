using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless.XUnit;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

namespace MySheets.Tests;

public class ActiveCellBorderTests {
    [AvaloniaFact]
    public void BorderFollowsFontSizeChangesUndoAndRedo() {
        var (sheet, border) = ShowSheet();
        sheet.StartSelection(0, 0);
        Assert.Equal(new Rect(0, 0, 120, 25), GetRect(border));

        sheet.SetFontSizeForSelection(30);
        Assert.Equal(new Rect(0, 0, 120, 42), GetRect(border));

        sheet.Undo();
        Assert.Equal(new Rect(0, 0, 120, 25), GetRect(border));

        sheet.Redo();
        Assert.Equal(new Rect(0, 0, 120, 42), GetRect(border));
    }

    [AvaloniaFact]
    public void BorderMovesWhenARowAboveIsRestored() {
        var (sheet, border) = ShowSheet();
        sheet.StartSelection(0, 0);
        sheet.SetFontSizeForSelection(30);
        sheet.StartSelection(1, 1);
        Assert.Equal(new Rect(120, 42, 120, 25), GetRect(border));

        sheet.Undo();
        Assert.Equal(new Rect(120, 25, 120, 25), GetRect(border));
    }

    [AvaloniaFact]
    public void BorderCoversOnlyTheActiveCellOfARange() {
        var (sheet, border) = ShowSheet();
        sheet.StartSelection(1, 1);
        sheet.UpdateSelection(0, 0);

        sheet.SetFontSizeForSelection(30);

        Assert.Equal(new Rect(120, 42, 120, 42), GetRect(border));
        Assert.Equal(84, sheet.SelectionBounds.Height);
    }

    private static (SheetViewModel Sheet, Border Border) ShowSheet() {
        var sheet = new SheetViewModel("Sheet");
        var view = new SheetView { DataContext = sheet };
        new Window { Content = view }.Show();
        return (sheet, view.FindControl<Border>("ActiveCellBorder")!);
    }

    private static Rect GetRect(Border border) =>
        new(Canvas.GetLeft(border), Canvas.GetTop(border), border.Width, border.Height);
}

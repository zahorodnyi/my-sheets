using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless.XUnit;

namespace MySheets.Tests;

public sealed class ActiveCellBorderTests : MainWindowTestBase {
    [AvaloniaFact]
    public void BorderFollowsFontSizeChangesUndoAndRedo() {
        Sheet.StartSelection(0, 0);
        Assert.Equal(new Rect(0, 0, 120, 25), BorderRect);

        Sheet.SetFontSizeForSelection(30);
        Assert.Equal(new Rect(0, 0, 120, 42), BorderRect);

        Sheet.Undo();
        Assert.Equal(new Rect(0, 0, 120, 25), BorderRect);

        Sheet.Redo();
        Assert.Equal(new Rect(0, 0, 120, 42), BorderRect);
    }

    [AvaloniaFact]
    public void BorderMovesWhenARowAboveIsRestored() {
        Sheet.StartSelection(0, 0);
        Sheet.SetFontSizeForSelection(30);
        Sheet.StartSelection(1, 1);
        Assert.Equal(new Rect(120, 42, 120, 25), BorderRect);

        Sheet.Undo();
        Assert.Equal(new Rect(120, 25, 120, 25), BorderRect);
    }

    [AvaloniaFact]
    public void BorderCoversOnlyTheActiveCellOfARange() {
        Sheet.StartSelection(1, 1);
        Sheet.UpdateSelection(0, 0);

        Sheet.SetFontSizeForSelection(30);

        Assert.Equal(new Rect(120, 42, 120, 42), BorderRect);
        Assert.Equal(84, Sheet.SelectionBounds.Height);
    }

    private Rect BorderRect {
        get {
            var border = View.FindControl<Border>("ActiveCellBorder")!;
            return new Rect(Canvas.GetLeft(border), Canvas.GetTop(border), border.Width, border.Height);
        }
    }
}

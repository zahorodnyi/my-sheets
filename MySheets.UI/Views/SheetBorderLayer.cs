using Avalonia.Controls;
using Avalonia.Media;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

/// <summary>Draws the cell borders of the sheet in its data context.</summary>
public sealed class SheetBorderLayer : Control {
    public override void Render(DrawingContext context) {
        if (DataContext is not SheetViewModel sheet) return;
        foreach (var rect in SheetBorderLayout.ComputeBorderRects(sheet)) {
            context.FillRectangle(Brushes.Black, rect);
        }
    }
}

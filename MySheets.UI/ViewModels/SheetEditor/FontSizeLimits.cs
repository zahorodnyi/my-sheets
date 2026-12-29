using System;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

internal static class FontSizeLimits {
    private const double Min = 6;
    private const double Max = 72;

    public static double Normalize(double size) =>
        double.IsFinite(size) && size > 0 ? Math.Clamp(size, Min, Max) : CellDefaults.FontSize;
}

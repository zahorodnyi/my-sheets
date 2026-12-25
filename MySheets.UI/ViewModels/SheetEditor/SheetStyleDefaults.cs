using System;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

internal static class SheetStyleDefaults
{
    public const string NumberFormat = CellDefaults.NumberFormat;
    public const string TextColor = "#000000";
    public const string BackgroundColor = "Transparent";
    public const string BorderThickness = "0,0,1,1";
    public const double FontSize = 12;
    public const double MinFontSize = 6;
    public const double MaxFontSize = 72;

    public static double NormalizeFontSize(double size) =>
        double.IsFinite(size) && size > 0 ? Math.Clamp(size, MinFontSize, MaxFontSize) : FontSize;
}

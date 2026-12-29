using Avalonia.Data.Converters;
using Avalonia.Layout;
using Avalonia.Media;

namespace MySheets.UI.Views;

public static class AlignmentIcons {
    public static Geometry Left { get; } = Geometry.Parse("M3,21h18v-2H3V21z M3,17h12v-2H3V17z M3,13h18v-2H3V13z M3,9h12V7H3V9z M3,3v2h18V3H3z");
    public static Geometry Center { get; } = Geometry.Parse("M7,21h10v-2H7V21z M3,17h18v-2H3V17z M7,13h10v-2H7V13z M3,9h18V7H3V9z M7,3v2h10V3H7z");
    public static Geometry Right { get; } = Geometry.Parse("M3,21h18v-2H3V21z M9,17h12v-2H9V17z M3,13h18v-2H3V13z M9,9h12V7H9V9z M3,3v2h18V3H3z");

    public static IValueConverter FromAlignment { get; } = new FuncValueConverter<HorizontalAlignment, Geometry>(alignment =>
        alignment switch {
            HorizontalAlignment.Center => Center,
            HorizontalAlignment.Right => Right,
            _ => Left
        });
}

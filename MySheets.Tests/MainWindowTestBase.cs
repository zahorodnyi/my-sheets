using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

namespace MySheets.Tests;

public abstract class MainWindowTestBase : IDisposable {
    protected MainWindowTestBase() {
        Window = new MainWindow { DataContext = ViewModel, Width = 1200, Height = 600 };
        Window.Show();
        Settle();
    }

    protected MainWindowViewModel ViewModel { get; } = new();
    protected MainWindow Window { get; }
    protected SheetViewModel Sheet => ViewModel.ActiveSheet!;
    protected SheetView View => Window.GetVisualDescendants().OfType<SheetView>().Single();

    public virtual void Dispose() {
        // Without a view model the window closes without asking about unsaved changes.
        Window.DataContext = null;
        Window.Close();
    }

    protected static void Settle() {
        Dispatcher.UIThread.RunJobs();
        // Hit testing uses the last rendered frame.
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
    }

    protected void Press(PhysicalKey key, RawInputModifiers modifiers = RawInputModifiers.None) {
        Window.KeyPressQwerty(key, modifiers);
        Window.KeyReleaseQwerty(key, modifiers);
        Settle();
    }

    protected void Type(string text) {
        Window.KeyTextInput(text);
        Settle();
    }

    protected void Click(Point point) => Click(Window, point);

    protected static void Click(Control control) {
        var window = TopLevel.GetTopLevel(control)!;
        Click(window, control.TranslatePoint(new Rect(control.Bounds.Size).Center, window)!.Value);
    }

    private static void Click(TopLevel window, Point point) {
        Settle();
        window.MouseDown(point, MouseButton.Left);
        Settle();
        window.MouseUp(point, MouseButton.Left);
        Settle();
    }
}

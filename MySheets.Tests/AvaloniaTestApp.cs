using Avalonia;
using Avalonia.Headless;
using MySheets.Tests;
using MySheets.UI;

[assembly: AvaloniaTestApplication(typeof(AvaloniaTestApp))]

namespace MySheets.Tests;

public static class AvaloniaTestApp {
    public static AppBuilder BuildAvaloniaApp() =>
        AppBuilder.Configure<App>().UseHeadless(new AvaloniaHeadlessPlatformOptions());
}

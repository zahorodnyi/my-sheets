using System.IO.Compression;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Themes.Fluent;
using Avalonia.Threading;
using Avalonia.VisualTree;
using ClosedXML.Excel;
using MySheets.UI.ViewModels;
using MySheets.UI.Views;

namespace MySheets.Tests;

public sealed class FileErrorPopupTests : IDisposable {
    private readonly string _directory = Directory.CreateTempSubdirectory("mysheets-").FullName;
    private readonly MainWindowViewModel _viewModel = new();
    private readonly MainWindow _window;

    public FileErrorPopupTests() {
        // The default headless application has no theme, and controls need one to get a template.
        if (Application.Current!.Styles.Count == 0) {
            Application.Current.Styles.Add(new FluentTheme());
        }
        _window = new MainWindow { DataContext = _viewModel, Width = 1000, Height = 600 };
        _window.Show();
        Settle();
    }

    private Grid Popup => _window.FindControl<Grid>("FileErrorPopup")!;
    private string Title => _window.FindControl<TextBlock>("FileErrorTitle")!.Text!;
    private string Message => _window.FindControl<TextBlock>("FileErrorMessage")!.Text!;
    private Button OkButton => _window.FindControl<Button>("FileErrorOkButton")!;
    private SheetView View => _window.GetVisualDescendants().OfType<SheetView>().Single();

    public void Dispose() {
        _window.DataContext = null;
        _window.Close();
        Directory.Delete(_directory, recursive: true);
    }

    [AvaloniaTheory]
    [InlineData("broken.json", "{ nope", "damaged")]
    [InlineData("empty.json", "", "damaged")]
    [InlineData("overflow.json", """[{"Row":99999999999,"Col":0}]""", "damaged")]
    [InlineData("broken.xlsx", "not a workbook", "damaged")]
    [InlineData("sparse.json", """[{"Row":1048575,"Col":16383,"Expression":"x"}]""", "too large")]
    [InlineData("missing.json", null, "can't be found")]
    public void FailedOpenExplainsTheProblemAndKeepsTheCurrentSheet(string name, string? content, string expected) {
        var original = _viewModel.ActiveSheet;
        Open(name, content);

        AssertErrorShown("open", expected);
        Assert.Same(original, _viewModel.ActiveSheet);
        Assert.Single(_viewModel.Sheets);
    }

    [AvaloniaFact]
    public void SuccessfulOpenShowsNoError() {
        Open("good.json", """[{"Row":0,"Col":0,"Expression":"x"}]""");
        Assert.False(Popup.IsVisible);
        Assert.Equal("good", _viewModel.ActiveSheet!.Name);
    }

    [AvaloniaFact]
    public void FailedSaveFromTheMenuShowsTheErrorAndCanBeRetried() {
        string folder = Path.Combine(_directory, "removed");
        string path = Path.Combine(folder, "book.json");
        _viewModel.ActiveSheet!.FilePath = path;

        ClickSave();
        AssertErrorShown("save", "can't be found");

        Press(PhysicalKey.Enter);
        AssertDismissed();
        Directory.CreateDirectory(folder);
        ClickSave();
        Assert.False(Popup.IsVisible);
        Assert.True(File.Exists(path));
    }

    [AvaloniaFact]
    public void SavingOverADamagedWorkbookShowsTheErrorAndLeavesItAlone() {
        string path = Path.Combine(_directory, "broken.xlsx");
        File.WriteAllText(path, "not a workbook");
        _viewModel.ActiveSheet!.FilePath = path;

        ClickSave();
        AssertErrorShown("save", "different name or location");
        Assert.Equal("not a workbook", File.ReadAllText(path));
    }

    [AvaloniaFact]
    public void CorruptWorkbookPartsShowFriendlyMessages() {
        string path = Path.Combine(_directory, "corrupt.xlsx");
        WriteCorruptWorkbook(path);
        Assert.Throws<InvalidDataException>(() => _viewModel.LoadData(path));

        Open("corrupt.xlsx", null);
        AssertErrorShown("open", "The file is damaged or isn't a supported spreadsheet.");
        Press(PhysicalKey.Enter);
        AssertDismissed();

        _viewModel.ActiveSheet!.FilePath = path;
        ClickSave();
        AssertErrorShown("save", "The spreadsheet couldn't be written. Try a different name or location.");
    }

    [AvaloniaTheory]
    [InlineData(PhysicalKey.Enter)]
    [InlineData(PhysicalKey.Escape)]
    [InlineData(PhysicalKey.Space)]
    public void KeyboardDismissReturnsFocusToTheSheet(PhysicalKey key) {
        Open("broken.json", "{");
        Press(PhysicalKey.Tab);
        Assert.True(OkButton.IsFocused);
        Press(key);
        AssertDismissed();
    }

    [AvaloniaFact]
    public void PopupBlocksTheWindowUntilOkIsClicked() {
        Open("broken.json", "{");
        var selected = _viewModel.ActiveSheet!.SelectedCell;
        Click(View.TranslatePoint(new Point(100, 60), _window)!.Value);
        Assert.Same(selected, _viewModel.ActiveSheet.SelectedCell);
        Assert.True(Popup.IsVisible);

        Click(OkButton.TranslatePoint(new Point(5, 5), _window)!.Value);
        AssertDismissed();
        Click(View.TranslatePoint(new Point(100, 60), _window)!.Value);
        Assert.NotSame(selected, _viewModel.ActiveSheet.SelectedCell);
    }

    [AvaloniaFact]
    public void DismissWorksWhenEverySheetIsClosed() {
        Assert.True(_viewModel.CloseSheetAsync(_viewModel.ActiveSheet!).IsCompletedSuccessfully);
        Settle();
        Open("broken.json", "{");
        Assert.True(OkButton.IsFocused);
        Press(PhysicalKey.Escape);
        Assert.False(Popup.IsVisible);
    }

    [AvaloniaFact]
    public void HiddenPopupLeavesEnterAndEscapeToTheEditor() {
        var sheet = _viewModel.ActiveSheet!;
        sheet.StartSelection(0, 0);
        View.Focus();
        _window.KeyTextInput("5");
        Settle();
        Press(PhysicalKey.Enter);
        Assert.Equal("5", sheet.Rows[0].Cells[0].Expression);
        Assert.Same(sheet.Rows[1].Cells[0], sheet.SelectedCell);
    }

    private void AssertErrorShown(string action, string expected) {
        Assert.True(Popup.IsEffectivelyVisible);
        Assert.Equal(_window.ClientSize, Popup.Bounds.Size);
        Assert.Contains(action, Title);
        Assert.Contains(expected, Message);
        Assert.True(OkButton.IsFocused);
    }

    private void AssertDismissed() {
        Assert.False(Popup.IsVisible);
        Assert.True(View.IsFocused);
    }

    private void Open(string name, string? content) {
        string path = Path.Combine(_directory, name);
        if (content != null) {
            File.WriteAllText(path, content);
        }
        _window.OpenFile(path);
        Settle();
    }

    private static void WriteCorruptWorkbook(string path) {
        using (var workbook = new XLWorkbook()) {
            workbook.AddWorksheet("Sheet1").Cell(1, 1).Value = 1;
            workbook.SaveAs(path);
        }
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        archive.GetEntry("xl/workbook.xml")!.Delete();
        using var writer = new StreamWriter(archive.CreateEntry("xl/workbook.xml").Open());
        writer.Write("<broken/>");
    }

    private void ClickSave() {
        var button = _window.GetVisualDescendants().OfType<Button>().Single(item => Equals(item.Content, "File"));
        button.Focus();
        button.Flyout!.ShowAt(button);
        Settle();
        ((MenuFlyout)button.Flyout).Items.OfType<MenuItem>().Single(item => Equals(item.Header, "Save")).Focus();
        Press(PhysicalKey.Enter);
        Assert.False(button.Flyout.IsOpen);
    }

    private void Click(Point point) {
        _window.MouseDown(point, MouseButton.Left);
        _window.MouseUp(point, MouseButton.Left);
        Settle();
    }

    private void Press(PhysicalKey key) {
        _window.KeyPressQwerty(key, RawInputModifiers.None);
        _window.KeyReleaseQwerty(key, RawInputModifiers.None);
        Settle();
    }

    private static void Settle() => Dispatcher.UIThread.RunJobs();
}

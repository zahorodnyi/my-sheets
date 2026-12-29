using System.IO.Compression;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.VisualTree;
using ClosedXML.Excel;

namespace MySheets.Tests;

public sealed class FileErrorPopupTests : MainWindowTestBase {
    private readonly TempDirectory _temp = new();

    private Grid Popup => Window.FindControl<Grid>("FileErrorPopup")!;
    private string Title => Window.FindControl<TextBlock>("FileErrorTitle")!.Text!;
    private string Message => Window.FindControl<TextBlock>("FileErrorMessage")!.Text!;
    private Button OkButton => Window.FindControl<Button>("FileErrorOkButton")!;

    public override void Dispose() {
        base.Dispose();
        _temp.Dispose();
    }

    [AvaloniaTheory]
    [InlineData("broken.json", "{ nope", "damaged")]
    [InlineData("empty.json", "", "damaged")]
    [InlineData("overflow.json", """[{"Row":99999999999,"Col":0}]""", "damaged")]
    [InlineData("broken.xlsx", "not a workbook", "damaged")]
    [InlineData("sparse.json", """[{"Row":1048575,"Col":16383,"Expression":"x"}]""", "too large")]
    [InlineData("missing.json", null, "can't be found")]
    public void FailedOpenExplainsTheProblemAndKeepsTheCurrentSheet(string name, string? content, string expected) {
        var original = ViewModel.ActiveSheet;
        Open(name, content);

        AssertErrorShown("open", expected);
        Assert.Same(original, ViewModel.ActiveSheet);
        Assert.Single(ViewModel.Sheets);
    }

    [AvaloniaFact]
    public void SuccessfulOpenShowsNoError() {
        Open("good.json", """[{"Row":0,"Col":0,"Expression":"x"}]""");
        Assert.False(Popup.IsVisible);
        Assert.Equal("good", Sheet.Name);
    }

    [AvaloniaFact]
    public void FailedSaveFromTheMenuShowsTheErrorAndCanBeRetried() {
        string folder = _temp.PathTo("removed");
        string path = Path.Combine(folder, "book.json");
        ViewModel.WorkbookFilePath = path;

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
        string path = _temp.PathTo("broken.xlsx");
        File.WriteAllText(path, "not a workbook");
        ViewModel.WorkbookFilePath = path;

        ClickSave();
        AssertErrorShown("save", "different name or location");
        Assert.Equal("not a workbook", File.ReadAllText(path));
    }

    [AvaloniaFact]
    public void CorruptWorkbookPartsShowFriendlyMessages() {
        string path = _temp.PathTo("corrupt.xlsx");
        WriteCorruptWorkbook(path);
        Assert.Throws<InvalidDataException>(() => ViewModel.LoadWorkbook(path));

        Open("corrupt.xlsx", null);
        AssertErrorShown("open", "The file is damaged or isn't a supported spreadsheet.");
        Press(PhysicalKey.Enter);
        AssertDismissed();

        ViewModel.WorkbookFilePath = path;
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
        var selected = Sheet.SelectedCell;
        Click(View.TranslatePoint(new Point(100, 60), Window)!.Value);
        Assert.Same(selected, Sheet.SelectedCell);
        Assert.True(Popup.IsVisible);

        Click(OkButton);
        AssertDismissed();
        Click(View.TranslatePoint(new Point(100, 60), Window)!.Value);
        Assert.NotSame(selected, Sheet.SelectedCell);
    }

    [AvaloniaFact]
    public void DismissWorksWhenEverySheetIsClosed() {
        Assert.True(ViewModel.CloseSheetAsync(Sheet).IsCompletedSuccessfully);
        Settle();
        Open("broken.json", "{");
        Assert.True(OkButton.IsFocused);
        Press(PhysicalKey.Escape);
        Assert.False(Popup.IsVisible);
    }

    [AvaloniaFact]
    public void HiddenPopupLeavesEnterAndEscapeToTheEditor() {
        Sheet.StartSelection(0, 0);
        View.Focus();
        Type("5");
        Press(PhysicalKey.Enter);
        Assert.Equal("5", Sheet.Rows[0].Cells[0].Expression);
        Assert.Same(Sheet.Rows[1].Cells[0], Sheet.SelectedCell);
    }

    private void AssertErrorShown(string action, string expected) {
        Assert.True(Popup.IsEffectivelyVisible);
        Assert.Equal(Window.ClientSize, Popup.Bounds.Size);
        Assert.Contains(action, Title);
        Assert.Contains(expected, Message);
        Assert.True(OkButton.IsFocused);
    }

    private void AssertDismissed() {
        Assert.False(Popup.IsVisible);
        Assert.True(View.IsFocused);
    }

    private void Open(string name, string? content) {
        string path = _temp.PathTo(name);
        if (content != null) {
            File.WriteAllText(path, content);
        }
        Window.OpenFile(path);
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
        var button = Window.GetVisualDescendants().OfType<Button>().Single(item => Equals(item.Content, "File"));
        button.Focus();
        button.Flyout!.ShowAt(button);
        Settle();
        ((MenuFlyout)button.Flyout).Items.OfType<MenuItem>().Single(item => Equals(item.Header, "Save")).Focus();
        Press(PhysicalKey.Enter);
        Assert.False(button.Flyout.IsOpen);
    }

}

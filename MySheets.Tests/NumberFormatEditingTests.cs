using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class NumberFormatEditingTests {
    private readonly MainWindowViewModel _window = new();
    private SheetViewModel Sheet => _window.ActiveSheet!;
    private CellViewModel A1 => Sheet.Rows[0].Cells[0];
    private CellViewModel B1 => Sheet.Rows[0].Cells[1];

    [Fact]
    public void FormattedNumbersAndFormulasKeepTheirFullPrecision() {
        A1.Expression = "0.15";
        A1.SetNumberFormat("0%");
        B1.Expression = "=10/3";
        B1.SetNumberFormat("0.00");
        Sheet.Worksheet.SetCell(1, 0, "=A1*2");
        Sheet.Worksheet.SetCell(1, 1, "=B1*3");

        Assert.Equal("15%", A1.Value);
        Assert.Equal("3.33", B1.Value);
        Assert.Equal("0.15", A1.Expression);
        Assert.Equal("=10/3", B1.Expression);
        Assert.Equal(0.15, Sheet.Worksheet.GetCell(0, 0).Value);
        Assert.Equal(10d / 3, Sheet.Worksheet.GetCell(0, 1).Value);
        Assert.Equal(0.3, Sheet.Worksheet.GetCell(1, 0).Value);
        Assert.Equal(10d, Sheet.Worksheet.GetCell(1, 1).Value);
    }

    [Fact]
    public void DecimalButtonsStartFromEachGeneralValueIncludingFormulaResults() {
        A1.Expression = "5";
        B1.Expression = "=3.14159";
        Sheet.StartSelection(0, 0);
        Sheet.UpdateSelection(0, 1);

        _window.IncreaseDecimalsCommand.Execute(null);
        Assert.Equal("5.0", A1.Value);
        Assert.Equal("3.141590", B1.Value);
        Sheet.Undo();
        _window.DecreaseDecimalsCommand.Execute(null);
        Assert.Equal("5", A1.Value);
        Assert.Equal("3.1416", B1.Value);
    }

    [Fact]
    public void EachCommandIsOneUndoStepForTheSelection() {
        A1.SetNumberFormat("0%");
        B1.SetNumberFormat("€#,##0.0");
        Sheet.StartSelection(0, 0);
        Sheet.UpdateSelection(0, 1);
        _window.IncreaseDecimalsCommand.Execute(null);
        Assert.Equal("0.0%", A1.NumberFormat);
        Assert.Equal("€#,##0.00", B1.NumberFormat);

        _window.ApplyNumberFormatCommand.Execute("#,##0");
        Assert.Equal("#,##0", A1.NumberFormat);
        Assert.Equal("#,##0", B1.NumberFormat);
        Sheet.Undo();
        Assert.Equal("0.0%", A1.NumberFormat);
        Assert.Equal("€#,##0.00", B1.NumberFormat);
        Sheet.Undo();
        Assert.Equal("0%", A1.NumberFormat);
        Assert.Equal("€#,##0.0", B1.NumberFormat);
        Sheet.Redo();
        Assert.Equal("0.0%", A1.NumberFormat);
        Assert.Equal("€#,##0.00", B1.NumberFormat);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ClipboardCarriesFormatAlongsideRawExpression(bool cut) {
        A1.Expression = "0.15";
        A1.SetNumberFormat("0%");
        Sheet.StartSelection(0, 0);
        var text = cut ? Sheet.CutSelection() : Sheet.CopySelection();
        Assert.Equal("0.15", text);
        Assert.Equal(cut ? "General" : "0%", A1.NumberFormat);
        Sheet.StartSelection(0, 1);
        Sheet.PasteData(text);
        Assert.Equal("15%", B1.Value);
        Sheet.Undo();
        Assert.Equal("General", B1.NumberFormat);
        if (cut) Sheet.Undo();
        Assert.Equal("15%", A1.Value);
    }

    [Fact]
    public void FillExtrapolatesRawNumbersAndRepeatsFormats() {
        A1.Expression = "0.151";
        B1.Expression = "0.252";
        A1.SetNumberFormat("0%");
        B1.SetNumberFormat("0.00");
        Sheet.StartSelection(0, 0);
        Sheet.UpdateSelection(0, 1);
        Sheet.FillRange(0, 3);
        var cells = Sheet.Rows[0].Cells;
        Assert.Equal("0.353", cells[2].Expression);
        Assert.Equal("35%", cells[2].Value);
        Assert.Equal("0.45", cells[3].Value);
        Sheet.Undo();
        Assert.Equal("General", cells[2].NumberFormat);
        Assert.Equal("General", cells[3].NumberFormat);
    }
}

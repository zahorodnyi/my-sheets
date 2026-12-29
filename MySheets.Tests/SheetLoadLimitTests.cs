using Avalonia.Headless.XUnit;
using MySheets.UI.ViewModels;

namespace MySheets.Tests;

public sealed class SheetLoadLimitTests : IDisposable {
    private readonly string _path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.json");
    private readonly MainWindowViewModel _viewModel = new();

    public void Dispose() => File.Delete(_path);

    [AvaloniaTheory]
    [InlineData(99_999, 25)]
    [InlineData(1_048_575, 16_383)]
    [InlineData(4_000, 0)]
    [InlineData(0, 2_000)]
    [InlineData(int.MaxValue, 0)]
    [InlineData(0, int.MaxValue)]
    [InlineData(int.MaxValue, int.MaxValue)]
    public void OversizedCellCoordinatesAreRejected(int row, int col) {
        WriteCell(row, col);
        AssertRejected();
    }

    [AvaloniaTheory]
    [InlineData(int.MaxValue, 0)]
    [InlineData(0, int.MaxValue)]
    [InlineData(999, 999)]
    public void OversizedRowAndColumnFormattingIsRejected(int row, int col) {
        File.WriteAllText(_path, $$"""{ "RowHeights": { "{{row}}": 30 }, "ColumnWidths": { "{{col}}": 90 } }""");
        AssertRejected();
    }

    [AvaloniaTheory]
    [InlineData(3_999, 24, 4_000, 25)]
    [InlineData(49, 1_999, 50, 2_000)]
    [InlineData(999, 25, 1_000, 26)]
    public void SheetsUpToTheLimitAreLoaded(int row, int col, int rows, int cols) {
        WriteCell(row, col);
        _viewModel.LoadWorkbook(_path);

        var sheet = _viewModel.ActiveSheet!;
        Assert.Equal(_path, _viewModel.WorkbookFilePath);
        Assert.Equal(rows, sheet.Rows.Count);
        Assert.Equal(cols, sheet.ColumnHeaders.Count);
        Assert.Equal("x", sheet.Rows[row].Cells[col].Expression);
    }

    [AvaloniaFact]
    public void NegativeCoordinatesAreIgnored() {
        File.WriteAllText(_path, $$"""
            {
                "Cells": [
                    {"Row":{{int.MinValue}},"Col":0,"Expression":"a"},
                    {"Row":0,"Col":-1,"Expression":"b"},
                    {"Row":0,"Col":0,"Expression":"x"}
                ],
                "RowHeights": {"{{int.MinValue}}":30},
                "ColumnWidths": {"-1":90}
            }
            """);
        _viewModel.LoadWorkbook(_path);

        var sheet = _viewModel.ActiveSheet!;
        Assert.Equal((50, 25), (sheet.Rows.Count, sheet.ColumnHeaders.Count));
        Assert.Equal("x", sheet.Rows[0].Cells[0].Expression);
        Assert.Single(sheet.Worksheet.Cells, cell => cell.Expression.Length > 0);
    }

    private void WriteCell(int row, int col) =>
        File.WriteAllText(_path, $$"""[{"Row":{{row}},"Col":{{col}},"Expression":"x"}]""");

    private void AssertRejected() {
        var original = _viewModel.ActiveSheet;
        var error = Assert.Throws<SheetTooLargeException>(() => _viewModel.LoadWorkbook(_path));
        Assert.Contains("too large", error.Message);
        Assert.Same(original, _viewModel.ActiveSheet);
        Assert.Single(_viewModel.Sheets);
    }
}

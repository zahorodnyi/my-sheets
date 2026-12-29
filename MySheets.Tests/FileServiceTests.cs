using System.Globalization;
using ClosedXML.Excel;
using MySheets.Core.Domain;
using MySheets.Core.IO;
using MySheets.UI.ViewModels;

namespace MySheets.Tests;

public sealed class FileServiceTests : IDisposable {
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public void OutsideBordersSurviveReloadAndResave() {
        var path = _temp.PathTo("book.xlsx");
        var window = new MainWindowViewModel();
        var sheet = window.ActiveSheet!;
        sheet.StartSelection(0, 0);
        sheet.UpdateSelection(1, 1);
        sheet.ApplyBorderSelection("Outside");
        window.SaveWorkbook(path);

        window.LoadWorkbook(path);
        Assert.Equal("0, 0, 1, 1", window.ActiveSheet!.Worksheet.GetCell(1, 1).BorderThickness);
        window.SaveWorkbook(path);
        using var saved = new XLWorkbook(path);
        var border = saved.Worksheet(1).Cell("B2").Style.Border;
        Assert.Equal(XLBorderStyleValues.Thin, border.RightBorder);
        Assert.Equal(XLBorderStyleValues.Thin, border.BottomBorder);
    }

    [Fact]
    public void SaveAsDiscardsDestinationFormattingCommentsAndMerges() {
        var path = _temp.PathTo("book.xlsx");
        var window = new MainWindowViewModel();
        var sheet = window.ActiveSheet!;
        sheet.Worksheet.SetCell(0, 0, "42");
        CreateWorkbook(path, workbook => {
            var destination = workbook.AddWorksheet(sheet.Name);
            destination.Cell("A1").Value = 0.1;
            destination.Cell("A1").Style.NumberFormat.Format = "0%";
            destination.Cell("A1").CreateComment().AddText("old note");
            destination.Range("D1:E1").Merge();
        });

        window.SaveWorkbook(path);
        using var saved = new XLWorkbook(path);
        var result = Assert.Single(saved.Worksheets);
        Assert.Equal(42, result.Cell("A1").Value.GetNumber());
        Assert.Equal(0, result.Cell("A1").Style.NumberFormat.NumberFormatId);
        Assert.False(result.Cell("A1").HasComment);
        Assert.Empty(result.MergedRanges);
    }

    [Fact]
    public void SaveAsDoesNotReadTheDestination() {
        var path = _temp.PathTo("book.xlsx");
        File.WriteAllText(path, "not a workbook");
        var window = new MainWindowViewModel();
        window.ActiveSheet!.Worksheet.SetCell(0, 0, "42");
        window.SaveWorkbook(path);
        Assert.Equal("42", At(Load(path), 0, 0).Expression);
    }

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void RoundTripPreservesContentStylesAndDimensions(string extension) {
        var path = _temp.PathTo("book" + extension);
        var original = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
            Cell[] cells = [
                new(0, 0) { Expression = "12.75" },
                new(1, 1) {
                    Expression = "=A1*2", FontSize = 16, IsBold = true, IsItalic = true,
                    TextColor = "#123456", BackgroundColor = "#ABCDEF",
                    TextAlignment = "Center", BorderThickness = "1.00,0,1.00,0"
                },
                new(3, 4) { TextColor = "#FF0000" },
                new(4, 5) { TextAlignment = "Right" },
                new(8, 8)
            ];
            new FileService().SaveWorkbook(path, [
                new("Data", cells, new() { [1] = 28 }, new() { [1] = 98 })
            ], updateExisting: false);
            if (extension == ".xlsx") {
                using var workbook = new XLWorkbook(path);
                Assert.Equal(XLDataType.Number, workbook.Worksheet(1).Cell("A1").DataType);
            }

            var sheet = Load(path);
            Assert.Equal(4, sheet.Cells.Count);
            Assert.Equal(28, sheet.RowHeights[1], 3);
            Assert.Equal(98, sheet.ColumnWidths[1], 1);
            CellDto At(int row, int col) => sheet.Cells.Single(c => c.Row == row && c.Col == col);
            Assert.Equal("12.75", At(0, 0).Expression);
            Assert.Equal(CellDefaults.BorderThickness, At(0, 0).BorderThickness);
            Assert.Equal(CellDefaults.BackgroundColor, At(0, 0).BackgroundColor);
            Assert.Equal("#FF0000", At(3, 4).TextColor);
            Assert.Equal("Right", At(4, 5).TextAlignment);
            var border = extension == ".xlsx" ? "1,0,1,0" : cells[1].BorderThickness;
            Assert.Equal(new CellDto(1, 1, "=A1*2", 16, true, true, "#123456", "#ABCDEF", border, "Center"), At(1, 1));
        }
        finally {
            CultureInfo.CurrentCulture = original;
        }
    }

    [Fact]
    public void SavingALoadedWorkbookPreservesCommentsAndMerges() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var sheet = workbook.AddWorksheet("Budget");
            sheet.Cell("A1").Value = "Rent";
            sheet.Cell("A1").CreateComment().AddText("note");
            sheet.Range("D1:E1").Merge();
        });

        var window = new MainWindowViewModel();
        window.LoadWorkbook(path);
        window.ActiveSheet!.Worksheet.SetCell(0, 1, "250");
        window.SaveWorkbook(path);

        using var saved = new XLWorkbook(path);
        var budget = saved.Worksheet("Budget");
        Assert.Equal(250, budget.Cell("B1").Value.GetNumber());
        Assert.True(budget.Cell("A1").HasComment);
        Assert.Equal("note", budget.Cell("A1").GetComment().Text);
        Assert.Equal("D1:E1", Assert.Single(budget.MergedRanges).RangeAddress.ToString());
    }

    [Fact]
    public void RemovedRowsAndColumnsStayRemovedAfterSavingInPlace() {
        var path = _temp.PathTo("book.xlsx");
        var window = new MainWindowViewModel();
        var total = window.ActiveSheet!;
        window.AddNewSheet();
        var data = window.ActiveSheet!;
        data.EnsureGridSize(60, 30);
        data.Rows[59].Cells[29].Expression = "12:30";
        total.Rows[0].Cells[0].Expression = $"={data.Name}!A60";
        window.SaveWorkbook(path);
        window.LoadWorkbook(path);

        data = window.Sheets[1];
        data.RemoveRow();
        data.RemoveColumn();
        window.SaveWorkbook(path);
        window.LoadWorkbook(path);

        data = window.Sheets[1];
        Assert.Equal((59, 29), (data.Rows.Count, data.ColumnHeaders.Count));
        Assert.EndsWith("!A60", window.Sheets[0].Rows[0].Cells[0].Expression);
    }

    [Fact]
    public void RemovingAColumnKeepsNamedRangesAndNearbyComments() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Column(30).Style.Fill.BackgroundColor = XLColor.Yellow;
            data.Row(5).Style.Font.Bold = true;
            data.Cell("AD5").Value = "";
            data.Cell("AD50").Value = 7;
            data.Cell("AD50").AddToNamed("Budget");
            data.Cell("AD1").CreateComment().AddText("removed");
            data.Cell("AB1").CreateComment().AddText("kept");
        });

        var window = new MainWindowViewModel();
        window.LoadWorkbook(path);
        while (window.ActiveSheet!.ColumnHeaders.Count > 29) window.ActiveSheet.RemoveColumn();
        window.SaveWorkbook(path);
        window.LoadWorkbook(path);

        Assert.Equal(29, window.ActiveSheet!.ColumnHeaders.Count);
        using var saved = new XLWorkbook(path);
        Assert.Equal("Data!$AD$50:$AD$50", saved.DefinedName("Budget")!.RefersTo);
        Assert.Equal("AB1", Assert.Single(saved.Worksheet("Data").CellsUsed(XLCellsUsedOptions.Comments)).Address.ToString());
    }

    [Fact]
    public void AFailedSaveLeavesTheFileUntouched() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Cell("A1").InsertTable(new[] { new { Column3 = 1, B = 2, C = 3 } });
        });
        var original = File.ReadAllBytes(path);

        var window = new MainWindowViewModel();
        window.LoadWorkbook(path);
        window.ActiveSheet!.Worksheet.SetCell(0, 1, "Column3");

        Assert.ThrowsAny<Exception>(() => window.SaveWorkbook(path));
        Assert.Equal(original, File.ReadAllBytes(path));
    }

    [Fact]
    public void NewWorkbookUsesSheet1() {
        var path = _temp.PathTo("book.xlsx");
        var worksheet = new Worksheet();
        worksheet.SetCell(0, 0, "x");
        Save(path, worksheet);
        using var saved = new XLWorkbook(path);
        Assert.Equal("Sheet1", Assert.Single(saved.Worksheets).Name);
    }

    [Fact]
    public void WorksheetStyleDoesNotLeakIntoSavedCells() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Style.NumberFormat.Format = "yyyy-mm-dd";
            data.Style.Font.Bold = true;
            data.Style.Font.FontName = "Arial";
            data.Cell("A1").Value = "old";
        });

        var worksheet = new Workbook().AddSheet("Data");
        worksheet.SetCell(0, 0, "5");
        worksheet.SetCell(1, 0, "6");
        Save(path, worksheet);

        var reloaded = Load(path);
        Assert.Equal(["5", "6"], reloaded.Cells.OrderBy(c => c.Row).Select(c => c.Expression));
        Assert.All(reloaded.Cells, cell => Assert.False(cell.IsBold));
        using var saved = new XLWorkbook(path);
        Assert.Equal("Arial", saved.Worksheet("Data").Cell("A1").Style.Font.FontName);
    }

    [Theory]
    [InlineData("00123")]
    [InlineData("=2+3")]
    [InlineData("=")]
    [InlineData("1e5")]
    [InlineData("TRUE")]
    [InlineData("2024-01-15")]
    [InlineData("10:30:00")]
    [InlineData("'quoted")]
    [InlineData("plain")]
    public void XlsxRoundTripKeepsText(string text) {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var cell = workbook.AddWorksheet("Data").Cell("A1");
            // ClosedXML consumes one leading apostrophe on assignment.
            cell.Value = text.StartsWith('\'') ? "'" + text : text;
        });

        for (int i = 0; i < 2; i++) {
            var worksheet = LoadWorksheet(path, out _);
            Assert.Equal(CellType.Text, worksheet.GetCell(0, 0).Type);
            Assert.Equal(text, worksheet.GetCell(0, 0).Value);
            Save(path, worksheet);

            using var saved = new XLWorkbook(path);
            var cell = saved.Worksheet("Data").Cell("A1");
            Assert.False(cell.HasFormula);
            Assert.Equal(XLDataType.Text, cell.DataType);
            Assert.Equal(text, cell.Value.GetText());
        }
    }

    [Fact]
    public void XlsxRoundTripPreservesTypedFormulasAndRecalculation() {
        var path = _temp.PathTo("book.xlsx");
        var worksheet = new Worksheet();
        string[] expressions = ["1", "=IF(A1>0,\"yes\",\"no\")", "=A1=1", "=IF(C1,A1+1,0)"];
        for (int col = 0; col < expressions.Length; col++) worksheet.SetCell(0, col, expressions[col]);
        Save(path, worksheet);

        var loaded = LoadWorksheet(path, out _);
        for (int col = 0; col < expressions.Length; col++) {
            Assert.Equal(expressions[col], loaded.GetCell(0, col).Expression);
        }
        Assert.Equal("yes", loaded.GetCell(0, 1).Value);
        Assert.Equal(true, loaded.GetCell(0, 2).Value);
        Assert.Equal(2.0, loaded.GetCell(0, 3).Value);

        loaded.SetCell(0, 0, "0");
        Assert.Equal("no", loaded.GetCell(0, 1).Value);
        Assert.Equal(false, loaded.GetCell(0, 2).Value);
        Assert.Equal(0.0, loaded.GetCell(0, 3).Value);
    }

    [Fact]
    public void XlsxRoundTripKeepsTypedValuesAndNumberFormats() {
        var path = _temp.PathTo("book.xlsx");
        var date = new DateTime(2024, 1, 15);
        var dateTime = new DateTime(2024, 1, 15, 10, 20, 30, 456);
        var time = new TimeSpan(0, 37, 20, 5, 7);
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Cell("A1").Value = true;
            data.Cell("A2").Value = false;
            data.Cell("A3").Value = date;
            data.Cell("A3").Style.NumberFormat.Format = "dd-mmm-yyyy";
            data.Cell("A4").Value = dateTime;
            data.Cell("A5").Value = time;
            data.Cell("A6").Value = 0.25;
            data.Cell("A6").Style.NumberFormat.Format = "0.0%";
            data.Cell("A7").FormulaA1 = "A6*2";
            data.Cell("A7").Style.NumberFormat.NumberFormatId = 10;
        });

        var original = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
            var worksheet = LoadWorksheet(path, out var sheet);
            Assert.Equal(
                ["TRUE", "FALSE", "2024-01-15", "2024-01-15 10:20:30.456", "37:20:05.007", "0.25", "=A6*2"],
                sheet.Cells.OrderBy(c => c.Row).Select(c => c.Expression));
            Save(path, worksheet);
        }
        finally {
            CultureInfo.CurrentCulture = original;
        }

        using var saved = new XLWorkbook(path);
        var result = saved.Worksheet("Data");
        Assert.True(result.Cell("A1").Value.GetBoolean());
        Assert.False(result.Cell("A2").Value.GetBoolean());
        Assert.Equal(date, result.Cell("A3").Value.GetDateTime());
        Assert.Equal("dd-mmm-yyyy", result.Cell("A3").Style.NumberFormat.Format);
        Assert.Equal(dateTime, result.Cell("A4").Value.GetDateTime());
        Assert.Equal(time, result.Cell("A5").Value.GetTimeSpan());
        Assert.Equal(0.25, result.Cell("A6").Value.GetNumber());
        Assert.Equal("0.0%", result.Cell("A6").Style.NumberFormat.Format);
        Assert.Equal("A6*2", result.Cell("A7").FormulaA1);
        Assert.Equal(10, result.Cell("A7").Style.NumberFormat.NumberFormatId);
    }

    [Fact]
    public void NumberReplacingDateDoesNotBecomeDate() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Column(1).Style.NumberFormat.Format = "yyyy-mm-dd";
            data.Cell("A1").Value = new DateTime(2024, 1, 15);
        });

        var worksheet = LoadWorksheet(path, out _);
        worksheet.SetCell(0, 0, "5");
        worksheet.SetCell(1, 0, "6");
        Save(path, worksheet);

        var reloaded = Load(path);
        Assert.Equal("5", At(reloaded, 0, 0).Expression);
        Assert.Equal("6", At(reloaded, 1, 0).Expression);
    }

    [Fact]
    public void ContentTypedIntoMergedRangeIsSaved() {
        var path = _temp.PathTo("book.xlsx");
        CreateWorkbook(path, workbook => {
            var data = workbook.AddWorksheet("Data");
            data.Cell("A1").Value = "title";
            data.Range("A1:B1").Merge();
        });

        var worksheet = LoadWorksheet(path, out _);
        worksheet.SetCell(0, 1, "hidden");
        Save(path, worksheet);

        var reloaded = Load(path);
        Assert.Equal("title", At(reloaded, 0, 0).Expression);
        Assert.Equal("hidden", At(reloaded, 0, 1).Expression);
    }

    [Fact]
    public void JsonKeepsExpressionsAndFormat() {
        var path = _temp.PathTo("book.json");
        string[] expressions = ["'00123", "'=2+3", "TRUE", "2024-01-15", "=1+1"];
        var cells = expressions.Select((e, i) => new Cell(i, 0) { Expression = e });
        new FileService().SaveWorkbook(path, [new("Data", cells, new(), new())], updateExisting: false);
        var sheet = Load(path);
        Assert.Equal("Data", sheet.SheetName);
        Assert.Equal(expressions, sheet.Cells.Select(c => c.Expression));
    }

    private static CellDto At(SheetDto sheet, int row, int col) => sheet.Cells.Single(c => c.Row == row && c.Col == col);

    private static void CreateWorkbook(string path, Action<XLWorkbook> build) {
        using var workbook = new XLWorkbook();
        build(workbook);
        workbook.SaveAs(path);
    }

    private static Worksheet LoadWorksheet(string path, out SheetDto sheet) {
        sheet = Load(path);
        var worksheet = new Workbook().AddSheet(sheet.SheetName);
        foreach (var cell in sheet.Cells) worksheet.SetCell(cell.Row, cell.Col, cell.Expression);
        return worksheet;
    }

    private static SheetDto Load(string path) => Assert.Single(new FileService().LoadWorkbook(path).Sheets);

    private static void Save(string path, Worksheet worksheet) =>
        new FileService().SaveWorkbook(path, [new(worksheet.Name, worksheet.Cells, new(), new())], updateExisting: true);
}

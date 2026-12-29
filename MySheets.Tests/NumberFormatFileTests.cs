using ClosedXML.Excel;
using MySheets.Core.Domain;
using MySheets.Core.IO;
using MySheets.UI.ViewModels;

namespace MySheets.Tests;

public class NumberFormatFileTests {
    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void RoundTripKeepsFormatsOnValuesFormulasDatesAndEmptyCells(string extension) {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        try {
            Cell[] cells = [
                new(0, 0) { Expression = "0.15", NumberFormat = "0%" },
                new(0, 1) { Expression = "=A1*2", NumberFormat = "₴#,##0.00" },
                new(0, 2) { Expression = "2026-12-25", NumberFormat = "dd/MM/yyyy" },
                new(0, 3) { NumberFormat = "#,##0.00" },
                new(0, 4) { Expression = "42", NumberFormat = "0.000;[Red]-0.000" },
                new(0, 5) { Expression = "12", NumberFormat = "[Red]0.0 \"days\"" },
                new(0, 6) { Expression = "2026-12-25 10:20:30", NumberFormat = "mm/dd/yyyy hh:mm:ss" }
            ];
            new FileService().SaveWorkbook(path, [new("Data", cells, new(), new())], updateExisting: false);
            var window = new MainWindowViewModel();
            window.LoadWorkbook(path);
            var sheet = window.ActiveSheet!;
            foreach (var cell in cells) {
                var loaded = sheet.Worksheet.GetCell(cell.Row, cell.Col);
                Assert.Equal(cell.Expression, loaded.Expression);
                Assert.Equal(cell.NumberFormat, loaded.NumberFormat);
            }
            Assert.False(sheet.HasUnsavedChanges);
            Assert.False(sheet.History.CanUndo);
        }
        finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("2026-12-25", "0%")]
    [InlineData("2026-12-25", "hh:mm:ss")]
    [InlineData("2026-12-25", "mm:ss")]
    [InlineData("2026-12-25", "[m]")]
    [InlineData("10:20:30", "0.00")]
    [InlineData("10:20:30", "dd/MM/yyyy")]
    [InlineData("5", "dd-mmm-yyyy")]
    [InlineData("5", "mm:ss")]
    [InlineData("5", "[h]:mm:ss")]
    [InlineData("5", "[h]")]
    public void IncompatibleExcelFormatsCannotChangeValues(string expression, string format) {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        try {
            var service = new FileService();
            var cell = new Cell(0, 0) { Expression = expression, NumberFormat = format };
            service.SaveWorkbook(path, [new("Data", [cell], new(), new())], updateExisting: false);
            var loaded = Assert.Single(Assert.Single(service.LoadWorkbook(path).Sheets).Cells);
            Assert.Equal(expression, loaded.Expression);
            Assert.Null(loaded.NumberFormat);
        }
        finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ReplacingAnImportedDateWithANumberRemovesTheExcelDateFormat() {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        try {
            using (var workbook = new XLWorkbook()) {
                var date = workbook.AddWorksheet("Data").Cell("A1");
                date.Value = new DateTime(2026, 12, 25);
                date.Style.NumberFormat.Format = "yyyy-mm-dd";
                workbook.SaveAs(path);
            }

            var window = new MainWindowViewModel();
            window.LoadWorkbook(path);
            var cell = window.ActiveSheet!.Rows[0].Cells[0];
            Assert.Equal("yyyy-mm-dd", cell.NumberFormat);
            cell.Expression = "5";
            window.SaveWorkbook(path);
            window.LoadWorkbook(path);
            var saved = window.ActiveSheet!.Worksheet.GetCell(0, 0);
            Assert.Equal(CellType.Number, saved.Type);
            Assert.Equal("5", saved.Expression);
            Assert.Equal(CellDefaults.NumberFormat, saved.NumberFormat);
        }
        finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void SavingInPlaceHonorsFormatChangesAndResets() {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
        try {
            using (var workbook = new XLWorkbook()) {
                var sheet = workbook.AddWorksheet("Data");
                sheet.Cell("A1").Value = 0.15;
                sheet.Cell("A1").Style.NumberFormat.NumberFormatId = 10;
                sheet.Cell("B1").Value = 42;
                sheet.Cell("B1").Style.NumberFormat.Format = "0.0";
                sheet.Cell("C1").Style.NumberFormat.Format = "0.0";
                workbook.SaveAs(path);
            }
            var window = new MainWindowViewModel();
            window.LoadWorkbook(path);
            var model = window.ActiveSheet!.Worksheet;
            Assert.Equal("0.00%", model.GetCell(0, 0).NumberFormat);
            model.GetCell(0, 0).NumberFormat = "0.0%";
            model.GetCell(0, 1).NumberFormat = CellDefaults.NumberFormat;
            model.GetCell(0, 2).NumberFormat = CellDefaults.NumberFormat;
            window.SaveWorkbook(path);

            using var saved = new XLWorkbook(path);
            var data = saved.Worksheet("Data");
            Assert.Equal("0.0%", data.Cell("A1").Style.NumberFormat.Format);
            Assert.Equal(0, data.Cell("B1").Style.NumberFormat.NumberFormatId);
            Assert.Equal(0, data.Cell("C1").Style.NumberFormat.NumberFormatId);
        }
        finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void LegacyJsonUsesGeneralAndOmitsItOnSave() {
        var path = Path.GetTempFileName();
        try {
            File.WriteAllText(path, """[{"Row":0,"Col":0,"Expression":"3.5"}]""");
            var window = new MainWindowViewModel();
            window.LoadWorkbook(path);
            Assert.Equal("General", window.ActiveSheet!.Worksheet.GetCell(0, 0).NumberFormat);
            window.SaveWorkbook(path);
            Assert.DoesNotContain("NumberFormat", File.ReadAllText(path));
        }
        finally {
            File.Delete(path);
        }
    }
}

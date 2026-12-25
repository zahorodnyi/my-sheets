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
                new(0, 4) { Expression = "42", NumberFormat = "0.000;[Red]-0.000" }
            ];
            new FileService().Save(path, cells, new(), new());
            var window = new MainWindowViewModel();
            window.LoadData(path);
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
            window.LoadData(path);
            var model = window.ActiveSheet!.Worksheet;
            Assert.Equal("0.00%", model.GetCell(0, 0).NumberFormat);
            model.GetCell(0, 0).NumberFormat = "0.0%";
            model.GetCell(0, 1).NumberFormat = CellDefaults.NumberFormat;
            model.GetCell(0, 2).NumberFormat = CellDefaults.NumberFormat;
            window.SaveData(path);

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
            window.LoadData(path);
            Assert.Equal("General", window.ActiveSheet!.Worksheet.GetCell(0, 0).NumberFormat);
            window.SaveData(path);
            Assert.DoesNotContain("NumberFormat", File.ReadAllText(path));
        }
        finally {
            File.Delete(path);
        }
    }
}

using System.Globalization;
using ClosedXML.Excel;
using MySheets.Core.Domain;
using MySheets.Core.IO;

namespace MySheets.Tests;

public class FileServiceTests {
    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void RoundTripPreservesContentStylesAndDimensions(string extension) {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        var original = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
            var service = new FileService();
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
            service.Save(path, cells, new() { [1] = 28 }, new() { [1] = 98 });
            if (extension == ".xlsx") {
                using var workbook = new XLWorkbook(path);
                Assert.Equal(XLDataType.Number, workbook.Worksheet(1).Cell("A1").DataType);
            }

            var sheet = service.Load(path);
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
            File.Delete(path);
        }
    }
}

using MySheets.Core.Domain;
using MySheets.Core.IO;

namespace MySheets.Tests;

public sealed class WorkbookFileTests : IDisposable {
    private readonly string _directory = Directory.CreateTempSubdirectory().FullName;
    private readonly FileService _files = new();

    public void Dispose() => Directory.Delete(_directory, true);

    [Theory]
    [InlineData("""{"Sheets":null}""")]
    [InlineData("""{"Sheets":[{},null]}""")]
    [InlineData("""{"Sheets":[]}""")]
    [InlineData("""{"Sheets":[{"Cells":null}]}""")]
    [InlineData("""{"Sheets":[{"Cells":[null]}]}""")]
    [InlineData("""{"Sheets":[{"RowHeights":null}]}""")]
    [InlineData("""{"Sheets":[{"ColumnWidths":null}]}""")]
    [InlineData("""{"Cells":null}""")]
    [InlineData("""{"Cells":[null]}""")]
    [InlineData("""{"RowHeights":null}""")]
    [InlineData("""{"ColumnWidths":null}""")]
    [InlineData("""[{"name":"Alice"},{"name":"Bob"}]""")]
    [InlineData("""{"Cells":[{"id":1}]}""")]
    [InlineData("[null]")]
    [InlineData("null")]
    [InlineData("{}")]
    [InlineData("""{"unrelated":1}""")]
    public void InvalidWorkbookJsonIsRejected(string json) {
        var path = Path.Combine(_directory, "bad.json");
        File.WriteAllText(path, json);
        Assert.Throws<InvalidDataException>(() => _files.LoadWorkbook(path));
    }

    [Fact]
    public void XlsxQuotesManuallyEnteredSheetNamesWithoutChangingTextOrQuotedReferences() {
        var path = Path.Combine(_directory, "book.xlsx");
        var formula = new Cell(0, 0) { Expression = "=Q1!A1&'Q1'!B2&\"Q1!C3\"" };
        _files.SaveWorkbook(path, [
            new("Total", [formula], new(), new()),
            new("Q1", [], new(), new())
        ], updateExisting: false);
        Assert.Equal("='Q1'!A1&'Q1'!B2&\"Q1!C3\"", Assert.Single(_files.LoadWorkbook(path).Sheets[0].Cells).Expression);
    }

    [Theory]
    [InlineData(".json")]
    [InlineData(".xlsx")]
    public void RoundTripIncludesNamesOrderFormulasStylesAndDimensions(string extension) {
        var path = Path.Combine(_directory, "book" + extension);
        var cell = new Cell(1, 2) { Expression = "42", IsBold = true };
        var formula = new Cell(0, 0) { Expression = "='My Budget'!C2" };
        _files.SaveWorkbook(path, [
            new("Old", [], new(), new()),
            new("My Budget", [], new(), new()),
            new("Total", [], new(), new())
        ], updateExisting: false);
        _files.SaveWorkbook(path, [
            new("Total", [formula], new(), new()),
            new("My Budget", [cell], new() { [1] = 32 }, new() { [2] = 98 }),
            new("Empty", [], new(), new())
        ], updateExisting: true);

        var sheets = _files.LoadWorkbook(path).Sheets;
        Assert.Equal(["Total", "My Budget", "Empty"], sheets.Select(s => s.SheetName));
        Assert.Equal(formula.Expression, Assert.Single(sheets[0].Cells).Expression);
        var data = Assert.Single(sheets[1].Cells);
        Assert.Equal((1, 2, "42", true), (data.Row, data.Col, data.Expression, data.IsBold));
        Assert.Equal(32, sheets[1].RowHeights[1], 1);
        Assert.Equal(98, sheets[1].ColumnWidths[2], 1);
        Assert.Empty(sheets[2].Cells);
    }

    [Theory]
    [InlineData("[]")]
    [InlineData("""{"Cells":[]}""")]
    [InlineData("""{"RowHeights":{}}""")]
    [InlineData("""{"ColumnWidths":{}}""")]
    [InlineData("""{"SheetName":"Budget"}""")]
    public void EmptyLegacySheetsDefaultOmittedCollections(string content) {
        var path = Path.Combine(_directory, "empty.json");
        File.WriteAllText(path, content);
        var sheet = Assert.Single(_files.LoadWorkbook(path).Sheets);
        Assert.Empty(sheet.Cells);
        Assert.Empty(sheet.ColumnWidths);
        Assert.Empty(sheet.RowHeights);
    }

    [Theory]
    [InlineData("""[{"Row":0,"Col":0,"Expression":"x"}]""")]
    [InlineData("""{"Cells":[{"Row":0,"Col":0,"Expression":"x"}]}""")]
    public void LegacyJsonLoadsAsOneSheet(string content) {
        var path = Path.Combine(_directory, "legacy.json");
        File.WriteAllText(path, content);
        var sheet = Assert.Single(_files.LoadWorkbook(path).Sheets);
        Assert.Equal("x", Assert.Single(sheet.Cells).Expression);
    }
}

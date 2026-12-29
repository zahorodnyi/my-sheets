using MySheets.Core.Domain;

namespace MySheets.Tests;

public class WorkbookTests {
    [Fact]
    public void RemovingSheetDetachesItsReferencesToOtherSheets() {
        var book = new Workbook();
        var source = book.AddSheet();
        var removed = book.AddSheet();
        removed.SetCell(0, 0, "=Sheet1!A1");
        Assert.Single(source.DependencyGraph.GetDependents(0, 0));

        book.RemoveSheet(removed);
        Assert.Empty(source.DependencyGraph.GetDependents(0, 0));
        source.SetCell(0, 0, "7");
        Assert.Equal("#ERROR!", removed.GetCell(0, 0).Value);
    }

    [Fact]
    public void NamesAreUniqueAndLookupsIgnoreCase() {
        var book = new Workbook();
        var first = book.AddSheet();
        var second = book.AddSheet("sheet2");
        var third = book.AddSheet();

        Assert.Equal(["Sheet1", "sheet2", "Sheet3"], book.Sheets.Select(sheet => sheet.Name));
        Assert.Same(second, book.GetSheet("SHEET2"));
        Assert.Same(book, first.Workbook);
        Assert.Throws<ArgumentException>(() => book.AddSheet("SHEET2"));
        Assert.Throws<ArgumentException>(() => book.RenameSheet(third, "Sheet1"));
        Assert.Throws<ArgumentException>(() => book.RenameSheet(new Worksheet(), "Other"));
        book.RenameSheet(second, "SHEET2");
        book.RemoveSheet(first);
        Assert.Null(first.Workbook);
        Assert.Null(book.GetSheet("Sheet1"));
        Assert.Equal([second, third], book.Sheets);
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("'Sheet")]
    [InlineData("Sheet'")]
    [InlineData("'")]
    [InlineData("12345678901234567890123456789012")]
    [InlineData("a[b")]
    [InlineData("a]b")]
    [InlineData("a:b")]
    [InlineData("a*b")]
    [InlineData("a?b")]
    [InlineData("a/b")]
    [InlineData(@"a\b")]
    public void InvalidNamesAreRejectedWithoutChangingTheWorkbook(string name) {
        var book = new Workbook();
        var sheet = book.AddSheet();
        Assert.Throws<ArgumentException>(() => book.AddSheet(name));
        Assert.Throws<ArgumentException>(() => book.RenameSheet(sheet, name));
        Assert.Equal("Sheet1", Assert.Single(book.Sheets).Name);
    }

    [Fact]
    public void SharedDependentRecalculatesOnceAcrossSheets() {
        var book = new Workbook();
        var first = book.AddSheet();
        var second = book.AddSheet();
        var third = book.AddSheet();
        first.SetCell(0, 0, "=Sheet2!A1+1");
        third.SetCell(0, 0, "=Sheet1!A1+sheet2!$A$1");
        var results = new List<object?>();
        third.CellStateChanged += (row, col) => results.Add(third.GetCell(row, col).Value);

        second.SetCell(0, 0, "3");
        Assert.Equal(7d, Assert.Single(results));
        second.Clear();
        Assert.Equal(1d, third.GetCell(0, 0).Value);
    }

    [Fact]
    public void ConditionalRangesTrackBothSheetsIncludingResizedSumRange() {
        var book = new Workbook();
        var first = book.AddSheet();
        var criteria = book.AddSheet();
        var values = book.AddSheet();
        first.SetCell(0, 0, """=SUMIF(Sheet2!A1:A5, ">0", Sheet3!B1:B5)""");
        first.SetCell(1, 0, """=SUMIF(Sheet2!A1:A5, ">0", Sheet3!B1:B2)""");
        values.SetCell(4, 1, "9");
        Assert.All(first.Cells, cell => Assert.Equal(0d, cell.Value));
        criteria.SetCell(4, 0, "1");
        Assert.All(first.Cells, cell => Assert.Equal(9d, cell.Value));
        values.RemoveRow(4);
        Assert.All(first.Cells, cell => Assert.Equal(0d, cell.Value));
    }

    [Fact]
    public void CycleRecoversWhenAnotherSheetBreaksIt() {
        var book = new Workbook();
        var a = book.AddSheet();
        var b = book.AddSheet();
        a.SetCell(0, 0, "=Sheet2!A1");
        b.SetCell(0, 0, "=Sheet1!A1");
        Assert.Equal("#CYCLE!", a.GetCell(0, 0).Value);
        Assert.Equal("#CYCLE!", b.GetCell(0, 0).Value);
        a.SetCell(0, 0, "4");
        Assert.Equal(4d, b.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData("DATA", "DATA")]
    [InlineData("Q1", "'Q1'")]
    [InlineData("FY26", "'FY26'")]
    [InlineData("TRUE", "'TRUE'")]
    [InlineData("false", "'false'")]
    [InlineData("R1C1", "'R1C1'")]
    [InlineData("rC5", "'rC5'")]
    [InlineData("xfd1048576", "'xfd1048576'")]
    [InlineData("XFE1", "XFE1")]
    [InlineData("A1048577", "A1048577")]
    [InlineData("Sheet2", "Sheet2")]
    public void RenameQuotesExcelAddressesAndReservedNames(string name, string prefix) {
        var book = new Workbook();
        var first = book.AddSheet();
        var source = book.AddSheet("Data");
        first.SetCell(0, 0, "=Data!A1");
        book.RenameSheet(source, name);
        source.SetCell(0, 0, "7");
        Assert.Equal($"={prefix}!A1", first.GetCell(0, 0).Expression);
        Assert.Equal(7d, first.GetCell(0, 0).Value);
    }

    [Fact]
    public void RenameAllowsChangeHandlersToMaterializeOtherCells() {
        var book = new Workbook();
        var first = book.AddSheet();
        var source = book.AddSheet();
        first.SetCell(0, 0, "=Sheet2!A1");
        first.SetCell(0, 1, "=Sheet2!B1");
        first.CellStateChanged += (row, col) => first.GetCell(row + 1, col);
        book.RenameSheet(source, "Data");
        Assert.Equal("=Data!B1", first.GetCell(0, 1).Expression);
    }

    [Fact]
    public void RenameRewritesOnlySheetPrefixesIncludingEscapedQuotes() {
        var book = new Workbook();
        var first = book.AddSheet();
        var source = book.AddSheet();
        first.SetCell(0, 0, "=SUM(sheet2!A1:A5)+Sheet2!$A$1&\"Sheet2!A1\"");
        source.SetCell(0, 0, "2");
        book.RenameSheet(source, "My Sheet");
        var cell = first.GetCell(0, 0);
        Assert.Equal("=SUM('My Sheet'!A1:A5)+'My Sheet'!$A$1&\"Sheet2!A1\"", cell.Expression);
        book.RenameSheet(source, "Q1 '26");
        Assert.Contains("'Q1 ''26'!", cell.Expression);
        source.SetCell(4, 0, "5");
        Assert.Equal("9Sheet2!A1", cell.Value);
        book.RenameSheet(source, "Budget");
        Assert.Equal("=SUM(Budget!A1:A5)+Budget!$A$1&\"Sheet2!A1\"", cell.Expression);
    }

    [Theory]
    [InlineData("=COUNT(Missing!A1)")]
    [InlineData("=COUNTA(Missing!A1:A2)")]
    [InlineData("=COUNTIF(Missing!A1:A2,1)")]
    [InlineData("=SUMIF(B1:B2,1,Missing!A1:A2)")]
    public void AggregatesReportMissingSourcesEvenWhenIgnoringCellErrors(string formula) {
        var book = new Workbook();
        var sheet = book.AddSheet();
        sheet.SetCell(0, 0, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
        book.AddSheet("Missing");
        Assert.Equal(0d, sheet.GetCell(0, 0).Value);
    }

    [Fact]
    public void MissingReferencesRecoverOnAddOrRenameAndDisconnectOnRemoval() {
        var book = new Workbook();
        var first = book.AddSheet();
        first.SetCell(0, 0, "=Missing!A1");
        first.SetCell(0, 1, "=A1+1");
        Assert.All(first.Cells, cell => Assert.Equal("#ERROR!", cell.Value));
        var source = book.AddSheet("Missing");
        source.SetCell(0, 0, "4");
        Assert.Equal(5d, first.GetCell(0, 1).Value);
        book.RemoveSheet(source);
        source.SetCell(0, 0, "10");
        Assert.All(first.Cells, cell => Assert.Equal("#ERROR!", cell.Value));
        var replacement = book.AddSheet();
        replacement.SetCell(0, 0, "7");
        book.RenameSheet(replacement, "missing");
        Assert.Equal(8d, first.GetCell(0, 1).Value);
    }
}

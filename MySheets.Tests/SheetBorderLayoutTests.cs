using Avalonia;
using MySheets.UI.ViewModels.SheetEditor;
using MySheets.UI.Views;

namespace MySheets.Tests;

public class SheetBorderLayoutTests {
    private static void SelectRange(SheetViewModel sheet, int startRow, int startCol, int endRow, int endCol) {
        sheet.StartSelection(startRow, startCol);
        sheet.UpdateSelection(endRow, endCol);
    }

    [Theory]
    [InlineData("All")]
    [InlineData("Outside")]
    public void NestedBordersInsideGridProduceIdenticalSinglePixelGeometry(string innerMode) {
        var baseline = new SheetViewModel("Baseline");
        SelectRange(baseline, 1, 1, 3, 3);
        baseline.ApplyBorderSelection("All");
        var baselineRects = SheetBorderLayout.ComputeBorderRects(baseline);

        var nested = new SheetViewModel("Nested");
        SelectRange(nested, 1, 1, 3, 3);
        nested.ApplyBorderSelection("All");
        SelectRange(nested, 2, 2, 2, 2);
        nested.ApplyBorderSelection(innerMode);
        var nestedRects = SheetBorderLayout.ComputeBorderRects(nested);

        Assert.Equal(baselineRects, nestedRects);
        Assert.Equal(8, nestedRects.Count); // 4 horizontal + 4 vertical lines for a 3x3 grid
    }

    [Fact]
    public void NestedSubGridInsideLargerGridNeverDoublesAnyBorder() {
        var baseline = new SheetViewModel("Baseline");
        SelectRange(baseline, 1, 1, 4, 4);
        baseline.ApplyBorderSelection("All");
        var baselineRects = SheetBorderLayout.ComputeBorderRects(baseline);

        var sheet = new SheetViewModel("NestedSubGrid");
        SelectRange(sheet, 1, 1, 4, 4);
        sheet.ApplyBorderSelection("All");
        SelectRange(sheet, 2, 2, 3, 3);
        sheet.ApplyBorderSelection("All");
        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        Assert.Equal(baselineRects, rects);
        Assert.All(rects, r => Assert.True(r.Width == 1 || r.Height == 1));
    }

    [Fact]
    public void AdjacentBorderedRangesCollapseSharedEdgeToSingleLine() {
        var sheet = new SheetViewModel("Adjacent");
        SelectRange(sheet, 1, 1, 2, 2);
        sheet.ApplyBorderSelection("Outside");
        SelectRange(sheet, 1, 3, 2, 4);
        sheet.ApplyBorderSelection("Outside");

        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        // Shared vertical boundary between col 2 and col 3 is at x = 3 * 120 - 1 = 359
        var sharedVertical = Assert.Single(rects, r => r.Width == 1 && r.X == 359);
        Assert.Equal(new Rect(359, 25, 1, 50), sharedVertical);
    }

    [Fact]
    public void CopyPasteAdjacentBorderedCellsNeverDoublesSharedEdge() {
        var sheet = new SheetViewModel("CopyPaste");
        SelectRange(sheet, 1, 1, 2, 2);
        sheet.ApplyBorderSelection("All");

        string copied = sheet.CopySelection();
        sheet.StartSelection(1, 3);
        sheet.PasteData(copied);

        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        var sharedVertical = Assert.Single(rects, r => r.Width == 1 && r.X == 359);
        Assert.Equal(new Rect(359, 25, 1, 50), sharedVertical);
    }

    [Fact]
    public void ExcelStylePerCellAllBordersMatchesSingleGridGeometry() {
        var mySheetsGrid = new SheetViewModel("MySheets");
        SelectRange(mySheetsGrid, 1, 1, 3, 3);
        mySheetsGrid.ApplyBorderSelection("All");

        var excelGrid = new SheetViewModel("Excel");
        for (int r = 1; r <= 3; r++) {
            for (int c = 1; c <= 3; c++) {
                excelGrid.Rows[r].Cells[c].SetBorder("1,1,1,1");
            }
        }

        Assert.Equal(
            SheetBorderLayout.ComputeBorderRects(mySheetsGrid),
            SheetBorderLayout.ComputeBorderRects(excelGrid));
    }

    [Fact]
    public void InteriorSingleCellClosesTopLeftCornerWithoutOverhang() {
        var sheet = new SheetViewModel("Single");
        SelectRange(sheet, 2, 2, 2, 2);
        sheet.ApplyBorderSelection("All");

        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        Assert.Equal(
            [
                new Rect(239, 49, 121, 1), // top edge extended 1px left to close top-left corner
                new Rect(240, 74, 120, 1), // bottom edge
                new Rect(239, 50, 1, 25),  // left edge
                new Rect(359, 50, 1, 25)   // right edge
            ],
            rects);
    }

    [Fact]
    public void TopLeftOriginAndBoundaryCellsRenderInsideNonNegativeBounds() {
        var sheet = new SheetViewModel("Origin");
        SelectRange(sheet, 0, 0, 0, 0);
        sheet.ApplyBorderSelection("All");

        Assert.Equal(
            [
                new Rect(0, 0, 120, 1),
                new Rect(0, 24, 120, 1),
                new Rect(0, 0, 1, 25),
                new Rect(119, 0, 1, 25)
            ],
            SheetBorderLayout.ComputeBorderRects(sheet));

        var edgeSheet = new SheetViewModel("Edges");
        edgeSheet.Rows[0].Cells[1].SetBorder("1,1,1,1");
        edgeSheet.Rows[1].Cells[0].SetBorder("1,1,1,1");
        int lastRow = edgeSheet.Rows.Count - 1;
        int lastCol = edgeSheet.ColumnHeaders.Count - 1;
        edgeSheet.Rows[lastRow].Cells[lastCol].SetBorder("1,1,1,1");

        var edgeRects = SheetBorderLayout.ComputeBorderRects(edgeSheet);
        Assert.All(edgeRects, r => {
            Assert.True(r.X >= 0);
            Assert.True(r.Y >= 0);
            Assert.True(r.Width > 0 && r.Height > 0);
        });
    }

    [Fact]
    public void ClearBordersAndUndoRedoNotifyAndUpdateGeometry() {
        var sheet = new SheetViewModel("UndoRedo");
        int notifications = 0;
        sheet.BordersChanged += () => notifications++;

        SelectRange(sheet, 1, 1, 2, 2);
        sheet.ApplyBorderSelection("All");
        Assert.NotEmpty(SheetBorderLayout.ComputeBorderRects(sheet));
        Assert.True(notifications > 0);

        notifications = 0;
        sheet.ApplyBorderSelection("None");
        Assert.Empty(SheetBorderLayout.ComputeBorderRects(sheet));
        Assert.True(notifications > 0);

        notifications = 0;
        sheet.Undo();
        Assert.NotEmpty(SheetBorderLayout.ComputeBorderRects(sheet));
        Assert.True(notifications > 0);

        notifications = 0;
        sheet.Redo();
        Assert.Empty(SheetBorderLayout.ComputeBorderRects(sheet));
        Assert.True(notifications > 0);
    }

    [Fact]
    public void ResizedColumnsAndRowsShiftBorderPositions() {
        var sheet = new SheetViewModel("Resize");
        sheet.ColumnHeaders[0].Width = 80;
        sheet.ColumnHeaders[1].Width = 150;
        sheet.Rows[0].Height = 30;
        sheet.Rows[1].Height = 40;

        SelectRange(sheet, 1, 1, 1, 1);
        sheet.ApplyBorderSelection("All");

        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        Assert.Equal(
            [
                new Rect(79, 29, 151, 1),
                new Rect(80, 69, 150, 1),
                new Rect(79, 30, 1, 40),
                new Rect(229, 30, 1, 40)
            ],
            rects);
    }

    [Fact]
    public void FractionalLayoutScaleRoundsConsistentlyAndGuardsInvalidScale() {
        var sheet = new SheetViewModel("Scale");
        sheet.Rows[0].Height = 26.6;
        SelectRange(sheet, 1, 1, 1, 1);
        sheet.ApplyBorderSelection("All");

        var scaledRects = SheetBorderLayout.ComputeBorderRects(sheet, 1.25);
        Assert.Equal(4, scaledRects.Count);
        Assert.All(scaledRects, r => {
            Assert.True(double.IsFinite(r.X) && double.IsFinite(r.Y));
            Assert.True(r.Width > 0 && r.Height > 0);
        });

        var infiniteScaleRects = SheetBorderLayout.ComputeBorderRects(sheet, double.PositiveInfinity);
        Assert.Equal(SheetBorderLayout.ComputeBorderRects(sheet), infiniteScaleRects);
    }

    [Fact]
    public void InvalidOrNullBorderThicknessClearsCachedBorder() {
        var sheet = new SheetViewModel("InvalidBorder");
        var cell = sheet.Rows[1].Cells[1];
        cell.SetBorder("1,1,1,1");
        Assert.Equal(new Thickness(1), cell.BorderThickness);

        cell.SetBorder("not-a-border");
        Assert.Equal(default, cell.BorderThickness);

        cell.SetBorder("1,1,1,1");
        Assert.Equal(new Thickness(1), cell.BorderThickness);

        cell.SetBorder(null!);
        Assert.Equal(default, cell.BorderThickness);
        Assert.Empty(SheetBorderLayout.ComputeBorderRects(sheet));
    }

    [Fact]
    public void MixedBorderThicknessesCloseCornerWithoutGap() {
        var sheet = new SheetViewModel("Mixed");
        sheet.Rows[2].Cells[1].SetBorder("0,1,0,0");
        sheet.Rows[2].Cells[2].SetBorder("2,2,0,0");

        var rects = SheetBorderLayout.ComputeBorderRects(sheet);

        // Cell (2,2)'s 2px top edge extends 2px left over its 2px left edge to close the junction
        Assert.Contains(new Rect(238, 48, 122, 2), rects);
        Assert.Contains(new Rect(238, 50, 2, 25), rects);
    }
}

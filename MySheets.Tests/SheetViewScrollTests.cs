using Avalonia;
using MySheets.UI.Views;

namespace MySheets.Tests;

public class SheetViewScrollTests {
    private static readonly Size Viewport = new(400, 200);
    private static readonly Size Extent = new(2000, 1250);

    [Theory]
    [InlineData(100, 50, 100, 50)]
    [InlineData(400, 225, 100, 50)]
    [InlineData(450, 240, 150, 65)]
    [InlineData(60, 25, 60, 25)]
    [InlineData(450, 100, 150, 50)]
    [InlineData(200, 25, 100, 25)]
    [InlineData(0, 0, 0, 0)]
    [InlineData(1900, 1225, 1600, 1050)]
    public void ScrollsOnlyAsFarAsTheCellNeeds(double x, double y, double expectedX, double expectedY) {
        var offset = SheetView.GetOffsetToReveal(new Rect(x, y, 100, 25), new Vector(100, 50), Viewport, Extent);
        Assert.Equal(new Vector(expectedX, expectedY), offset);
    }

    [Fact]
    public void CellLargerThanTheViewportAlignsToItsStart() {
        var offset = SheetView.GetOffsetToReveal(new Rect(500, 300, 600, 250), new Vector(0, 0), Viewport, Extent);
        Assert.Equal(new Vector(500, 300), offset);
    }

    [Fact]
    public void OffsetStaysInsideTheScrollableRange() {
        var cell = new Rect(1900, 1225, 100, 25);
        Assert.Equal(new Vector(1500, 1000),
            SheetView.GetOffsetToReveal(cell, new Vector(0, 0), Viewport, new Size(1900, 1200)));
        Assert.Equal(new Vector(0, 0),
            SheetView.GetOffsetToReveal(cell, new Vector(0, 0), Viewport, new Size(300, 100)));
    }
}

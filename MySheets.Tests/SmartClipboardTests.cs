using Avalonia.Layout;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class SmartClipboardTests {
    private readonly SheetViewModel _sheet = new("Sheet");

    [Fact]
    public void ClipboardOperationsWithoutASelectionLeaveA1Alone() {
        _sheet.Worksheet.SetCell(0, 0, "original");
        Assert.Null(_sheet.SelectedCell);
        Assert.Empty(_sheet.CopySelection());
        Assert.Empty(_sheet.CutSelection());
        _sheet.PasteData("replacement");
        Assert.Equal("original", _sheet.Rows[0].Cells[0].Expression);
        Assert.False(_sheet.History.CanUndo);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OverlappingPasteUsesTheOriginalCellsAndStyles(bool cut) {
        var cells = _sheet.Rows[0].Cells;
        cells[0].Expression = "first";
        cells[1].Expression = "=D1";
        cells[1].IsBold = true;
        cells[2].Expression = "old";
        _sheet.StartSelection(0, 0);
        _sheet.UpdateSelection(0, 1);
        string text = cut ? _sheet.CutSelection() : _sheet.CopySelection();
        _sheet.StartSelection(0, 1);
        _sheet.PasteData(text);

        Assert.Equal(cut ? "" : "first", cells[0].Expression);
        Assert.Equal("first", cells[1].Expression);
        Assert.False(cells[1].IsBold);
        Assert.Equal(cut ? "=D1" : "=E1", cells[2].Expression);
        Assert.True(cells[2].IsBold);

        _sheet.Undo();
        Assert.Equal(cut ? "" : "=D1", cells[1].Expression);
        Assert.Equal("old", cells[2].Expression);
        Assert.False(cells[2].IsBold);
        if (cut) _sheet.Undo();
        Assert.Equal("first", cells[0].Expression);
        Assert.Equal("=D1", cells[1].Expression);
        Assert.True(cells[1].IsBold);
    }

    [Fact]
    public void CopyShiftsFromTopLeftOfReversedSelectionAndPastesAcrossSheets() {
        var cell = _sheet.Rows[0].Cells[1];
        cell.Expression = "=A1+$A1+A$1+$A$1";
        cell.SetBackgroundColor("#ABCDEF");
        cell.SetTextColor("#FF0000");
        cell.CellAlignment = HorizontalAlignment.Right;
        cell.SetBorder("1, 1, 1, 1");
        cell.FontSize = 30;
        cell.IsItalic = cell.IsBold = true;
        _sheet.Rows[1].Cells[2].Expression = "=SUM(A1:B2)";
        _sheet.StartSelection(1, 2);
        _sheet.UpdateSelection(0, 1);
        string text = _sheet.CopySelection();
        cell.Expression = "changed";

        var target = new SheetViewModel("Other");
        target.StartSelection(2, 3);
        target.PasteData(text.ReplaceLineEndings("\n"));
        var pasted = target.Rows[2].Cells[3];
        Assert.Equal("D3:E4", target.CurrentAddress);
        Assert.Equal("=C3+$A3+C$1+$A$1", pasted.Expression);
        Assert.Equal("=SUM(C3:D4)", target.Rows[3].Cells[4].Expression);
        Assert.Equal(cell.BackgroundColor, pasted.BackgroundColor);
        Assert.Equal(cell.TextColor, pasted.TextColor);
        Assert.Equal(cell.RawBorderThickness, pasted.RawBorderThickness);
        Assert.Equal(cell.CellAlignment, pasted.CellAlignment);
        Assert.True(pasted.IsBold && pasted.IsItalic);
        Assert.Equal(42, target.Rows[2].Height);
        target.Undo();
        Assert.False(target.History.CanUndo);
        Assert.Empty(pasted.Expression);
        Assert.Empty(target.Rows[3].Cells[4].Expression);
        Assert.False(pasted.IsBold);
        Assert.Equal(25, target.Rows[2].Height);
        target.Redo();
        Assert.Equal(42, target.Rows[2].Height);
        Assert.Equal("=SUM(C3:D4)", target.Rows[3].Cells[4].Expression);
    }

    [Fact]
    public void CutAndMoveAreSeparateUndoStepsAndOnlyTheFirstPasteKeepsReferences() {
        _sheet.StartSelection(0, 1);
        var cell = _sheet.SelectedCell!;
        cell.Expression = "=A1";
        cell.IsBold = true;
        _sheet.SetFontSizeForSelection(30);
        _sheet.UpdateSelection(0, 2);
        _sheet.Rows[0].Cells[2].Expression = "text";
        string text = _sheet.CutSelection();
        Assert.Equal("=A1\ttext", text);
        Assert.Empty(cell.Expression);
        Assert.False(cell.IsBold);
        Assert.Equal(25, _sheet.Rows[0].Height);

        _sheet.StartSelection(1, 2);
        _sheet.PasteData(text);
        var moved = _sheet.SelectedCell!;
        Assert.Equal("=A1", moved.Expression);
        Assert.True(moved.IsBold);
        _sheet.Undo();
        Assert.Empty(moved.Expression);
        Assert.Empty(cell.Expression);
        _sheet.Undo();
        Assert.Equal("=A1", cell.Expression);
        Assert.True(cell.IsBold);
        Assert.Equal("text", _sheet.Rows[0].Cells[2].Expression);
        Assert.Equal(42, _sheet.Rows[0].Height);
        _sheet.Redo();
        Assert.Empty(cell.Expression);
        _sheet.Redo();
        Assert.Equal("=A1", moved.Expression);
        Assert.Equal(42, _sheet.Rows[1].Height);
        _sheet.StartSelection(2, 2);
        _sheet.PasteData(text);
        Assert.Equal("=B3", _sheet.SelectedCell!.Expression);
    }

    [Fact]
    public void ExternalTsvIsLiteralAndClippedToGrid() {
        _sheet.StartSelection(48, 23);
        _sheet.PasteData("  12\t=A1\tignored\r\nx\ty\nignored");
        Assert.Equal("X49:Y50", _sheet.CurrentAddress);
        Assert.Equal("12", _sheet.SelectedCell!.Expression);
        Assert.Equal("=A1", _sheet.Rows[48].Cells[24].Expression);
        Assert.Equal("y", _sheet.Rows[49].Cells[24].Expression);
        _sheet.Undo();
        Assert.False(_sheet.History.CanUndo);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PasteStartsAtTheTopLeftCellOfAReversedSelection(bool external) {
        _sheet.Rows[9].Cells[8].Expression = "x";
        _sheet.Rows[9].Cells[9].Expression = "y";
        _sheet.StartSelection(9, 8);
        _sheet.UpdateSelection(9, 9);
        string text = external ? "x\ty\r\n" : _sheet.CopySelection();
        _sheet.StartSelection(2, 2);
        _sheet.UpdateSelection(0, 0);
        _sheet.PasteData(text);
        Assert.Equal("x", _sheet.Rows[0].Cells[0].Expression);
        Assert.Equal("y", _sheet.Rows[0].Cells[1].Expression);
        Assert.Empty(_sheet.Rows[2].Cells[2].Expression);
        Assert.Equal("A1:B1", _sheet.CurrentAddress);
        Assert.Same(_sheet.Rows[0].Cells[0], _sheet.SelectedCell);
    }

    [Fact]
    public void EmptyStyledCellCanBeCopied() {
        _sheet.StartSelection(0, 0);
        _sheet.SelectedCell!.IsItalic = true;
        string text = _sheet.CopySelection();
        _sheet.StartSelection(1, 1);
        _sheet.PasteData(text);
        Assert.True(_sheet.SelectedCell!.IsItalic);
    }
}

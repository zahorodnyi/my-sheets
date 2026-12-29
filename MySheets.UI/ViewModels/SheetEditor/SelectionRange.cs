using System;
using MySheets.Core.Common;

namespace MySheets.UI.ViewModels.SheetEditor;

internal readonly record struct SelectionRange(int StartRow, int EndRow, int StartCol, int EndCol) {
    public Range Rows => StartRow..(EndRow + 1);
    public Range Cols => StartCol..(EndCol + 1);

    public string Address {
        get {
            string start = CellReferenceUtility.GetColumnName(StartCol) + (StartRow + 1);
            string end = CellReferenceUtility.GetColumnName(EndCol) + (EndRow + 1);
            return start == end ? start : $"{start}:{end}";
        }
    }

    public static SelectionRange Between(int row, int col, int endRow, int endCol) =>
        new(Math.Min(row, endRow), Math.Max(row, endRow), Math.Min(col, endCol), Math.Max(col, endCol));

    // The view projects diagonal drags onto one axis before requesting a preview or fill.
    public SelectionRange? FillTarget(int row, int col) {
        if (col >= StartCol && col <= EndCol) {
            if (row < StartRow) return new(row, StartRow - 1, StartCol, EndCol);
            if (row > EndRow) return new(EndRow + 1, row, StartCol, EndCol);
        }
        if (row >= StartRow && row <= EndRow) {
            if (col < StartCol) return new(StartRow, EndRow, col, StartCol - 1);
            if (col > EndCol) return new(StartRow, EndRow, EndCol + 1, col);
        }
        return null;
    }
}

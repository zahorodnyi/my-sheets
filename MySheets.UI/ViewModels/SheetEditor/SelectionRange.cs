using System;

namespace MySheets.UI.ViewModels.SheetEditor;

internal readonly record struct SelectionRange(int StartRow, int EndRow, int StartCol, int EndCol)
{
    public static SelectionRange Between(int row, int col, int endRow, int endCol) =>
        new(Math.Min(row, endRow), Math.Max(row, endRow), Math.Min(col, endCol), Math.Max(col, endCol));
}

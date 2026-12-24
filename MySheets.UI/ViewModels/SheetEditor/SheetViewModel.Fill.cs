using System;
using System.Globalization;
using MySheets.Core.Common;

namespace MySheets.UI.ViewModels.SheetEditor;

public partial class SheetViewModel
{
    /// <summary>Extend the current selection to a cell directly above, below, left or right of it.</summary>
    public void FillRange(int row, int col)
    {
        var source = Selection;
        if (SelectedCell == null || !IsInGrid(row, col) || source.FillTarget(row, col) is not { } target)
        {
            return;
        }

        bool vertical = target.StartCol == source.StartCol;
        int first = vertical ? source.StartRow : source.StartCol;
        int last = vertical ? source.EndRow : source.EndCol;
        int length = last - first + 1;
        int firstSlice = vertical ? source.StartCol : source.StartRow;
        int lastSlice = vertical ? source.EndCol : source.EndRow;

        CellViewModel SourceCell(int slice, int index) =>
            vertical ? Rows[index].Cells[slice] : Rows[slice].Cells[index];

        // Each column (or row for horizontal fills) has its own pattern.
        var series = new LinearSeries?[lastSlice - firstSlice + 1];
        for (int slice = firstSlice; slice <= lastSlice; slice++)
        {
            series[slice - firstSlice] = LinearSeries.TryCreate(length, i => SourceCell(slice, first + i));
        }

        History.StartGroup();
        try
        {
            ApplyCells(target, cell =>
            {
                int slice = vertical ? cell.Col : cell.Row;
                int offset = (vertical ? cell.Row : cell.Col) - first;
                // Normalize negative remainders so the previous cell wraps to the end of the pattern.
                int index = first + (offset % length + length) % length;
                var original = SourceCell(slice, index);
                string expression = series[slice - firstSlice]?.ValueAt(offset)
                    ?? CellReferenceUtility.ShiftFormulaReferences(original.Expression,
                        cell.Row - original.Row, cell.Col - original.Col);
                CellSnapshot.From(original).Apply(cell, expression);
            });
        }
        finally
        {
            History.EndGroup();
        }

        StartSelection(Math.Min(source.StartRow, target.StartRow), Math.Min(source.StartCol, target.StartCol));
        UpdateSelection(Math.Max(source.EndRow, target.EndRow), Math.Max(source.EndCol, target.EndCol));
    }

    private readonly record struct LinearSeries(double First, double Step)
    {
        public static LinearSeries? TryCreate(int length, Func<int, CellViewModel> cellAt)
        {
            if (length < 2) return null;
            double first = 0;
            double last = 0;
            for (int i = 0; i < length; i++)
            {
                var cell = cellAt(i);
                if (cell.Expression.StartsWith('=') || cell.Value is not double number || !double.IsFinite(number))
                {
                    return null;
                }
                if (i == 0) first = number;
                last = number;
            }
            return new LinearSeries(first, (last - first) / (length - 1));
        }

        public string? ValueAt(int offset)
        {
            double value = First + offset * Step;
            // Suppress cancellation noise when extending a decimal sequence through zero.
            if (Math.Abs(value) < Math.Abs(First) * 1e-15) value = 0;
            return double.IsFinite(value) ? value.ToString("G15", CultureInfo.InvariantCulture) : null;
        }
    }
}

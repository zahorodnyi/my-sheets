using System;
using System.Text;
using Avalonia.Layout;
using MySheets.Core.Common;

namespace MySheets.UI.ViewModels.SheetEditor;

internal sealed class InternalClipboardData
{
    public string TsvContent { get; set; } = string.Empty;
    public required CellSnapshot[,] Cells { get; init; }
    public int SourceRow { get; init; }
    public int SourceCol { get; init; }
    public bool IsCut { get; set; }
}

internal sealed record CellSnapshot
{
    public string Expression { get; init; } = string.Empty;
    public string NumberFormat { get; init; } = SheetStyleDefaults.NumberFormat;
    public string BackgroundColor { get; init; } = SheetStyleDefaults.BackgroundColor;
    public string TextColor { get; init; } = SheetStyleDefaults.TextColor;
    public bool IsBold { get; init; }
    public bool IsItalic { get; init; }
    public double FontSize { get; init; } = SheetStyleDefaults.FontSize;
    public string BorderThickness { get; init; } = SheetStyleDefaults.BorderThickness;
    public HorizontalAlignment Alignment { get; init; } = HorizontalAlignment.Left;

    public static CellSnapshot From(CellViewModel cell) => new()
    {
        Expression = cell.Expression,
        NumberFormat = cell.NumberFormat,
        BackgroundColor = cell.BackgroundColor,
        TextColor = cell.TextColor,
        IsBold = cell.IsBold,
        IsItalic = cell.IsItalic,
        FontSize = cell.FontSize,
        BorderThickness = cell.RawBorderThickness,
        Alignment = cell.CellAlignment
    };

    public void Apply(CellViewModel cell, string expression)
    {
        cell.Expression = expression;
        cell.SetNumberFormat(NumberFormat);
        cell.SetBackgroundColor(BackgroundColor);
        cell.SetTextColor(TextColor);
        cell.IsBold = IsBold;
        cell.IsItalic = IsItalic;
        cell.FontSize = FontSize;
        cell.SetBorder(BorderThickness);
        cell.CellAlignment = Alignment;
    }
}

internal static class SheetClipboard
{
    // All sheets on the same UI thread share one clipboard.
    [ThreadStatic]
    private static InternalClipboardData? _internalClipboard;

    public static string Copy(SheetViewModel sheet, SelectionRange range, bool cut = false)
    {
        var (r1, r2, c1, c2) = range;
        var sb = new StringBuilder();
        var cells = new CellSnapshot[r2 - r1 + 1, c2 - c1 + 1];
        for (int r = r1; r <= r2; r++)
        {
            if (r > r1) sb.Append("\r\n");
            for (int c = c1; c <= c2; c++)
            {
                var cell = sheet.Rows[r].Cells[c];
                cells[r - r1, c - c1] = CellSnapshot.From(cell);
                if (c > c1) sb.Append('\t');
                sb.Append(cell.Expression.Replace("\t", " ").ReplaceLineEndings(" "));
            }
        }
        _internalClipboard = new InternalClipboardData
        {
            SourceRow = r1,
            SourceCol = c1,
            IsCut = cut,
            Cells = cells,
            TsvContent = sb.ToString()
        };
        return _internalClipboard.TsvContent;
    }

    public static void Paste(SheetViewModel sheet, string text, int startRow, int startCol)
    {
        if (_internalClipboard is { } data && data.TsvContent.ReplaceLineEndings() == text.ReplaceLineEndings())
        {
            int endRow = Math.Min(sheet.Rows.Count, startRow + data.Cells.GetLength(0)) - 1;
            int endCol = Math.Min(sheet.ColumnHeaders.Count, startCol + data.Cells.GetLength(1)) - 1;
            int rowDelta = startRow - data.SourceRow;
            int colDelta = startCol - data.SourceCol;
            sheet.ApplyCells(new SelectionRange(startRow, endRow, startCol, endCol), cell =>
            {
                var item = data.Cells[cell.Row - startRow, cell.Col - startCol];
                item.Apply(cell, data.IsCut ? item.Expression :
                    CellReferenceUtility.ShiftFormulaReferences(item.Expression, rowDelta, colDelta));
            });
            data.IsCut = false;
            sheet.UpdateSelection(endRow, endCol);
        }
        else
        {
            PasteText(sheet, text, startRow, startCol);
        }
    }

    private static void PasteText(SheetViewModel sheet, string text, int startRow, int startCol)
    {
        var lines = text.ReplaceLineEndings("\n").TrimEnd('\n');
        if (lines.Length == 0)
        {
            return;
        }

        int endRow = startRow;
        int endCol = startCol;
        foreach (string line in lines.Split('\n'))
        {
            int col = startCol;
            foreach (string value in line.Split('\t'))
            {
                sheet.Rows[endRow].Cells[col].Expression = value.Trim();
                endCol = Math.Max(endCol, col);
                if (++col == sheet.ColumnHeaders.Count)
                {
                    break;
                }
            }
            if (++endRow == sheet.Rows.Count)
            {
                break;
            }
        }
        sheet.UpdateSelection(endRow - 1, endCol);
    }
}

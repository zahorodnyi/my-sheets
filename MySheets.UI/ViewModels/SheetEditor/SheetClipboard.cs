using System;
using System.Linq;
using Avalonia.Layout;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

internal sealed record InternalClipboardData(string Tsv, CellSnapshot[][] Cells, SelectionRange Source, bool IsCut);

internal sealed record CellSnapshot {
    public string Expression { get; init; } = string.Empty;
    public string NumberFormat { get; init; } = CellDefaults.NumberFormat;
    public string BackgroundColor { get; init; } = CellDefaults.BackgroundColor;
    public string TextColor { get; init; } = CellDefaults.TextColor;
    public bool IsBold { get; init; }
    public bool IsItalic { get; init; }
    public double FontSize { get; init; } = CellDefaults.FontSize;
    public string BorderThickness { get; init; } = CellDefaults.BorderThickness;
    public HorizontalAlignment Alignment { get; init; } = HorizontalAlignment.Left;

    public static CellSnapshot From(CellViewModel cell) => new() {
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

    public void Apply(CellViewModel cell, string expression) {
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

internal static class SheetClipboard {
    // All sheets on the same UI thread share one clipboard.
    [ThreadStatic]
    private static InternalClipboardData? _internalClipboard;

    public static string Copy(SheetViewModel sheet, SelectionRange range, bool cut = false) {
        var cells = sheet.Rows.Take(range.Rows)
            .Select(row => row.Cells.Take(range.Cols).Select(CellSnapshot.From).ToArray()).ToArray();
        string tsv = string.Join("\r\n", cells.Select(row => string.Join('\t',
            row.Select(cell => cell.Expression.Replace('\t', ' ').ReplaceLineEndings(" ")))));
        _internalClipboard = new InternalClipboardData(tsv, cells, range, cut);
        return tsv;
    }

    public static void Paste(SheetViewModel sheet, string text, int startRow, int startCol) {
        if (_internalClipboard is not { } data || data.Tsv.ReplaceLineEndings() != text.ReplaceLineEndings()) {
            PasteText(sheet, text, startRow, startCol);
            return;
        }

        int rowDelta = startRow - data.Source.StartRow;
        int colDelta = startCol - data.Source.StartCol;
        var target = new SelectionRange(startRow, Math.Min(data.Source.EndRow + rowDelta, sheet.Rows.Count - 1),
            startCol, Math.Min(data.Source.EndCol + colDelta, sheet.ColumnHeaders.Count - 1));
        sheet.ApplyAndFitRows(target, cell => {
            var item = data.Cells[cell.Row - startRow][cell.Col - startCol];
            item.Apply(cell, data.IsCut ? item.Expression :
                CellReferenceUtility.ShiftFormulaReferences(item.Expression, rowDelta, colDelta));
        });
        // Only the first paste moves the cut cells. Later ones copy them.
        _internalClipboard = data with { IsCut = false };
        sheet.Select(target);
    }

    private static void PasteText(SheetViewModel sheet, string text, int startRow, int startCol) {
        text = text.ReplaceLineEndings("\n").TrimEnd('\n');
        if (text.Length == 0) return;

        var lines = text.Split('\n').Take(sheet.Rows.Count - startRow)
            .Select(line => line.Split('\t').Take(sheet.ColumnHeaders.Count - startCol).ToArray()).ToArray();
        sheet.History.Group(() => {
            for (int r = 0; r < lines.Length; r++) {
                for (int c = 0; c < lines[r].Length; c++) {
                    sheet.Rows[startRow + r].Cells[startCol + c].Expression = lines[r][c].Trim();
                }
            }
        });
        sheet.Select(new SelectionRange(startRow, startRow + lines.Length - 1,
            startCol, startCol + lines.Max(line => line.Length) - 1));
    }
}

using System;
using System.Collections.Generic;
using System.Text;
using Avalonia.Layout;

namespace MySheets.UI.ViewModels.SheetEditor;

internal sealed class InternalClipboardData
{
    public string TsvContent { get; set; } = string.Empty;
    public List<CellClipboardModel> Cells { get; set; } = new();
    public int RowCount { get; set; }
    public int ColCount { get; set; }
}

internal sealed class CellClipboardModel
{
    public int RelRow { get; set; }
    public int RelCol { get; set; }
    public string Expression { get; set; } = string.Empty;
    public string BackgroundColor { get; set; } = SheetStyleDefaults.BackgroundColor;
    public string TextColor { get; set; } = SheetStyleDefaults.TextColor;
    public bool IsBold { get; set; }
    public bool IsItalic { get; set; }
    public double FontSize { get; set; }
    public string BorderThickness { get; set; } = SheetStyleDefaults.BorderThickness;
    public string TextAlignment { get; set; } = "Left";
}

internal static class SheetClipboard
{
    private static InternalClipboardData? _internalClipboard;

    public static string Copy(SheetViewModel sheet, SelectionRange range)
    {
        var (r1, r2, c1, c2) = range;
        var sb = new StringBuilder();
        var clipboardData = new InternalClipboardData
        {
            RowCount = r2 - r1 + 1,
            ColCount = c2 - c1 + 1
        };

        for (int r = r1; r <= r2; r++)
        {
            var row = sheet.Rows[r];

            for (int c = c1; c <= c2; c++)
            {
                var cellVm = row.Cells[c];

                string val = cellVm.Expression;
                val = val.Replace("\t", " ").ReplaceLineEndings(" ");
                sb.Append(val);
                if (c < c2)
                {
                    sb.Append("\t");
                }

                clipboardData.Cells.Add(new CellClipboardModel
                {
                    RelRow = r - r1,
                    RelCol = c - c1,
                    Expression = cellVm.Expression,
                    BackgroundColor = cellVm.BackgroundColor,
                    TextColor = cellVm.TextColor,
                    IsBold = cellVm.IsBold,
                    IsItalic = cellVm.IsItalic,
                    FontSize = cellVm.FontSize,
                    BorderThickness = cellVm.RawBorderThickness,
                    TextAlignment = cellVm.RawTextAlignment
                });
            }
            if (r < r2)
            {
                sb.Append("\r\n");
            }
        }

        string tsv = sb.ToString();
        clipboardData.TsvContent = tsv;

        _internalClipboard = clipboardData;

        return tsv;
    }

    public static void Paste(SheetViewModel sheet, string text, int startRow, int startCol)
    {
        if (_internalClipboard is { } data && data.TsvContent == text)
        {
            foreach (var item in data.Cells)
            {
                int targetRow = startRow + item.RelRow;
                int targetCol = startCol + item.RelCol;

                if (targetRow < sheet.Rows.Count && targetCol < sheet.ColumnHeaders.Count)
                {
                    var cell = sheet.Rows[targetRow].Cells[targetCol];
                    cell.Expression = item.Expression;
                    cell.SetBackgroundColor(item.BackgroundColor);
                    cell.SetTextColor(item.TextColor);
                    cell.IsBold = item.IsBold;
                    cell.IsItalic = item.IsItalic;
                    cell.FontSize = item.FontSize;
                    cell.SetBorder(item.BorderThickness);
                    if (Enum.TryParse<HorizontalAlignment>(item.TextAlignment, out var align))
                    {
                        cell.CellAlignment = align;
                    }
                }
            }

            sheet.UpdateSelection(
                Math.Min(sheet.Rows.Count - 1, startRow + data.RowCount - 1),
                Math.Min(sheet.ColumnHeaders.Count - 1, startCol + data.ColCount - 1)
            );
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

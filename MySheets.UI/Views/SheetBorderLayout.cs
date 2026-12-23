using System;
using System.Collections.Generic;
using Avalonia;
using Avalonia.Layout;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public static class SheetBorderLayout
{
    public static List<Rect> ComputeBorderRects(SheetViewModel sheet, double layoutScale = 0)
    {
        var rects = new List<Rect>();
        int rowCount = sheet.Rows.Count;
        int colCount = sheet.ColumnHeaders.Count;
        if (rowCount == 0 || colCount == 0)
        {
            return rects;
        }

        double[] colX = new double[colCount + 1];
        for (int c = 0; c < colCount; c++)
        {
            colX[c + 1] = colX[c] + RoundSizeUp(sheet.ColumnHeaders[c].Width, layoutScale);
        }

        double[] rowY = new double[rowCount + 1];
        for (int r = 0; r < rowCount; r++)
        {
            rowY[r + 1] = rowY[r] + RoundSizeUp(sheet.Rows[r].Height, layoutScale);
        }

        for (int r = 0; r <= rowCount; r++)
        {
            int c = 0;
            while (c < colCount)
            {
                double t = GetHorizontalThickness(sheet, rowCount, r, c, layoutScale);
                if (t <= 0)
                {
                    c++;
                    continue;
                }

                int startCol = c;
                while (c + 1 < colCount && GetHorizontalThickness(sheet, rowCount, r, c + 1, layoutScale) == t)
                {
                    c++;
                }

                double x1 = colX[startCol];
                if (r > 0 && startCol > 0 && GetHorizontalThickness(sheet, rowCount, r, startCol - 1, layoutScale) < t)
                {
                    double tv = GetVerticalThickness(sheet, rowCount, colCount, r, startCol, layoutScale);
                    if (tv > GetVerticalThickness(sheet, rowCount, colCount, r - 1, startCol, layoutScale))
                    {
                        x1 = Math.Max(0, x1 - tv);
                    }
                }

                double x2 = colX[c + 1];
                double y = r == 0 ? 0 : Math.Max(0, rowY[r] - t);
                if (x2 > x1)
                {
                    rects.Add(new Rect(x1, y, x2 - x1, t));
                }

                c++;
            }
        }

        for (int c = 0; c <= colCount; c++)
        {
            int r = 0;
            while (r < rowCount)
            {
                double t = GetVerticalThickness(sheet, rowCount, colCount, r, c, layoutScale);
                if (t <= 0)
                {
                    r++;
                    continue;
                }

                int startRow = r;
                while (r + 1 < rowCount && GetVerticalThickness(sheet, rowCount, colCount, r + 1, c, layoutScale) == t)
                {
                    r++;
                }

                double y1 = rowY[startRow];
                double y2 = rowY[r + 1];
                double x = c == 0 ? 0 : Math.Max(0, colX[c] - t);
                if (y2 > y1)
                {
                    rects.Add(new Rect(x, y1, t, y2 - y1));
                }

                r++;
            }
        }

        return rects;
    }

    private static double GetHorizontalThickness(
        SheetViewModel sheet,
        int rowCount,
        int rowEdge,
        int col,
        double layoutScale)
    {
        if (rowEdge < 0 || rowEdge > rowCount || col < 0)
        {
            return 0;
        }

        double above = rowEdge > 0 && col < sheet.Rows[rowEdge - 1].Cells.Count
            ? sheet.Rows[rowEdge - 1].Cells[col].BorderThickness.Bottom
            : 0;
        double below = rowEdge < rowCount && col < sheet.Rows[rowEdge].Cells.Count
            ? sheet.Rows[rowEdge].Cells[col].BorderThickness.Top
            : 0;
        double raw = Math.Max(above, below);
        return raw > 0 ? RoundThickness(raw, layoutScale) : 0;
    }

    private static double GetVerticalThickness(
        SheetViewModel sheet,
        int rowCount,
        int colCount,
        int row,
        int colEdge,
        double layoutScale)
    {
        if (row < 0 || row >= rowCount || colEdge < 0 || colEdge > colCount)
        {
            return 0;
        }

        var cells = sheet.Rows[row].Cells;
        double left = colEdge > 0 && colEdge - 1 < cells.Count
            ? cells[colEdge - 1].BorderThickness.Right
            : 0;
        double right = colEdge < colCount && colEdge < cells.Count
            ? cells[colEdge].BorderThickness.Left
            : 0;
        double raw = Math.Max(left, right);
        return raw > 0 ? RoundThickness(raw, layoutScale) : 0;
    }

    private static double RoundSizeUp(double value, double layoutScale)
    {
        if (double.IsFinite(layoutScale) && layoutScale > 0)
        {
            return LayoutHelper.RoundLayoutSizeUp(new Size(value, value), layoutScale, layoutScale).Width;
        }

        return value;
    }

    private static double RoundThickness(double value, double layoutScale)
    {
        if (double.IsFinite(layoutScale) && layoutScale > 0)
        {
            return LayoutHelper.RoundLayoutValue(value, layoutScale);
        }

        return value;
    }
}

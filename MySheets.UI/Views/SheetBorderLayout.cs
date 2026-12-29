using System;
using System.Collections.Generic;
using Avalonia;
using Avalonia.Layout;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public static class SheetBorderLayout {
    public static List<Rect> ComputeBorderRects(SheetViewModel sheet) {
        var rects = new List<Rect>();
        int rowCount = sheet.Rows.Count;
        int colCount = sheet.ColumnHeaders.Count;
        var colX = GetEdges(sheet.ColumnWidths);
        var rowY = GetEdges(sheet.RowHeights);

        for (int r = 0; r <= rowCount; r++) {
            for (int c = 0; c < colCount; c++) {
                double t = Horizontal(r, c);
                if (t <= 0) continue;

                int startCol = c;
                while (c + 1 < colCount && Horizontal(r, c + 1) == t) c++;

                double x = colX[startCol];
                // Extend over a vertical line that starts here, so the corner has no gap.
                if (r > 0 && startCol > 0 && Horizontal(r, startCol - 1) < t) {
                    double vertical = Vertical(r, startCol);
                    if (vertical > Vertical(r - 1, startCol)) x = Math.Max(0, x - vertical);
                }
                rects.Add(new Rect(x, Math.Max(0, rowY[r] - t), colX[c + 1] - x, t));
            }
        }

        for (int c = 0; c <= colCount; c++) {
            for (int r = 0; r < rowCount; r++) {
                double t = Vertical(r, c);
                if (t <= 0) continue;

                int startRow = r;
                while (r + 1 < rowCount && Vertical(r + 1, c) == t) r++;

                rects.Add(new Rect(Math.Max(0, colX[c] - t), rowY[startRow], t, rowY[r + 1] - rowY[startRow]));
            }
        }

        return rects;

        // Neighbouring cells share one line, as thick as the thicker of their two borders.
        double Horizontal(int edge, int col) => RoundThickness(
            edge > 0 ? sheet.Rows[edge - 1].Cells[col].BorderThickness.Bottom : 0,
            edge < rowCount ? sheet.Rows[edge].Cells[col].BorderThickness.Top : 0);

        double Vertical(int row, int edge) => row == rowCount ? 0 : RoundThickness(
            edge > 0 ? sheet.Rows[row].Cells[edge - 1].BorderThickness.Right : 0,
            edge < colCount ? sheet.Rows[row].Cells[edge].BorderThickness.Left : 0);

        double RoundThickness(double first, double second) =>
            LayoutHelper.RoundLayoutValue(Math.Max(first, second), sheet.LayoutScale);
    }

    private static List<double> GetEdges(IEnumerable<double> sizes) {
        List<double> edges = [0];
        foreach (double size in sizes) edges.Add(edges[^1] + size);
        return edges;
    }
}

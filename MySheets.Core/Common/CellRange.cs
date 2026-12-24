namespace MySheets.Core.Common;

internal readonly record struct CellRange(int Top, int Left, int Bottom, int Right) {
    public static CellRange Parse(string expression) {
        var parts = expression.Split(':');
        if (parts.Length != 2) throw new ArgumentException("Invalid range format.");
        var start = CellReferenceUtility.ParseReference(parts[0]);
        var end = CellReferenceUtility.ParseReference(parts[1]);
        return new(Math.Min(start.Row, end.Row), Math.Min(start.Col, end.Col),
            Math.Max(start.Row, end.Row), Math.Max(start.Col, end.Col));
    }

    public IEnumerable<(int Row, int Col)> Cells() {
        for (int row = Top; row <= Bottom; row++) {
            for (long col = Left; col <= Right; col++) {
                yield return (row, (int)col);
            }
        }
    }

    public CellRange ResizeLike(CellRange other) {
        int bottom = checked(Top + (other.Bottom - other.Top));
        int right = checked(Left + (other.Right - other.Left));
        // A reference must also fit its one-based row in an int.
        if (bottom == int.MaxValue) throw new ArgumentException("Row out of range.");
        return new(Top, Left, bottom, right);
    }
}

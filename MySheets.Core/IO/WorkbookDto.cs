using MySheets.Core.Domain;

namespace MySheets.Core.IO;

public record SheetData(
    string Name,
    IEnumerable<Cell> Cells,
    Dictionary<int, double> RowHeights,
    Dictionary<int, double> ColumnWidths
) {
    public int RowCount => Cells.Select(cell => cell.Row).Concat(RowHeights.Keys).DefaultIfEmpty(-1).Max() + 1;
    public int ColumnCount => Cells.Select(cell => cell.Col).Concat(ColumnWidths.Keys).DefaultIfEmpty(-1).Max() + 1;
}

public record CellDto(
    int Row,
    int Col,
    string Expression,
    double FontSize,
    bool IsBold,
    bool IsItalic,
    string TextColor,
    string BackgroundColor,
    string BorderThickness,
    string TextAlignment,
    string? NumberFormat = null
);

public class WorkbookDto {
    public List<SheetDto> Sheets { get; set; } = [];
}

public class SheetDto {
    public string? SheetName { get; set; }
    public List<CellDto> Cells { get; set; } = [];
    public Dictionary<int, double> RowHeights { get; set; } = [];
    public Dictionary<int, double> ColumnWidths { get; set; } = [];
}

using System.Text.Json;
using System.Text.Json.Serialization;
using MySheets.Core.Domain;

namespace MySheets.Core.IO;

public class FileService {
    private static readonly JsonSerializerOptions JsonOptions = new() {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    internal static bool ShouldSave(Cell cell) =>
        cell.Expression.Length > 0 || cell.IsBold || cell.IsItalic ||
        cell.NumberFormat != CellDefaults.NumberFormat ||
        cell.FontSize != CellDefaults.FontSize ||
        cell.TextColor != CellDefaults.TextColor ||
        cell.BackgroundColor != CellDefaults.BackgroundColor ||
        cell.BorderThickness != CellDefaults.BorderThickness ||
        cell.TextAlignment != CellDefaults.TextAlignment;

    public void SaveWorkbook(string path, IEnumerable<(string Name, IEnumerable<Cell> Cells,
        Dictionary<int, double> RowHeights, Dictionary<int, double> ColumnWidths)> sheets, bool updateExisting) {
        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            XlsxFile.Save(path, sheets, updateExisting);
            return;
        }

        var data = new WorkbookDto {
            Sheets = sheets.Select(s => ToDto(s.Name, s.Cells, s.RowHeights, s.ColumnWidths)).ToList()
        };
        File.WriteAllText(path, JsonSerializer.Serialize(data, JsonOptions));
    }

    private static SheetDto ToDto(string name, IEnumerable<Cell> cells, Dictionary<int, double> rowHeights,
        Dictionary<int, double> colWidths) => new() {
            SheetName = name,
            Cells = cells.Where(ShouldSave).Select(c => new CellDto(
                c.Row, c.Col, c.Expression, c.FontSize, c.IsBold, c.IsItalic,
                c.TextColor, c.BackgroundColor, c.BorderThickness, c.TextAlignment,
                c.NumberFormat == CellDefaults.NumberFormat ? null : c.NumberFormat)).ToList(),
            RowHeights = rowHeights,
            ColumnWidths = colWidths
        };

    public WorkbookDto LoadWorkbook(string path) {
        if (!File.Exists(path)) throw new FileNotFoundException("File not found", path);

        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) return XlsxFile.Load(path);

        using var json = JsonDocument.Parse(File.ReadAllText(path));
        var root = json.RootElement;
        var workbook = root.ValueKind switch {
            JsonValueKind.Object when root.TryGetProperty(nameof(WorkbookDto.Sheets), out _) =>
                root.Deserialize<WorkbookDto>(JsonOptions)!,
            JsonValueKind.Object when root.EnumerateObject().Any(p => p.Name is
                nameof(SheetDto.Cells) or nameof(SheetDto.RowHeights) or nameof(SheetDto.ColumnWidths)
                or nameof(SheetDto.SheetName)) =>
                new WorkbookDto { Sheets = [root.Deserialize<SheetDto>(JsonOptions)!] },
            JsonValueKind.Array => new WorkbookDto {
                Sheets = [new SheetDto { Cells = root.Deserialize<List<CellDto>>(JsonOptions)! }]
            },
            _ => throw new InvalidDataException("Unrecognized workbook format.")
        };

        if (workbook.Sheets is not { Count: > 0 }) throw new InvalidDataException("Empty workbook.");
        foreach (var sheet in workbook.Sheets) {
            if (sheet?.Cells == null || sheet.RowHeights == null || sheet.ColumnWidths == null
                || sheet.Cells.Any(cell => cell?.Expression == null)) {
                throw new InvalidDataException("Invalid worksheet contents.");
            }
        }
        return workbook;
    }
}

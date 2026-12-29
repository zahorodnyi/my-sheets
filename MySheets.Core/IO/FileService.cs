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
        Dictionary<int, double> RowHeights, Dictionary<int, double> ColumnWidths)> sheets) {
        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            XlsxFile.Save(path, sheets);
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
        if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty(nameof(WorkbookDto.Sheets), out _)) {
            var data = root.Deserialize<WorkbookDto>(JsonOptions);
            if (data?.Sheets == null || data.Sheets.Any(sheet => sheet == null)) {
                throw new InvalidDataException("Invalid workbook sheet list.");
            }
            return data;
        }
        var legacy = root.ValueKind == JsonValueKind.Array
            ? new SheetDto { Cells = root.Deserialize<List<CellDto>>(JsonOptions) ?? [] }
            : root.Deserialize<SheetDto>(JsonOptions) ?? new SheetDto();
        return new WorkbookDto { Sheets = [legacy] };
    }
}

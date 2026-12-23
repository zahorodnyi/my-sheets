using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using ClosedXML.Excel;
using MySheets.Core.Domain;

namespace MySheets.Core.IO;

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
    string TextAlignment
);

public class SheetDto {
    public List<CellDto> Cells { get; set; } = new();
    public Dictionary<int, double> RowHeights { get; set; } = new();
    public Dictionary<int, double> ColumnWidths { get; set; } = new();
}

public class FileService {
    private const double PxToPoints = 0.75;
    private const double PxToCharWidth = 1.0 / 7.0;
    private const double MaxDateSerial = 2958466;

    private static readonly JsonSerializerOptions JsonOptions = new() {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private static bool ShouldSave(Cell cell) =>
        cell.Expression.Length > 0 || cell.IsBold || cell.IsItalic ||
        cell.FontSize != CellDefaults.FontSize ||
        cell.TextColor != CellDefaults.TextColor ||
        cell.BackgroundColor != CellDefaults.BackgroundColor ||
        cell.BorderThickness != CellDefaults.BorderThickness ||
        cell.TextAlignment != CellDefaults.TextAlignment;

    public void Save(string path, IEnumerable<Cell> cells, Dictionary<int, double> rowHeights, Dictionary<int, double> colWidths) {
        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            SaveAsXlsx(path, cells, rowHeights, colWidths);
        }
        else {
            var cellDtos = cells
                .Where(ShouldSave)
                .Select(c => new CellDto(
                    c.Row,
                    c.Col,
                    c.Expression,
                    c.FontSize,
                    c.IsBold,
                    c.IsItalic,
                    c.TextColor,
                    c.BackgroundColor,
                    c.BorderThickness,
                    c.TextAlignment
                )).ToList();

            var sheetData = new SheetDto {
                Cells = cellDtos,
                RowHeights = rowHeights,
                ColumnWidths = colWidths
            };

            var json = JsonSerializer.Serialize(sheetData, JsonOptions);
            File.WriteAllText(path, json);
        }
    }

    private static void SaveAsXlsx(string path, IEnumerable<Cell> cells, Dictionary<int, double> rowHeights, Dictionary<int, double> colWidths) {
        using var workbook = File.Exists(path) && new FileInfo(path).Length > 0
            ? new XLWorkbook(path)
            : new XLWorkbook();
        var worksheetName = "Sheet1";
        IXLWorksheet worksheet;

        if (workbook.Worksheets.TryGetWorksheet(worksheetName, out var existingSheet)) {
            worksheet = existingSheet;
            worksheet.Clear();
        }
        else {
            worksheet = workbook.Worksheets.Add(worksheetName);
        }

        foreach (var kvp in rowHeights) {
            worksheet.Row(kvp.Key + 1).Height = kvp.Value * PxToPoints;
        }

        foreach (var kvp in colWidths) {
            worksheet.Column(kvp.Key + 1).Width = kvp.Value * PxToCharWidth;
        }

        foreach (var cell in cells.Where(ShouldSave)) {
            var xlCell = worksheet.Cell(cell.Row + 1, cell.Col + 1);

            WriteContent(xlCell, cell);

            if (cell.IsBold) xlCell.Style.Font.Bold = true;
            if (cell.IsItalic) xlCell.Style.Font.Italic = true;
            if (cell.FontSize > 0) xlCell.Style.Font.FontSize = cell.FontSize;

            if (cell.TextColor != CellDefaults.TextColor && ParseColor(cell.TextColor) is { } text) {
                xlCell.Style.Font.FontColor = text;
            }
            if (cell.BackgroundColor != CellDefaults.BackgroundColor && ParseColor(cell.BackgroundColor) is { } fill) {
                xlCell.Style.Fill.BackgroundColor = fill;
            }

            xlCell.Style.Alignment.Horizontal = cell.TextAlignment switch {
                "Center" => XLAlignmentHorizontalValues.Center,
                "Right" => XLAlignmentHorizontalValues.Right,
                _ => XLAlignmentHorizontalValues.Left
            };

            if (cell.BorderThickness != CellDefaults.BorderThickness && !string.IsNullOrEmpty(cell.BorderThickness)) {
                var parts = cell.BorderThickness.Split(',');

                if (parts.Length != 4) continue;
                var border = xlCell.Style.Border;
                border.LeftBorder = BorderStyle(parts[0]);
                border.TopBorder = BorderStyle(parts[1]);
                border.RightBorder = BorderStyle(parts[2]);
                border.BottomBorder = BorderStyle(parts[3]);
            }
        }

        workbook.SaveAs(path);
    }

    private static void WriteContent(IXLCell xlCell, Cell cell) {
        if (cell.Expression.Length == 0) return;
        // Excel only keeps content in the top-left cell of a merged range.
        if (xlCell.MergedRange() is { } merged && !merged.FirstCell().Address.Equals(xlCell.Address)) merged.Unmerge();

        if (cell.Type == CellType.Formula) {
            xlCell.FormulaA1 = cell.Expression[1..];
        }
        else if (cell.Type == CellType.Number && cell.Value is double number && double.IsFinite(number)) {
            xlCell.Value = number;
        }
        else if (cell.Type == CellType.Boolean && CellLiteral.TryParse(cell.Expression, out bool boolean)) {
            xlCell.Value = boolean;
        }
        else if (cell.Type == CellType.Date && CellLiteral.TryParse(cell.Expression, out DateTime date)) {
            xlCell.Value = date;
        }
        else if (cell.Type == CellType.Time && CellLiteral.TryParse(cell.Expression, out TimeSpan time)) {
            xlCell.Value = time;
        }
        else {
            // ClosedXML turns a leading apostrophe into Excel's quote-prefix style, like typing it in Excel.
            xlCell.Value = cell.Expression;
        }
    }

    private static XLBorderStyleValues BorderStyle(string thickness) =>
        double.TryParse(thickness, NumberStyles.Float, CultureInfo.InvariantCulture, out var width) && width > 0
            ? XLBorderStyleValues.Thin
            : XLBorderStyleValues.None;

    private static XLColor? ParseColor(string hex) {
        if (string.IsNullOrEmpty(hex)) return null;
        if (hex.Length == 9 && hex.StartsWith('#')) hex = "#" + hex[3..];
        try {
            return XLColor.FromHtml(hex);
        }
        catch (Exception ex) when (ex is ArgumentException or FormatException) {
            return null;
        }
    }

    public SheetDto Load(string path) {
        if (!File.Exists(path)) throw new FileNotFoundException("File not found", path);

        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            return LoadFromXlsx(path);
        }

        var json = File.ReadAllText(path);
        if (json.AsSpan().TrimStart().StartsWith("[")) {
            return new SheetDto { Cells = JsonSerializer.Deserialize<List<CellDto>>(json, JsonOptions) ?? [] };
        }
        return JsonSerializer.Deserialize<SheetDto>(json, JsonOptions) ?? new SheetDto();
    }

    private static SheetDto LoadFromXlsx(string path) {
        var result = new SheetDto();
        using var workbook = new XLWorkbook(path);
        var worksheet = workbook.Worksheet(1);

        foreach (var row in worksheet.Rows()) {
            result.RowHeights[row.RowNumber() - 1] = row.Height / PxToPoints;
        }
        foreach (var col in worksheet.Columns()) {
            result.ColumnWidths[col.ColumnNumber() - 1] = col.Width / PxToCharWidth;
        }

        foreach (var cell in worksheet.CellsUsed(XLCellsUsedOptions.AllContents | XLCellsUsedOptions.NormalFormats)) {
            var style = cell.Style;
            var border = style.Border;
            string thickness = string.Join(",", Side(border.LeftBorder), Side(border.TopBorder),
                Side(border.RightBorder), Side(border.BottomBorder));

            result.Cells.Add(new CellDto(
                cell.Address.RowNumber - 1,
                cell.Address.ColumnNumber - 1,
                ReadExpression(cell),
                style.Font.FontSize,
                style.Font.Bold,
                style.Font.Italic,
                ReadColor(style.Font.FontColor, CellDefaults.TextColor),
                style.Fill.PatternType == XLFillPatternValues.None
                    ? CellDefaults.BackgroundColor
                    : ReadColor(style.Fill.BackgroundColor, CellDefaults.BackgroundColor),
                thickness == "0,0,0,0" ? CellDefaults.BorderThickness : thickness,
                style.Alignment.Horizontal == XLAlignmentHorizontalValues.General
                    ? CellDefaults.TextAlignment
                    : style.Alignment.Horizontal.ToString()
            ));
        }
        return result;
    }

    private static string ReadExpression(IXLCell cell) {
        if (cell.HasFormula) return "=" + cell.FormulaA1;

        var value = cell.Value;
        return value.Type switch {
            XLDataType.Text => Cell.ToTextExpression(value.GetText()),
            XLDataType.Boolean => CellLiteral.Format(value.GetBoolean()),
            XLDataType.DateTime when IsExcelDate(value) => CellLiteral.Format(value.GetDateTime()),
            XLDataType.TimeSpan when IsExcelDate(value) => CellLiteral.Format(value.GetTimeSpan()),
            XLDataType.Number or XLDataType.DateTime or XLDataType.TimeSpan =>
                value.GetUnifiedNumber().ToString(CultureInfo.InvariantCulture),
            _ => value.ToString(CultureInfo.InvariantCulture)
        };
    }

    // Excel cannot display serial numbers outside this range as a date or time.
    private static bool IsExcelDate(XLCellValue value) => value.GetUnifiedNumber() is >= 0 and < MaxDateSerial;

    private static string Side(XLBorderStyleValues border) => border == XLBorderStyleValues.None ? "0" : "1";

    private static string ReadColor(XLColor color, string fallback) {
        if (color == XLColor.NoColor || color.ColorType == XLColorType.Theme) return fallback;
        var rgb = color.Color;
        return $"#{rgb.R:X2}{rgb.G:X2}{rgb.B:X2}";
    }
}

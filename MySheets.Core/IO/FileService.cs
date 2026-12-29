using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using MySheets.Core.Common;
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
    string TextAlignment,
    string? NumberFormat = null
);

public class WorkbookDto {
    public List<SheetDto> Sheets { get; set; } = [];
}

public class SheetDto {
    public string? SheetName { get; set; }
    public List<CellDto> Cells { get; set; } = new();
    public Dictionary<int, double> RowHeights { get; set; } = new();
    public Dictionary<int, double> ColumnWidths { get; set; } = new();
}

public class FileService {
    private const double PxToPoints = 0.75;
    private const double PxToCharWidth = 1.0 / 7.0;
    private const string DefaultSheetName = "Sheet1";
    private const XLCellsUsedOptions ReadOptions = XLCellsUsedOptions.AllContents | XLCellsUsedOptions.NormalFormats;

    private static readonly JsonSerializerOptions JsonOptions = new() {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    private static bool ShouldSave(Cell cell) =>
        cell.Expression.Length > 0 || cell.IsBold || cell.IsItalic ||
        cell.NumberFormat != CellDefaults.NumberFormat ||
        cell.FontSize != CellDefaults.FontSize ||
        cell.TextColor != CellDefaults.TextColor ||
        cell.BackgroundColor != CellDefaults.BackgroundColor ||
        cell.BorderThickness != CellDefaults.BorderThickness ||
        cell.TextAlignment != CellDefaults.TextAlignment;

    public void SaveWorkbook(string path, IEnumerable<(string Name, IEnumerable<Cell> Cells,
        Dictionary<int, double> RowHeights, Dictionary<int, double> ColumnWidths)> sheets) {
        if (!path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            var data = new WorkbookDto {
                Sheets = sheets.Select(s => ToDto(s.Name, s.Cells, s.RowHeights, s.ColumnWidths)).ToList()
            };
            File.WriteAllText(path, JsonSerializer.Serialize(data, JsonOptions));
            return;
        }

        using var workbook = OpenOrCreate(path);
        int position = 0;
        foreach (var sheet in sheets) {
            var worksheet = PrepareWorksheet(workbook, sheet.Name, out var formats);
            worksheet.Name = sheet.Name;
            worksheet.Position = ++position;
            WriteWorksheet(worksheet, sheet.Cells, sheet.RowHeights, sheet.ColumnWidths, formats);
        }
        while (workbook.Worksheets.Count > position) workbook.Worksheet(position + 1).Delete();
        workbook.SaveAs(path);
    }

    private static SheetDto ToDto(string? name, IEnumerable<Cell> cells, Dictionary<int, double> rowHeights,
        Dictionary<int, double> colWidths) => new() {
            SheetName = name,
            Cells = cells.Where(ShouldSave).Select(c => new CellDto(
                c.Row, c.Col, c.Expression, c.FontSize, c.IsBold, c.IsItalic,
                c.TextColor, c.BackgroundColor, c.BorderThickness, c.TextAlignment,
                c.NumberFormat == CellDefaults.NumberFormat ? null : c.NumberFormat)).ToList(),
            RowHeights = rowHeights,
            ColumnWidths = colWidths
        };

    private static XLWorkbook OpenOrCreate(string path) =>
        File.Exists(path) && new FileInfo(path).Length > 0 ? new XLWorkbook(path) : new XLWorkbook();

    /// <summary>Saves the sheet and returns the name of the worksheet written, or null for JSON files.</summary>
    /// <param name="sheetName">
    /// Worksheet of the existing workbook the cells were loaded from, to update in place.
    /// When null or blank, the first worksheet is replaced, since that is the one <see cref="Load"/> reads.
    /// </param>
    public string? Save(string path, IEnumerable<Cell> cells, Dictionary<int, double> rowHeights, Dictionary<int, double> colWidths, string? sheetName = null) {
        if (!path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            var data = ToDto(null, cells, rowHeights, colWidths);
            File.WriteAllText(path, JsonSerializer.Serialize(data, JsonOptions));
            return null;
        }

        using var workbook = OpenOrCreate(path);
        var worksheet = PrepareWorksheet(workbook, sheetName, out var formats);
        WriteWorksheet(worksheet, cells, rowHeights, colWidths, formats);
        workbook.SaveAs(path);
        return worksheet.Name;
    }

    private static void WriteWorksheet(IXLWorksheet worksheet, IEnumerable<Cell> cells,
        Dictionary<int, double> rowHeights, Dictionary<int, double> colWidths,
        Dictionary<(int Row, int Col), SavedNumberFormat> numberFormats) {
        foreach (var kvp in rowHeights) {
            worksheet.Row(kvp.Key + 1).Height = kvp.Value * PxToPoints;
        }

        foreach (var kvp in colWidths) {
            worksheet.Column(kvp.Key + 1).Width = kvp.Value * PxToCharWidth;
        }

        var fontName = worksheet.Style.Font.FontName;
        foreach (var cell in cells) {
            if (cell.HasExplicitNumberFormat) numberFormats.Remove((cell.Row + 1, cell.Col + 1));
            if (!ShouldSave(cell)) continue;

            var xlCell = worksheet.Cell(cell.Row + 1, cell.Col + 1);
            // Sheet, row and column styles survive clearing; cells must not inherit them.
            // The font name is kept because MySheets does not model it.
            xlCell.Style = XLWorkbook.DefaultStyle;
            xlCell.Style.Font.FontName = fontName;
            WriteContent(xlCell, cell);
            if (CanWriteNumberFormat(cell)) {
                xlCell.Style.NumberFormat.Format = cell.NumberFormat;
            }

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

        foreach (var format in numberFormats.Values) {
            format.Restore(worksheet);
        }
    }

    private static IXLWorksheet PrepareWorksheet(XLWorkbook workbook, string? sheetName,
        out Dictionary<(int Row, int Col), SavedNumberFormat> numberFormats) {
        numberFormats = [];
        if (string.IsNullOrWhiteSpace(sheetName)) sheetName = null;
        if (workbook.Worksheets.Count == 0) return workbook.Worksheets.Add(sheetName ?? DefaultSheetName);

        if (sheetName == null) {
            var first = workbook.Worksheet(1);
            first.Clear();
            return first;
        }
        if (!workbook.Worksheets.TryGetWorksheet(sheetName, out var worksheet)) {
            // Renamed or deleted since it was loaded: add it back rather than overwrite another sheet.
            return workbook.Worksheets.Add(sheetName, 1);
        }

        // Preserve formats that were not loaded into the model, including Excel date and time IDs.
        numberFormats = worksheet.CellsUsed(ReadOptions)
            .Where(cell => cell.Style.NumberFormat.NumberFormatId != 0)
            .Select(SavedNumberFormat.From)
            .ToDictionary(format => (format.Row, format.Col));
        worksheet.Clear(XLClearOptions.Contents | XLClearOptions.NormalFormats);
        return worksheet;
    }

    private static bool CanWriteNumberFormat(Cell cell) {
        if (cell.NumberFormat == CellDefaults.NumberFormat || cell.Type == CellType.Time) return false;
        if (cell.Type is not (CellType.Number or CellType.Date)) return true;

        // Excel stores dates and times as numbers. ClosedXML infers the type from the first
        // format token outside quoted units, colors and locales. Keep elapsed time tokens like [h].
        string pattern = Regex.Replace(cell.NumberFormat.ToLowerInvariant(), @"""[^""]*""|\[(?![hms]+\])[^\]]*\]", "");
        int first = pattern.AsSpan().IndexOfAny("0#?ymdhs[");
        if (cell.Type == CellType.Number) return first < 0 || pattern[first] is '0' or '#' or '?';
        if (first < 0) return false;

        // The m in mm:ss stands for minutes.
        return pattern[first] is 'd' or 'y' ||
            pattern[first] == 'm' && !pattern.AsSpan(first).TrimStart('m').StartsWith(":s");
    }

    private static void WriteContent(IXLCell xlCell, Cell cell) {
        if (cell.Expression.Length == 0) return;
        // Excel only keeps content in the top-left cell of a merged range.
        if (xlCell.MergedRange() is { } merged && !merged.FirstCell().Address.Equals(xlCell.Address)) merged.Unmerge();

        if (cell.Type == CellType.Formula) {
            xlCell.FormulaA1 = CellReferenceUtility.QuoteSheetNamesForExcel(cell.Expression[1..]);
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

    private readonly record struct SavedNumberFormat(int Row, int Col, bool HasFormula, XLDataType DataType, int Id, string Format) {
        public static SavedNumberFormat From(IXLCell cell) => new(
            cell.Address.RowNumber, cell.Address.ColumnNumber, cell.HasFormula, cell.DataType,
            cell.Style.NumberFormat.NumberFormatId, cell.Style.NumberFormat.Format);

        // A format is only valid for the kind of value it was chosen for: a number in a date format becomes a date.
        public void Restore(IXLWorksheet worksheet) {
            var cell = worksheet.Cell(Row, Col);
            if (cell.HasFormula != HasFormula || (!HasFormula && cell.DataType != DataType)) return;
            if (Id > 0) {
                cell.Style.NumberFormat.NumberFormatId = Id;
            }
            else {
                cell.Style.NumberFormat.Format = Format;
            }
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

    public SheetDto Load(string path) => LoadWorkbook(path).Sheets.First();

    public WorkbookDto LoadWorkbook(string path) {
        if (!File.Exists(path)) throw new FileNotFoundException("File not found", path);

        if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) {
            using var workbook = new XLWorkbook(path);
            return new WorkbookDto {
                Sheets = workbook.Worksheets.OrderBy(sheet => sheet.Position).Select(ReadWorksheet).ToList()
            };
        }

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

    private static SheetDto ReadWorksheet(IXLWorksheet worksheet) {
        var result = new SheetDto { SheetName = worksheet.Name };
        foreach (var row in worksheet.Rows()) {
            result.RowHeights[row.RowNumber() - 1] = row.Height / PxToPoints;
        }
        foreach (var col in worksheet.Columns()) {
            result.ColumnWidths[col.ColumnNumber() - 1] = col.Width / PxToCharWidth;
        }

        foreach (var cell in worksheet.CellsUsed(ReadOptions)) {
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
                    : style.Alignment.Horizontal.ToString(),
                ReadNumberFormat(style.NumberFormat)
            ));
        }
        return result;
    }

    private static string? ReadNumberFormat(IXLNumberFormat format) {
        // ClosedXML leaves Format empty for built-in Excel formats.
        return (XLPredefinedFormat.Number)format.NumberFormatId switch {
            XLPredefinedFormat.Number.Integer => "0",
            XLPredefinedFormat.Number.Precision2 => "0.00",
            XLPredefinedFormat.Number.IntegerWithSeparator => "#,##0",
            XLPredefinedFormat.Number.Precision2WithSeparator => "#,##0.00",
            XLPredefinedFormat.Number.PercentInteger => "0%",
            XLPredefinedFormat.Number.PercentPrecision2 => "0.00%",
            _ => format.Format is "" or CellDefaults.NumberFormat ? null : format.Format
        };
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
    private static bool IsExcelDate(XLCellValue value) => value.GetUnifiedNumber() is >= 0 and < CellLiteral.MaxDateSerial;

    private static string Side(XLBorderStyleValues border) => border == XLBorderStyleValues.None ? "0" : "1";

    private static string ReadColor(XLColor color, string fallback) {
        if (color == XLColor.NoColor || color.ColorType == XLColorType.Theme) return fallback;
        var rgb = color.Color;
        return $"#{rgb.R:X2}{rgb.G:X2}{rgb.B:X2}";
    }
}

using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.Core.IO;

internal static class XlsxFile {
    private const double PxToPoints = 0.75;
    private const double PxToCharWidth = 1.0 / 7.0;
    private const XLCellsUsedOptions ReadOptions = XLCellsUsedOptions.AllContents | XLCellsUsedOptions.NormalFormats;

    public static void Save(string path, IEnumerable<(string Name, IEnumerable<Cell> Cells,
        Dictionary<int, double> RowHeights, Dictionary<int, double> ColumnWidths)> sheets, bool updateExisting) {
        using var workbook = updateExisting && File.Exists(path) && new FileInfo(path).Length > 0
            ? new XLWorkbook(path) : new XLWorkbook();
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

    private static void WriteWorksheet(IXLWorksheet worksheet, IEnumerable<Cell> cells,
        Dictionary<int, double> rowHeights, Dictionary<int, double> colWidths,
        Dictionary<(int Row, int Col), SavedNumberFormat> numberFormats) {
        foreach (var (row, height) in rowHeights) {
            worksheet.Row(row + 1).Height = height * PxToPoints;
        }

        foreach (var (col, width) in colWidths) {
            worksheet.Column(col + 1).Width = width * PxToCharWidth;
        }

        var fontName = worksheet.Style.Font.FontName;
        foreach (var cell in cells) {
            if (cell.HasExplicitNumberFormat) numberFormats.Remove((cell.Row + 1, cell.Col + 1));
            if (!FileService.ShouldSave(cell)) continue;

            var xlCell = worksheet.Cell(cell.Row + 1, cell.Col + 1);
            // Ignore inherited styles except the font name, which MySheets does not model.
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

    private static IXLWorksheet PrepareWorksheet(XLWorkbook workbook, string sheetName,
        out Dictionary<(int Row, int Col), SavedNumberFormat> numberFormats) {
        numberFormats = [];
        if (!workbook.Worksheets.TryGetWorksheet(sheetName, out var worksheet)) {
            return workbook.Worksheets.Add(sheetName);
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

        // ClosedXML infers dates and times from the first format token, including elapsed units like [h].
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

        // Restoring a date format on a number would change its type on reload.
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

    public static WorkbookDto Load(string path) {
        using var workbook = new XLWorkbook(path);
        return new WorkbookDto {
            Sheets = workbook.Worksheets.OrderBy(sheet => sheet.Position).Select(ReadWorksheet).ToList()
        };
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
                thickness switch {
                    "0,0,0,0" => CellDefaults.BorderThickness,
                    // The compact right/bottom pair is reserved for the default grid.
                    CellDefaults.BorderThickness => "0, 0, 1, 1",
                    _ => thickness
                },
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

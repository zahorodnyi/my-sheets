using MySheets.Core.Common;

namespace MySheets.Core.Domain;

public sealed class Workbook {
    private readonly List<Worksheet> _sheets = [];
    public IReadOnlyList<Worksheet> Sheets { get; }

    public Workbook() => Sheets = _sheets.AsReadOnly();

    public Worksheet? GetSheet(string name) =>
        _sheets.Find(sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    public Worksheet AddSheet(string? name = null) {
        if (name == null) {
            int index = 1;
            do name = $"Sheet{index++}"; while (GetSheet(name) != null);
        }
        ValidateName(name);
        var sheet = new Worksheet { Name = name, Workbook = this };
        _sheets.Add(sheet);
        RefreshReferences(name);
        return sheet;
    }

    public void RemoveSheet(Worksheet sheet) {
        if (!_sheets.Remove(sheet)) throw new ArgumentException("Sheet does not belong to this workbook.");
        sheet.Workbook = null;
        // Rebind in both directions, leaving the detached sheet usable on its own.
        foreach (var cell in QualifiedFormulas(sheet)) sheet.SetCell(cell.Row, cell.Col, cell.Expression);
        RefreshReferences(sheet.Name);
    }

    public void RenameSheet(Worksheet sheet, string newName) {
        if (sheet.Workbook != this) throw new ArgumentException("Sheet does not belong to this workbook.");
        ValidateName(newName, sheet);
        string oldName = sheet.Name;
        if (oldName == newName) return;
        sheet.Name = newName;
        RefreshReferences(newName, oldName);
    }

    public static bool IsValidSheetName(string name) =>
        !string.IsNullOrWhiteSpace(name) && name.Length <= 31 && name.AsSpan().IndexOfAny("[]:*?/\\") < 0
        && !name.StartsWith('\'') && !name.EndsWith('\'');

    private void ValidateName(string name, Worksheet? current = null) {
        if (!IsValidSheetName(name)) {
            throw new ArgumentException("Use 1–31 characters, no []:*?/\\ and no leading or trailing apostrophe.");
        }
        if (GetSheet(name) is { } other && other != current) {
            throw new ArgumentException("A sheet with this name already exists.");
        }
    }

    private static IEnumerable<Cell> QualifiedFormulas(Worksheet sheet) =>
        sheet.Cells.Where(cell => cell.Type == CellType.Formula && cell.Expression.Contains('!'));

    private void RefreshReferences(string name, string? oldName = null) {
        foreach (var sheet in _sheets) {
            foreach (var cell in QualifiedFormulas(sheet)) {
                string formula = oldName == null ? cell.Expression
                    : CellReferenceUtility.RenameSheetReferences(cell.Expression, oldName, name);
                // Also bind formerly missing references when a sheet gets this name.
                if (formula != cell.Expression || CellReferenceUtility.ReferencesSheet(formula, name)) {
                    sheet.SetCell(cell.Row, cell.Col, formula);
                }
            }
        }
    }
}

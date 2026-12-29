using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Layout;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MySheets.Core.Domain;
using MySheets.Core.IO;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.ViewModels;

// A dedicated type, because the file libraries throw InvalidDataException with technical messages.
public sealed class SheetTooLargeException(string message) : Exception(message);

public partial class MainWindowViewModel : ObservableObject {
    // Every grid cell gets its own view model and controls, about 4 GB in total at this size.
    public const int MaxLoadedCells = 100_000;

    private readonly FileService _fileService = new();
    private bool _structureChanged;
    private bool _isConfirmingClose;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(WindowTitle))]
    private string? _workbookFilePath;

    [ObservableProperty] private SheetViewModel? _activeSheet;
    [ObservableProperty] private string _currentTextColor = CellDefaults.TextColor;
    [ObservableProperty] private string _currentFillColor = CellDefaults.BackgroundColor;

    public Workbook Workbook { get; private set; } = new();
    public ObservableCollection<SheetViewModel> Sheets { get; } = [];
    public IUnsavedChangesDialogs? Dialogs { get; set; }

    public string WindowTitle => WorkbookFilePath == null ? "MySheets" : $"{Path.GetFileName(WorkbookFilePath)} — MySheets";
    public bool HasUnsavedChanges => _structureChanged || Sheets.Any(sheet => sheet.HasUnsavedChanges);

    public double CurrentFontSize {
        get => ActiveSheet?.SelectedCell?.FontSize ?? CellDefaults.FontSize;
        set {
            if (double.IsFinite(value) && value > 0) {
                ActiveSheet?.SetFontSizeForSelection(FontSizeLimits.Normalize(value));
            }
        }
    }

    public string[] TextColors { get; } = [
        CellDefaults.TextColor, "#434343", "#666666", "#999999", "#FFFFFF", "#CC0000",
        "#E69138", "#F1C232", "#6AA84F", "#3D85C6", "#073763", "#674EA7"
    ];

    public string[] FillColors { get; } = [
        "#FFFFFF", "#F3F3F3", "#B7B7B7", "#F4CCCC", "#FCE5CD", "#FFF2CC",
        "#D9EAD3", "#D0E0E3", "#CFE2F3", "#D9D2E9", "#EAD1DC"
    ];

    public MainWindowViewModel() => AddNewSheet();

    [RelayCommand]
    public void AddNewSheet() {
        var newSheet = new SheetViewModel(Workbook.AddSheet());
        if (WorkbookFilePath != null) _structureChanged = true;
        Sheets.Add(newSheet);
        ActiveSheet = newSheet;
    }

    public void RenameSheet(SheetViewModel sheet, string name) {
        var oldName = sheet.Name;
        if (oldName == name) return;
        Workbook.RenameSheet(sheet.Worksheet, name);
        foreach (var tab in Sheets) tab.History.RenameSheetReferences(oldName, name);
        sheet.NotifyNameChanged();
        sheet.HasUnsavedChanges = true;
    }

    [RelayCommand]
    public async Task CloseSheetAsync(SheetViewModel sheet) {
        if (_isConfirmingClose || !Sheets.Contains(sheet)) return;

        bool removingSheet = Sheets.Count > 1;
        bool needsConfirmation = removingSheet ? sheet.HasUnsavedChanges : HasUnsavedChanges;
        var choice = needsConfirmation
            ? await SaveOrDiscardAsync(removingSheet ? sheet : null)
            : UnsavedChangesChoice.Discard;
        if (choice == UnsavedChangesChoice.Cancel) return;

        int index = Sheets.IndexOf(sheet);
        bool wasActive = ActiveSheet == sheet;
        Workbook.RemoveSheet(sheet.Worksheet);
        Sheets.RemoveAt(index);
        if (Sheets.Count == 0) {
            WorkbookFilePath = null;
            ActiveSheet = null;
        }
        else if (wasActive) {
            ActiveSheet = Sheets[Math.Min(index, Sheets.Count - 1)];
        }
        _structureChanged = WorkbookFilePath != null && choice != UnsavedChangesChoice.Save;
    }

    public async Task<bool> ConfirmCloseAllAsync() {
        return !HasUnsavedChanges || await SaveOrDiscardAsync() != UnsavedChangesChoice.Cancel;
    }

    private async Task<UnsavedChangesChoice> SaveOrDiscardAsync(SheetViewModel? removed = null) {
        if (_isConfirmingClose || Dialogs == null) return UnsavedChangesChoice.Cancel;

        _isConfirmingClose = true;
        try {
            string? saveError = null;
            while (true) {
                var choice = await Dialogs.AskToSaveAsync(removed?.Name, saveError);
                if (choice != UnsavedChangesChoice.Save) return choice;

                try {
                    var path = WorkbookFilePath ?? await Dialogs.PickSavePathAsync();
                    if (path == null) return UnsavedChangesChoice.Cancel;

                    // Write the intended tabs first. A failed save must leave the sheet and its links intact.
                    SaveWorkbook(path, removed);
                    return UnsavedChangesChoice.Save;
                }
                catch (Exception ex) {
                    saveError = ex.Message;
                }
            }
        }
        finally {
            _isConfirmingClose = false;
        }
    }

    [RelayCommand]
    private void IncreaseFontSize() => CurrentFontSize++;

    [RelayCommand]
    private void DecreaseFontSize() => CurrentFontSize--;

    [RelayCommand]
    private void ApplyNumberFormat(string format) =>
        ActiveSheet?.ApplyToSelection(cell => cell.SetNumberFormat(format));

    [RelayCommand]
    private void IncreaseDecimals() => ActiveSheet?.ApplyToSelection(cell => cell.AdjustDecimals(1));

    [RelayCommand]
    private void DecreaseDecimals() => ActiveSheet?.ApplyToSelection(cell => cell.AdjustDecimals(-1));

    [RelayCommand]
    private void ApplyTextColor(string color) {
        CurrentTextColor = color;
        ActiveSheet?.ApplyToSelection(cell => cell.SetTextColor(color));
    }

    [RelayCommand]
    private void ApplyFillColor(string color) {
        CurrentFillColor = color;
        ActiveSheet?.ApplyToSelection(cell => cell.SetBackgroundColor(color));
    }

    [RelayCommand]
    private void SetAlignment(HorizontalAlignment alignment) =>
        ActiveSheet?.ApplyToSelection(cell => cell.CellAlignment = alignment);

    public void SaveWorkbook(string path, SheetViewModel? excluded = null) {
        var tabs = Sheets.Where(sheet => sheet != excluded);
        _fileService.SaveWorkbook(path, tabs.Select(sheet => new SheetData(
            sheet.Name, sheet.Worksheet.Cells,
            sheet.Rows.Select((row, index) => (index, row.Height)).ToDictionary(),
            sheet.ColumnHeaders.Select((column, index) => (index, column.Width)).ToDictionary())),
            updateExisting: path == WorkbookFilePath);

        WorkbookFilePath = path;
        _structureChanged = false;
        foreach (var sheet in tabs) sheet.HasUnsavedChanges = false;
    }

    public void LoadWorkbook(string path) {
        var data = _fileService.LoadWorkbook(path);
        // An Excel file that has only chart sheets loads without any worksheets.
        if (data.Sheets.Count == 0) throw new InvalidDataException("Empty workbook.");

        // Validate the combined grid before constructing any cell controls or replacing the current tabs.
        var workbook = new Workbook();
        long remaining = MaxLoadedCells;
        foreach (var dto in data.Sheets) {
            dto.Cells.RemoveAll(cell => cell.Row < 0 || cell.Col < 0);
            var (rows, cols) = GridSize(dto);
            remaining -= rows * cols;
            if (remaining < 0) {
                throw new SheetTooLargeException(
                    $"This workbook is too large to open. MySheets can open up to {MaxLoadedCells:N0} cells across all sheets. " +
                    "Clear any content or formatting far from your data, then try again.");
            }
            string? name = dto.SheetName;
            if (name == null && data.Sheets.Count == 1) {
                string fileName = Path.GetFileNameWithoutExtension(path);
                if (Workbook.IsValidSheetName(fileName)) name = fileName;
            }
            workbook.AddSheet(name);
        }

        var loaded = workbook.Sheets.Zip(data.Sheets, LoadSheet).ToList();
        ActiveSheet = null;
        Sheets.Clear();
        Workbook = workbook;
        foreach (var sheet in loaded) Sheets.Add(sheet);
        ActiveSheet = Sheets[0];
        WorkbookFilePath = path;
        _structureChanged = false;
    }

    private static (long Rows, long Cols) GridSize(SheetDto dto) {
        int lastRow = dto.Cells.Select(cell => cell.Row).Concat(dto.RowHeights.Keys).DefaultIfEmpty(-1).Max();
        int lastCol = dto.Cells.Select(cell => cell.Col).Concat(dto.ColumnWidths.Keys).DefaultIfEmpty(-1).Max();
        return (Math.Max(lastRow + 1L, SheetViewModel.DefaultRows), Math.Max(lastCol + 1L, SheetViewModel.DefaultColumns));
    }

    private static SheetViewModel LoadSheet(Worksheet worksheet, SheetDto dto) {
        var sheet = new SheetViewModel(worksheet);
        var (rows, cols) = GridSize(dto);
        sheet.EnsureGridSize((int)rows, (int)cols);

        foreach (var cellDto in dto.Cells) {
            worksheet.SetCell(cellDto.Row, cellDto.Col, cellDto.Expression);

            var cell = worksheet.GetCell(cellDto.Row, cellDto.Col);
            if (cellDto.NumberFormat is { Length: > 0 } format) cell.NumberFormat = format;
            cell.FontSize = FontSizeLimits.Normalize(cellDto.FontSize);
            cell.IsBold = cellDto.IsBold;
            cell.IsItalic = cellDto.IsItalic;
            cell.TextColor = cellDto.TextColor ?? CellDefaults.TextColor;
            cell.BackgroundColor = cellDto.BackgroundColor ?? CellDefaults.BackgroundColor;
            cell.BorderThickness = cellDto.BorderThickness ?? CellDefaults.BorderThickness;
            cell.TextAlignment = cellDto.TextAlignment ?? CellDefaults.TextAlignment;
        }

        foreach (var (index, height) in dto.RowHeights.Where(IsValidSize)) {
            var row = sheet.Rows[index];
            row.Height = height;
            row.IsHeightManual = Math.Abs(height - row.AutoHeight) > 0.01;
        }
        foreach (var (index, width) in dto.ColumnWidths.Where(IsValidSize)) {
            sheet.ColumnHeaders[index].Width = width;
        }

        sheet.HasUnsavedChanges = false;
        return sheet;

        static bool IsValidSize(KeyValuePair<int, double> size) =>
            size.Key >= 0 && double.IsFinite(size.Value) && size.Value > 0;
    }
}

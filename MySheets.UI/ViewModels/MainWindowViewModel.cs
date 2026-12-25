using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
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

public partial class MainWindowViewModel : ObservableObject
{
    // Every grid cell gets its own view model and controls, about 4 GB in total at this size.
    public const int MaxLoadedCells = 100_000;

    private readonly FileService _fileService;
    public Workbook Workbook { get; private set; } = new();

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(WindowTitle))]
    private string? _workbookFilePath;

    public string WindowTitle => WorkbookFilePath == null ? "MySheets" : $"{Path.GetFileName(WorkbookFilePath)} — MySheets";
    public bool HasUnsavedChanges => _structureChanged || Sheets.Any(sheet => sheet.HasUnsavedChanges);
    private bool _structureChanged;
    private CellViewModel? _observedCell;
    private bool _isConfirmingClose;

    public IUnsavedChangesDialogs? Dialogs { get; set; }

    public ObservableCollection<SheetViewModel> Sheets { get; } = new();

    [ObservableProperty]
    private SheetViewModel? _activeSheet;

    public double CurrentFontSize
    {
        get => ActiveSheet?.SelectedCell?.FontSize ?? SheetStyleDefaults.FontSize;
        set
        {
            if (ActiveSheet != null && double.IsFinite(value) && value > 0)
            {
                ActiveSheet.SetFontSizeForSelection(SheetStyleDefaults.NormalizeFontSize(value));
                OnPropertyChanged();
            }
        }
    }

    public List<string> TextColors { get; } = new() {
        SheetStyleDefaults.TextColor, "#434343", "#666666", "#999999", "#FFFFFF", "#CC0000",
        "#E69138", "#F1C232", "#6AA84F", "#3D85C6", "#073763", "#674EA7"
    };

    public List<string> FillColors { get; } = new() {
        "#FFFFFF", "#F3F3F3", "#B7B7B7", "#F4CCCC", "#FCE5CD", "#FFF2CC",
        "#D9EAD3", "#D0E0E3", "#CFE2F3", "#D9D2E9", "#EAD1DC"
    };

    [ObservableProperty]
    private string _currentTextColor = SheetStyleDefaults.TextColor;

    [ObservableProperty]
    private string _currentFillColor = SheetStyleDefaults.BackgroundColor;

    public MainWindowViewModel()
    {
        _fileService = new FileService();
        AddNewSheet();
    }

    partial void OnActiveSheetChanged(SheetViewModel? oldValue, SheetViewModel? newValue)
    {
        if (oldValue != null)
        {
            oldValue.PropertyChanged -= ActiveSheetPropertyChanged;
        }
        if (newValue != null)
        {
            newValue.PropertyChanged += ActiveSheetPropertyChanged;
        }
        ObserveSelectedCell(newValue?.SelectedCell);
    }

    private void ActiveSheetPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SheetViewModel.SelectedCell))
        {
            ObserveSelectedCell(ActiveSheet?.SelectedCell);
        }
    }

    private void ObserveSelectedCell(CellViewModel? cell)
    {
        if (_observedCell != null)
        {
            _observedCell.PropertyChanged -= SelectedCellPropertyChanged;
        }
        _observedCell = cell;
        if (cell != null)
        {
            cell.PropertyChanged += SelectedCellPropertyChanged;
        }
        OnPropertyChanged(nameof(CurrentFontSize));
    }

    private void SelectedCellPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(CellViewModel.FontSize))
        {
            OnPropertyChanged(nameof(CurrentFontSize));
        }
    }

    [RelayCommand]
    public void AddNewSheet()
    {
        var newSheet = new SheetViewModel(Workbook.AddSheet());
        if (WorkbookFilePath != null) _structureChanged = true;
        Sheets.Add(newSheet);
        ActiveSheet = newSheet;
    }

    public void RenameSheet(SheetViewModel sheet, string name)
    {
        var oldName = sheet.Name;
        if (oldName == name) return;
        Workbook.RenameSheet(sheet.Worksheet, name);
        foreach (var tab in Sheets) tab.History.RenameSheetReferences(oldName, name);
        sheet.NotifyNameChanged();
        sheet.HasUnsavedChanges = true;
    }

    [RelayCommand]
    public async Task CloseSheetAsync(SheetViewModel sheet)
    {
        var previousSheet = ActiveSheet;
        if (!Sheets.Contains(sheet) || (sheet.HasUnsavedChanges && !await ConfirmCloseAsync([sheet])))
        {
            return;
        }

        RemoveSheet(sheet);
        if (previousSheet != null && Sheets.Contains(previousSheet))
        {
            ActiveSheet = previousSheet;
        }
    }

    public Task<bool> ConfirmCloseAllAsync()
    {
        var dirty = Sheets.Where(sheet => sheet.HasUnsavedChanges).ToList();
        if (HasUnsavedChanges && (Dialogs?.ConfirmsWholeWorkbook == true || _structureChanged))
        {
            return ConfirmCloseAsync([dirty.FirstOrDefault() ?? Sheets[0]]);
        }
        return ConfirmCloseAsync(dirty);
    }

    private async Task<bool> ConfirmCloseAsync(IReadOnlyCollection<SheetViewModel> sheets)
    {
        if (_isConfirmingClose)
        {
            return false;
        }

        _isConfirmingClose = true;
        try
        {
            foreach (var sheet in sheets)
            {
                // Show the sheet the question is about.
                ActiveSheet = sheet;
                if (!await SaveOrDiscardAsync(sheet))
                {
                    return false;
                }
            }
            return true;
        }
        finally
        {
            _isConfirmingClose = false;
        }
    }

    private async Task<bool> SaveOrDiscardAsync(SheetViewModel sheet)
    {
        if (Dialogs == null)
        {
            return false;
        }

        string? saveError = null;
        while (true)
        {
            var choice = await Dialogs.AskToSaveAsync(sheet, saveError);
            if (choice != UnsavedChangesChoice.Save)
            {
                return choice == UnsavedChangesChoice.Discard;
            }

            try
            {
                var path = Dialogs.ConfirmsWholeWorkbook ? WorkbookFilePath : sheet.FilePath;
                if (string.IsNullOrEmpty(path)) path = await Dialogs.PickSavePathAsync(sheet);
                if (path == null)
                {
                    return false;
                }
                SaveSheet(sheet, path);
                return true;
            }
            catch (Exception ex)
            {
                saveError = ex.Message;
            }
        }
    }

    private void RemoveSheet(SheetViewModel sheet)
    {
        int index = Sheets.IndexOf(sheet);
        if (index == -1)
        {
            return;
        }

        bool wasActive = ActiveSheet == sheet;

        Workbook.RemoveSheet(sheet.Worksheet);
        Sheets.Remove(sheet);
        if (Sheets.Count == 0)
        {
            WorkbookFilePath = null;
            ActiveSheet = null;
        }
        _structureChanged = WorkbookFilePath != null;
        if (wasActive && Sheets.Count > 0)
        {
            int newIndex = Math.Min(index, Sheets.Count - 1);
            ActiveSheet = Sheets[newIndex];
        }
    }

    [RelayCommand]
    private void AddRowToActive()
    {
        ActiveSheet?.AddRow();
    }

    [RelayCommand]
    private void RemoveRowFromActive()
    {
        ActiveSheet?.RemoveRow();
    }

    [RelayCommand]
    private void IncreaseFontSize()
    {
        if (ActiveSheet != null)
        {
            double current = CurrentFontSize;
            if (current < SheetStyleDefaults.MaxFontSize)
            {
                CurrentFontSize = current + 1;
            }
        }
    }

    [RelayCommand]
    private void DecreaseFontSize()
    {
        if (ActiveSheet != null)
        {
            double current = CurrentFontSize;
            if (current > SheetStyleDefaults.MinFontSize)
            {
                CurrentFontSize = current - 1;
            }
        }
    }

    [RelayCommand]
    private void ApplyNumberFormat(string format) =>
        ActiveSheet?.ApplyStyleToSelection(cell => cell.SetNumberFormat(format));

    [RelayCommand]
    private void IncreaseDecimals() => AdjustDecimals(1);

    [RelayCommand]
    private void DecreaseDecimals() => AdjustDecimals(-1);

    private void AdjustDecimals(int delta) =>
        ActiveSheet?.ApplyStyleToSelection(cell => cell.AdjustDecimals(delta));

    [RelayCommand]
    private void ToggleBold() => ActiveSheet?.ToggleBold();

    [RelayCommand]
    private void ToggleItalic() => ActiveSheet?.ToggleItalic();

    [RelayCommand]
    private void ApplyTextColor(string? colorHex)
    {
        if (colorHex != null)
        {
            CurrentTextColor = colorHex;
        }

        ActiveSheet?.ApplyStyleToSelection(cell =>
        {
            cell.SetTextColor(CurrentTextColor);
        });
    }

    [RelayCommand]
    private void ResetTextColor()
    {
        CurrentTextColor = SheetStyleDefaults.TextColor;
        ActiveSheet?.ApplyStyleToSelection(cell =>
        {
            cell.SetTextColor(SheetStyleDefaults.TextColor);
        });
    }

    [RelayCommand]
    private void ApplyFillColor(string? colorHex)
    {
        if (colorHex != null)
        {
            CurrentFillColor = colorHex;
        }

        ActiveSheet?.ApplyStyleToSelection(cell =>
        {
            cell.SetBackgroundColor(CurrentFillColor);
        });
    }

    [RelayCommand]
    private void ResetFillColor()
    {
        CurrentFillColor = SheetStyleDefaults.BackgroundColor;
        ActiveSheet?.ApplyStyleToSelection(cell =>
        {
            cell.SetBackgroundColor(SheetStyleDefaults.BackgroundColor);
        });
    }

    [RelayCommand]
    private void ApplyBorder(string type)
    {
        ActiveSheet?.ApplyBorderSelection(type);
    }

    [RelayCommand]
    private void SetAlignment(string alignmentStr)
    {
        if (Enum.TryParse<HorizontalAlignment>(alignmentStr, true, out var align))
        {
            ActiveSheet?.ApplyStyleToSelection(cell =>
            {
                cell.CellAlignment = align;
            });
        }
    }

    [RelayCommand]
    public void SaveCurrentSheet()
    {
        if ((WorkbookFilePath ?? ActiveSheet?.FilePath) is { Length: > 0 } path)
        {
            SaveData(path);
        }
    }

    public void SaveData(string path)
    {
        if (Sheets.Count == 0) return;
        _fileService.SaveWorkbook(path, Sheets.Select(sheet => (
            sheet.Name, sheet.Worksheet.Cells,
            Enumerable.Range(0, sheet.Rows.Count).ToDictionary(i => i, i => sheet.Rows[i].Height),
            Enumerable.Range(0, sheet.ColumnHeaders.Count).ToDictionary(i => i, i => sheet.ColumnHeaders[i].Width))));

        WorkbookFilePath = path;
        _structureChanged = false;
        foreach (var sheet in Sheets)
        {
            sheet.FilePath = path;
            sheet.HasUnsavedChanges = false;
        }
    }

    public void SaveSheet(SheetViewModel sheet, string path)
    {
        if (!Sheets.Contains(sheet)) throw new ArgumentException("This sheet is no longer open.");
        SaveData(path);
    }

    public void LoadData(string path)
    {
        var data = _fileService.LoadWorkbook(path);
        if (data.Sheets.Count == 0) throw new InvalidDataException("Empty workbook.");

        // Validate the combined grid before constructing any cell controls or replacing the current tabs.
        var workbook = new Workbook();
        long remaining = MaxLoadedCells;
        foreach (var dto in data.Sheets)
        {
            dto.Cells.RemoveAll(cell => cell.Row < 0 || cell.Col < 0);
            var (rows, cols) = GridSize(dto);
            if (rows > remaining / cols)
            {
                throw new SheetTooLargeException(
                    $"This workbook is too large to open. MySheets can open up to {MaxLoadedCells:N0} cells across all sheets. " +
                    "Clear any content or formatting far from your data, then try again.");
            }
            remaining -= rows * cols;
            string? name = dto.SheetName;
            if (name == null && data.Sheets.Count == 1)
            {
                string fileName = Path.GetFileNameWithoutExtension(path);
                if (Workbook.IsValidSheetName(fileName)) name = fileName;
            }
            workbook.AddSheet(name);
        }

        var loaded = workbook.Sheets.Zip(data.Sheets, (worksheet, dto) => LoadSheet(worksheet, dto, path)).ToList();
        ActiveSheet = null;
        Sheets.Clear();
        Workbook = workbook;
        foreach (var sheet in loaded) Sheets.Add(sheet);
        ActiveSheet = Sheets[^1];
        WorkbookFilePath = path;
        _structureChanged = false;
    }

    private static (long Rows, long Cols) GridSize(SheetDto dto)
    {
        int lastRow = dto.Cells.Select(cell => cell.Row).Concat(dto.RowHeights.Keys).DefaultIfEmpty(-1).Max();
        int lastCol = dto.Cells.Select(cell => cell.Col).Concat(dto.ColumnWidths.Keys).DefaultIfEmpty(-1).Max();
        return (Math.Max(lastRow + 1L, SheetViewModel.DefaultRows), Math.Max(lastCol + 1L, SheetViewModel.DefaultColumns));
    }

    private static SheetViewModel LoadSheet(Worksheet worksheet, SheetDto sheetDto, string path)
    {
        var newSheet = new SheetViewModel(worksheet);
        var (rows, cols) = GridSize(sheetDto);
        newSheet.EnsureGridSize((int)rows, (int)cols);

        foreach (var cellDto in sheetDto.Cells)
        {
            var cell = newSheet.Worksheet.GetCell(cellDto.Row, cellDto.Col);

            newSheet.Worksheet.SetCell(cellDto.Row, cellDto.Col, cellDto.Expression ?? string.Empty);

            if (cellDto.NumberFormat is { Length: > 0 } format)
            {
                cell.NumberFormat = format;
            }
            cell.FontSize = SheetStyleDefaults.NormalizeFontSize(cellDto.FontSize);
            cell.IsBold = cellDto.IsBold;
            cell.IsItalic = cellDto.IsItalic;
            cell.TextColor = cellDto.TextColor ?? SheetStyleDefaults.TextColor;
            cell.BackgroundColor = cellDto.BackgroundColor ?? SheetStyleDefaults.BackgroundColor;
            cell.BorderThickness = cellDto.BorderThickness ?? SheetStyleDefaults.BorderThickness;
            cell.TextAlignment = cellDto.TextAlignment ?? "Left";

            var cellVm = newSheet.Rows[cellDto.Row].Cells[cellDto.Col];
            cellVm.Refresh();
        }

        foreach (var kvp in sheetDto.RowHeights)
        {
            if (kvp.Key >= 0 && double.IsFinite(kvp.Value) && kvp.Value > 0)
            {
                newSheet.Rows[kvp.Key].Height = kvp.Value;
                newSheet.Rows[kvp.Key].IsHeightManual = true;
            }
        }

        foreach (var kvp in sheetDto.ColumnWidths)
        {
            if (kvp.Key >= 0 && double.IsFinite(kvp.Value) && kvp.Value > 0)
            {
                newSheet.ColumnHeaders[kvp.Key].Width = kvp.Value;
            }
        }

        newSheet.FilePath = path;
        newSheet.HasUnsavedChanges = false;
        return newSheet;
    }
}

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
    private int _untitledCount = 1;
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
        var newSheet = new SheetViewModel($"Sheet{_untitledCount++}");
        Sheets.Add(newSheet);
        ActiveSheet = newSheet;
    }

    [RelayCommand]
    public async Task CloseSheetAsync(SheetViewModel sheet)
    {
        var previousSheet = ActiveSheet;
        if (sheet == null || !await ConfirmCloseAsync([sheet]))
        {
            return;
        }

        RemoveSheet(sheet);
        if (previousSheet != null && Sheets.Contains(previousSheet))
        {
            ActiveSheet = previousSheet;
        }
    }

    /// <summary>Asks about every sheet with unsaved changes. Returns false if any of them must stay open.</summary>
    public Task<bool> ConfirmCloseAllAsync() => ConfirmCloseAsync(Sheets.ToList());

    private async Task<bool> ConfirmCloseAsync(IReadOnlyCollection<SheetViewModel> sheets)
    {
        if (_isConfirmingClose)
        {
            return false;
        }

        _isConfirmingClose = true;
        try
        {
            foreach (var sheet in sheets.Where(sheet => sheet.HasUnsavedChanges))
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
                var path = string.IsNullOrEmpty(sheet.FilePath) ? await Dialogs.PickSavePathAsync(sheet) : sheet.FilePath;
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

        Sheets.Remove(sheet);

        if (Sheets.Count == 0)
        {
            ActiveSheet = null;
        }
        else if (wasActive)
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
        ActiveSheet?.ApplyStyleToSelection(cell =>
            cell.SetNumberFormat(CellNumberFormatter.AdjustDecimals(cell.NumberFormat, delta)));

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
        if (ActiveSheet != null && !string.IsNullOrEmpty(ActiveSheet.FilePath))
        {
            SaveData(ActiveSheet.FilePath);
        }
    }

    public void SaveData(string path)
    {
        if (ActiveSheet != null)
        {
            SaveSheet(ActiveSheet, path);
        }
    }

    public void SaveSheet(SheetViewModel sheet, string path)
    {
        var rowHeights = new Dictionary<int, double>();
        for (int i = 0; i < sheet.Rows.Count; i++)
        {
            rowHeights[i] = sheet.Rows[i].Height;
        }

        var colWidths = new Dictionary<int, double>();
        for (int i = 0; i < sheet.ColumnHeaders.Count; i++)
        {
            colWidths[i] = sheet.ColumnHeaders[i].Width;
        }

        // The worksheet name only identifies a sheet within the file it was loaded from.
        var worksheetName = IsSameFile(path, sheet.FilePath) ? sheet.WorksheetName : null;
        sheet.WorksheetName = _fileService.Save(path, sheet.Worksheet.Cells, rowHeights, colWidths, worksheetName);

        sheet.FilePath = path;
        sheet.Name = System.IO.Path.GetFileNameWithoutExtension(path);
        sheet.HasUnsavedChanges = false;
    }

    private static bool IsSameFile(string path, string? other) =>
        other != null && string.Equals(
            System.IO.Path.GetFullPath(path),
            System.IO.Path.GetFullPath(other),
            OperatingSystem.IsLinux() ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);

    public void LoadData(string path)
    {
        var sheetDto = _fileService.Load(path);

        var fileName = System.IO.Path.GetFileNameWithoutExtension(path);
        var newSheet = new SheetViewModel(fileName);

        var cells = sheetDto.Cells.Where(cell => cell.Row >= 0 && cell.Col >= 0).ToList();
        int lastRow = cells.Select(cell => cell.Row).Concat(sheetDto.RowHeights.Keys).DefaultIfEmpty(-1).Max();
        int lastCol = cells.Select(cell => cell.Col).Concat(sheetDto.ColumnWidths.Keys).DefaultIfEmpty(-1).Max();
        EnsureLoadable(Math.Max(lastRow + 1L, newSheet.Rows.Count), Math.Max(lastCol + 1L, newSheet.ColumnHeaders.Count));
        newSheet.EnsureGridSize(lastRow + 1, lastCol + 1);

        foreach (var cellDto in cells)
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
        newSheet.WorksheetName = sheetDto.SheetName;
        newSheet.HasUnsavedChanges = false;
        Sheets.Add(newSheet);
        ActiveSheet = newSheet;
    }

    private static void EnsureLoadable(long rows, long cols)
    {
        // Dividing keeps the check safe for coordinates whose product would overflow.
        if (rows > MaxLoadedCells / cols)
        {
            throw new SheetTooLargeException(
                $"This sheet is too large to open. Its data and formatting span {rows:N0} rows × {cols:N0} columns, " +
                $"and MySheets can open up to {MaxLoadedCells:N0} cells. " +
                "Clear any content or formatting far from your data, then try again.");
        }
    }
}

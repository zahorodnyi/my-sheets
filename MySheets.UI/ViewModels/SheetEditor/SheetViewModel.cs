using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

public partial class SheetViewModel : ObservableObject
{
    internal const int DefaultRows = 50;
    internal const int DefaultColumns = 25;
    private const double DefaultRowHeight = 25;
    private const double RowHeightPerFontSize = 1.4;

    internal SelectionRange Selection => SelectionRange.Between(_anchorRow, _anchorCol, _currentRow, _currentCol);
    internal (int Row, int Col) SelectionEnd => (_currentRow, _currentCol);

    public Worksheet Worksheet { get; }
    public UndoRedoManager History { get; }

    public event Action? BordersChanged;

    internal void NotifyBordersChanged() => BordersChanged?.Invoke();

    internal event EventHandler? SelectionGeometryUpdated;

    private int _anchorRow;
    private int _anchorCol;
    private int _currentRow;
    private int _currentCol;

    public string Name => Worksheet.Name;
    internal void NotifyNameChanged() => OnPropertyChanged(nameof(Name));
    [ObservableProperty] private string? _filePath;
    [ObservableProperty] private bool _hasUnsavedChanges;

    [ObservableProperty] private double _selectionX;
    [ObservableProperty] private double _selectionY;
    [ObservableProperty] private double _selectionWidth;
    [ObservableProperty] private double _selectionHeight;
    [ObservableProperty] private bool _isSelectionVisible;

    [ObservableProperty] private double _refSelectionX;
    [ObservableProperty] private double _refSelectionY;
    [ObservableProperty] private double _refSelectionWidth;
    [ObservableProperty] private double _refSelectionHeight;
    [ObservableProperty] private bool _isRefSelectionVisible;

    [ObservableProperty] private CellViewModel? _selectedCell;
    [ObservableProperty] private string _currentAddress = "A1";

    private RowViewModel? _activeRowHeader;
    private ColumnViewModel? _activeColHeader;

    public ObservableCollection<ColumnViewModel> ColumnHeaders { get; }
    public ObservableCollection<RowViewModel> Rows { get; }

    public SheetViewModel(string name) : this(new Workbook().AddSheet(name)) { }

    internal SheetViewModel(Worksheet worksheet)
    {
        Worksheet = worksheet;
        History = new UndoRedoManager(100);

        ColumnHeaders = new ObservableCollection<ColumnViewModel>();
        Rows = new ObservableCollection<RowViewModel>();

        EnsureGridSize(DefaultRows, DefaultColumns);

        Worksheet.CellStateChanged += OnCellStateChanged;
        History.StateChanged += (s, e) =>
        {
            UndoCommand.NotifyCanExecuteChanged();
            RedoCommand.NotifyCanExecuteChanged();
            // Recorded edits, undo and redo can all change row heights.
            UpdateSelectionGeometry();
            // Raised for every recorded cell or style edit, and for undo and redo.
            HasUnsavedChanges = true;
        };
        HasUnsavedChanges = false;
    }

    [RelayCommand(CanExecute = nameof(CanUndo))]
    public void Undo() => History.Undo();

    [RelayCommand(CanExecute = nameof(CanRedo))]
    public void Redo() => History.Redo();

    private bool CanUndo() => History.CanUndo;
    private bool CanRedo() => History.CanRedo;

    private void OnSizeChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName is nameof(RowViewModel.Height) or nameof(ColumnViewModel.Width))
        {
            HasUnsavedChanges = true;
            UpdateSelectionGeometry();
        }
    }

    private void OnCellStateChanged(int row, int col)
    {
        if (IsInGrid(row, col))
        {
            var vm = Rows[row].Cells[col];
            vm.Refresh();
        }
    }

    public void EnsureGridSize(int minRows, int minCols)
    {
        while (ColumnHeaders.Count < minCols)
        {
            AddColumn();
        }
        while (Rows.Count < minRows)
        {
            AddRow();
        }
    }

    private bool IsInGrid(int row, int col) =>
        row >= 0 && row < Rows.Count && col >= 0 && col < ColumnHeaders.Count;

    private void RestoreSelection()
    {
        HideRefSelection();
        if (Rows.Count == 0 || ColumnHeaders.Count == 0)
        {
            ClearActiveHeaders();
            SelectedCell = null;
            _anchorRow = _currentRow = _anchorCol = _currentCol = 0;
            SelectionX = SelectionY = SelectionWidth = SelectionHeight = 0;
            IsSelectionVisible = false;
            CurrentAddress = string.Empty;
            return;
        }
        if (SelectedCell == null)
        {
            return;
        }

        int endRow = Math.Min(_currentRow, Rows.Count - 1);
        int endCol = Math.Min(_currentCol, ColumnHeaders.Count - 1);
        StartSelection(Math.Min(_anchorRow, Rows.Count - 1), Math.Min(_anchorCol, ColumnHeaders.Count - 1));
        UpdateSelection(endRow, endCol);
    }

    private void ClearActiveHeaders()
    {
        if (_activeRowHeader != null)
        {
            _activeRowHeader.IsActive = false;
        }
        if (_activeColHeader != null)
        {
            _activeColHeader.IsActive = false;
        }
        _activeRowHeader = null;
        _activeColHeader = null;
    }

    public void StartSelection(int row, int col)
    {
        if (!IsInGrid(row, col))
        {
            return;
        }
        ClearActiveHeaders();
        _anchorRow = row;
        _anchorCol = col;
        SelectedCell = Rows[row].Cells[col];
        _activeRowHeader = Rows[row];
        _activeColHeader = ColumnHeaders[col];
        _activeRowHeader.IsActive = true;
        _activeColHeader.IsActive = true;
        IsSelectionVisible = true;
        UpdateSelection(row, col);
    }

    public void UpdateSelection(int row, int col)
    {
        if (!IsInGrid(row, col))
        {
            return;
        }
        _currentRow = row;
        _currentCol = col;
        UpdateSelectionGeometry();
        UpdateAddressText();
    }

    internal void ToggleBold() => ApplyToSelection(cell => cell.IsBold = !cell.IsBold);
    internal void ToggleItalic() => ApplyToSelection(cell => cell.IsItalic = !cell.IsItalic);

    public void ApplyStyleToSelection(Action<CellViewModel> applyAction) => ApplyToSelection(applyAction);

    private void ApplyToSelection(Action<CellViewModel> apply)
    {
        if (!IsInGrid(_anchorRow, _anchorCol))
        {
            return;
        }
        var range = Selection;
        History.StartGroup();
        try
        {
            for (int r = range.StartRow; r <= range.EndRow; r++)
            {
                for (int c = range.StartCol; c <= range.EndCol; c++)
                {
                    apply(Rows[r].Cells[c]);
                }
            }
        }
        finally
        {
            History.EndGroup();
        }
    }

    public void SetFontSizeForSelection(double newSize)
    {
        var range = Selection;
        ApplyToSelection(cell =>
        {
            cell.FontSize = newSize;
            if (cell.Col == range.EndCol)
            {
                FitRowHeight(Rows[cell.Row], newSize);
            }
        });
    }

    // Paste and fill fit each affected row once, after all its cells have their new styles.
    internal void ApplyCells(SelectionRange range, Action<CellViewModel> apply)
    {
        for (int r = range.StartRow; r <= range.EndRow; r++)
        {
            var row = Rows[r];
            double maxSize = 0;
            for (int c = range.StartCol; c <= range.EndCol; c++)
            {
                apply(row.Cells[c]);
                maxSize = Math.Max(maxSize, row.Cells[c].FontSize);
            }
            FitRowHeight(row, maxSize);
        }
    }

    private void FitRowHeight(RowViewModel row, double newSize)
    {
        double oldHeight = row.Height;
        double newHeight = row.IsHeightManual
            ? Math.Max(oldHeight, newSize * RowHeightPerFontSize)
            : Math.Max(DefaultRowHeight, row.Cells.Max(cell => cell.FontSize) * RowHeightPerFontSize);
        if (newHeight == oldHeight)
        {
            return;
        }

        History.Execute(new CellStyleAction<double>(oldHeight, newHeight, height =>
        {
            // Dragging a row header is not recorded, so keep a height the user set after this edit.
            double replacedHeight = height == newHeight ? oldHeight : newHeight;
            if (row.Height == replacedHeight)
            {
                row.Height = height;
            }
        }));
        row.Height = newHeight;
    }

    public void ApplyBorderSelection(string mode)
    {
        var range = Selection;
        ApplyToSelection(cell =>
        {
            if (mode == "None")
            {
                cell.SetBorder(SheetStyleDefaults.BorderThickness);
                return;
            }

            bool left = cell.Col == range.StartCol;
            bool top = cell.Row == range.StartRow;
            bool right = cell.Col == range.EndCol;
            bool bottom = cell.Row == range.EndRow;
            if (mode == "Outside")
            {
                if (!(left || top || right || bottom))
                {
                    return;
                }
                var border = cell.BorderThickness;
                left |= border.Left > 0;
                top |= border.Top > 0;
                right |= border.Right > 0;
                bottom |= border.Bottom > 0;
            }
            else if (mode == "All")
            {
                right = bottom = true;
            }
            else
            {
                return;
            }

            // Core reserves the unspaced "0,0,1,1" for default gridlines.
            cell.SetBorder(string.Create(CultureInfo.InvariantCulture,
                $"{(left ? 1 : 0)}, {(top ? 1 : 0)}, {(right ? 1 : 0)}, {(bottom ? 1 : 0)}"));
        });
    }

    public void ClearSelectionContent() => ApplyToSelection(cell => cell.Expression = string.Empty);

    private void UpdateAddressText()
    {
        var (r1, r2, c1, c2) = Selection;
        string first = $"{CellReferenceUtility.GetColumnName(c1)}{r1 + 1}";
        CurrentAddress = r1 == r2 && c1 == c2 ? first : $"{first}:{CellReferenceUtility.GetColumnName(c2)}{r2 + 1}";
    }

    internal void UpdateSelectionGeometry()
    {
        if (!IsSelectionVisible)
        {
            return;
        }
        (SelectionX, SelectionY, SelectionWidth, SelectionHeight) = GetGeometry(Selection);
        SelectionGeometryUpdated?.Invoke(this, EventArgs.Empty);
    }

    internal (double X, double Y, double Width, double Height) GetGeometry(SelectionRange range)
    {
        var (startR, endR, startC, endC) = range;
        double x = 0;
        double y = 0;
        double w = 0;
        double h = 0;

        for (int c = 0; c < startC; c++)
        {
            x += ColumnHeaders[c].Width;
        }
        for (int r = 0; r < startR; r++)
        {
            y += Rows[r].Height;
        }
        for (int c = startC; c <= endC; c++)
        {
            w += ColumnHeaders[c].Width;
        }
        for (int r = startR; r <= endR; r++)
        {
            h += Rows[r].Height;
        }

        return (x, y, w, h);
    }

    public void ShowRefSelection(int row, int col, int endRow = -1, int endCol = -1)
    {
        if (endRow == -1)
        {
            endRow = row;
        }
        if (endCol == -1)
        {
            endCol = col;
        }
        if (!IsInGrid(row, col) || !IsInGrid(endRow, endCol))
        {
            return;
        }
        (RefSelectionX, RefSelectionY, RefSelectionWidth, RefSelectionHeight) =
            GetGeometry(SelectionRange.Between(row, col, endRow, endCol));
        IsRefSelectionVisible = true;
    }

    public void HideRefSelection()
    {
        IsRefSelectionVisible = false;
    }

    [RelayCommand]
    public void AddRow()
    {
        int rowIndex = Rows.Count;
        var rowCells = new List<CellViewModel>();
        for (int c = 0; c < ColumnHeaders.Count; c++)
        {
            var cellModel = Worksheet.GetCell(rowIndex, c);
            rowCells.Add(new CellViewModel(cellModel, Worksheet, ColumnHeaders[c], this));
        }
        var newRow = new RowViewModel(rowCells, rowIndex + 1);
        newRow.PropertyChanged += OnSizeChanged;
        Rows.Add(newRow);
        HasUnsavedChanges = true;
    }

    [RelayCommand]
    public void RemoveRow()
    {
        if (Rows.Count == 0)
        {
            return;
        }
        Rows.RemoveAt(Rows.Count - 1);
        Worksheet.RemoveRow(Rows.Count);
        HasUnsavedChanges = true;
        RestoreSelection();
    }

    [RelayCommand]
    public void AddColumn()
    {
        int colIndex = ColumnHeaders.Count;
        var newColumn = new ColumnViewModel(CellReferenceUtility.GetColumnName(colIndex));
        newColumn.PropertyChanged += OnSizeChanged;
        ColumnHeaders.Add(newColumn);
        for (int r = 0; r < Rows.Count; r++)
        {
            var cellModel = Worksheet.GetCell(r, colIndex);
            Rows[r].Cells.Add(new CellViewModel(cellModel, Worksheet, newColumn, this));
        }
        HasUnsavedChanges = true;
    }

    [RelayCommand]
    public void RemoveColumn()
    {
        if (ColumnHeaders.Count > 0)
        {
            int lastColIndex = ColumnHeaders.Count - 1;
            ColumnHeaders.RemoveAt(lastColIndex);
            foreach (var row in Rows)
            {
                if (row.Cells.Count > 0)
                {
                    row.Cells.RemoveAt(row.Cells.Count - 1);
                }
            }
            Worksheet.RemoveColumn(lastColIndex);
            HasUnsavedChanges = true;
            RestoreSelection();
        }
    }

    public bool ValidateFormula(string formula)
    {
        return Worksheet.IsFormulaValid(formula);
    }

    private bool HasSelection => SelectedCell != null && IsInGrid(_anchorRow, _anchorCol);

    public string CopySelection() => HasSelection ? SheetClipboard.Copy(this, Selection) : string.Empty;

    public string CutSelection()
    {
        if (!HasSelection) return string.Empty;
        string text = SheetClipboard.Copy(this, Selection, cut: true);
        var empty = new CellSnapshot();
        History.StartGroup();
        try
        {
            ApplyCells(Selection, cell => empty.Apply(cell, string.Empty));
        }
        finally
        {
            History.EndGroup();
        }
        return text;
    }

    public void PasteData(string text)
    {
        if (text == null || !HasSelection)
        {
            return;
        }
        History.StartGroup();
        try
        {
            SheetClipboard.Paste(this, text, _anchorRow, _anchorCol);
        }
        finally
        {
            History.EndGroup();
        }
    }
}

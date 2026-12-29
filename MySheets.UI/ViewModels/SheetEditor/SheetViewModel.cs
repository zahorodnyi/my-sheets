using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using Avalonia;
using Avalonia.Layout;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.UI.ViewModels.SheetEditor;

public partial class SheetViewModel : ObservableObject {
    internal const int DefaultRows = 50;
    internal const int DefaultColumns = 25;

    private double _layoutScale = 1;

    [ObservableProperty] private bool _hasUnsavedChanges;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasSelection))]
    private CellViewModel? _selectedCell;

    [ObservableProperty] private string _currentAddress = "A1";
    [ObservableProperty] private Rect _activeCellBounds;
    [ObservableProperty] private Rect _selectionBounds;
    [ObservableProperty] private Rect _refSelectionBounds;
    [ObservableProperty] private bool _isRefSelectionVisible;

    public Worksheet Worksheet { get; }
    public string Name => Worksheet.Name;
    public UndoRedoManager History { get; } = new(100);
    public ObservableCollection<ColumnViewModel> ColumnHeaders { get; } = [];
    public ObservableCollection<RowViewModel> Rows { get; } = [];

    /// <summary>Raised when borders, sizes, rows or columns change.</summary>
    public event Action? GridChanged;

    public SheetViewModel(string name) : this(new Workbook().AddSheet(name)) { }

    internal SheetViewModel(Worksheet worksheet) {
        Worksheet = worksheet;
        EnsureGridSize(DefaultRows, DefaultColumns);
        HasUnsavedChanges = false;

        Worksheet.CellStateChanged += (row, col) => {
            if (IsInGrid(row, col)) Rows[row].Cells[col].Refresh();
        };
        History.StateChanged += (_, _) => {
            UndoCommand.NotifyCanExecuteChanged();
            RedoCommand.NotifyCanExecuteChanged();
            HasUnsavedChanges = true;
        };
    }

    internal void NotifyNameChanged() => OnPropertyChanged(nameof(Name));

    [RelayCommand(CanExecute = nameof(CanUndo))]
    public void Undo() => History.Undo();

    [RelayCommand(CanExecute = nameof(CanRedo))]
    public void Redo() => History.Redo();

    private bool CanUndo() => History.CanUndo;
    private bool CanRedo() => History.CanRedo;

    public void EnsureGridSize(int minRows, int minCols) {
        while (ColumnHeaders.Count < minCols) AddColumn();
        while (Rows.Count < minRows) AddRow();
    }

    [RelayCommand]
    public void AddRow() {
        int index = Rows.Count;
        var cells = ColumnHeaders.Select((column, col) => new CellViewModel(Worksheet.GetCell(index, col), column, this));
        var row = new RowViewModel(cells, index + 1);
        row.PropertyChanged += OnSizeChanged;
        Rows.Add(row);
        NotifyGridChanged();
    }

    [RelayCommand]
    public void RemoveRow() {
        if (Rows.Count == 0) return;
        Rows.RemoveAt(Rows.Count - 1);
        Worksheet.RemoveRow(Rows.Count);
        NotifyGridChanged();
        RestoreSelection();
    }

    [RelayCommand]
    public void AddColumn() {
        int index = ColumnHeaders.Count;
        var column = new ColumnViewModel(CellReferenceUtility.GetColumnName(index));
        column.PropertyChanged += OnSizeChanged;
        ColumnHeaders.Add(column);
        for (int row = 0; row < Rows.Count; row++) {
            Rows[row].Cells.Add(new CellViewModel(Worksheet.GetCell(row, index), column, this));
        }
        NotifyGridChanged();
    }

    [RelayCommand]
    public void RemoveColumn() {
        if (ColumnHeaders.Count == 0) return;
        ColumnHeaders.RemoveAt(ColumnHeaders.Count - 1);
        foreach (var row in Rows) row.Cells.RemoveAt(ColumnHeaders.Count);
        Worksheet.RemoveColumn(ColumnHeaders.Count);
        NotifyGridChanged();
        RestoreSelection();
    }

    internal void NotifyGridChanged() {
        HasUnsavedChanges = true;
        GridChanged?.Invoke();
    }

    private void OnSizeChanged(object? sender, PropertyChangedEventArgs e) {
        if (e.PropertyName is nameof(RowViewModel.Height) or nameof(ColumnViewModel.Width)) {
            NotifyGridChanged();
            UpdateSelectionBounds();
        }
    }

    private bool IsInGrid(int row, int col) =>
        row >= 0 && row < Rows.Count && col >= 0 && col < ColumnHeaders.Count;

    internal bool Contains(CellViewModel cell) => IsInGrid(cell.Row, cell.Col) && Rows[cell.Row].Cells[cell.Col] == cell;

    internal double LayoutScale {
        get => _layoutScale;
        set {
            _layoutScale = value;
            GridChanged?.Invoke();
            UpdateSelectionBounds();
            HideRefSelection();
        }
    }

    // Avalonia rounds every row and column up to whole device pixels.
    internal IEnumerable<double> RowHeights =>
        Rows.Select(row => LayoutHelper.RoundLayoutValueUp(row.Height, LayoutScale));

    internal IEnumerable<double> ColumnWidths =>
        ColumnHeaders.Select(column => LayoutHelper.RoundLayoutValueUp(column.Width, LayoutScale));

    internal Rect GetBounds(SelectionRange range) => new(
        ColumnWidths.Take(range.StartCol).Sum(), RowHeights.Take(range.StartRow).Sum(),
        ColumnWidths.Take(range.Cols).Sum(), RowHeights.Take(range.Rows).Sum());

    internal SelectionRange Selection => SelectedCell is { } anchor
        ? SelectionRange.Between(anchor.Row, anchor.Col, SelectionEnd.Row, SelectionEnd.Col) : default;

    internal (int Row, int Col) SelectionEnd { get; private set; }

    public bool HasSelection => SelectedCell != null;

    public void StartSelection(int row, int col) {
        if (!IsInGrid(row, col)) return;
        SelectedCell = Rows[row].Cells[col];
        UpdateSelection(row, col);
    }

    public void UpdateSelection(int row, int col) {
        if (!IsInGrid(row, col)) return;
        SelectionEnd = (row, col);
        CurrentAddress = Selection.Address;
        UpdateSelectionBounds();
    }

    internal void Select(SelectionRange range) {
        StartSelection(range.StartRow, range.StartCol);
        UpdateSelection(range.EndRow, range.EndCol);
    }

    private void RestoreSelection() {
        HideRefSelection();
        if (Rows.Count == 0 || ColumnHeaders.Count == 0) {
            SelectedCell = null;
            SelectionEnd = default;
            CurrentAddress = string.Empty;
        }
        else if (SelectedCell is { } anchor) {
            var (endRow, endCol) = SelectionEnd;
            StartSelection(Math.Min(anchor.Row, Rows.Count - 1), Math.Min(anchor.Col, ColumnHeaders.Count - 1));
            UpdateSelection(Math.Min(endRow, Rows.Count - 1), Math.Min(endCol, ColumnHeaders.Count - 1));
        }
    }

    private void UpdateSelectionBounds() {
        if (SelectedCell is not { } cell) return;
        ActiveCellBounds = GetBounds(new SelectionRange(cell.Row, cell.Row, cell.Col, cell.Col));
        SelectionBounds = SelectionEnd == (cell.Row, cell.Col) ? ActiveCellBounds : GetBounds(Selection);
    }

    partial void OnSelectedCellChanged(CellViewModel? oldValue, CellViewModel? newValue) {
        SetHeadersActive(oldValue, false);
        SetHeadersActive(newValue, true);
    }

    private void SetHeadersActive(CellViewModel? cell, bool isActive) {
        if (cell == null) return;
        cell.Column.IsActive = isActive;
        if (cell.Row < Rows.Count) Rows[cell.Row].IsActive = isActive;
    }

    internal void ShowRefSelection(SelectionRange range) {
        RefSelectionBounds = GetBounds(range);
        IsRefSelectionVisible = true;
    }

    internal void HideRefSelection() => IsRefSelectionVisible = false;

    public void ApplyToSelection(Action<CellViewModel> apply) {
        if (!HasSelection) return;
        var range = Selection;
        History.Group(() => {
            foreach (var row in Rows.Take(range.Rows)) {
                foreach (var cell in row.Cells.Take(range.Cols)) apply(cell);
            }
        });
    }

    [RelayCommand]
    internal void ToggleBold() => ApplyToSelection(cell => cell.IsBold = !cell.IsBold);

    [RelayCommand]
    internal void ToggleItalic() => ApplyToSelection(cell => cell.IsItalic = !cell.IsItalic);

    public void ClearSelectionContent() => ApplyToSelection(cell => cell.Expression = string.Empty);

    [RelayCommand]
    public void ApplyBorderSelection(string mode) {
        var range = Selection;
        ApplyToSelection(cell => {
            if (mode == "None") {
                cell.SetBorder(CellDefaults.BorderThickness);
                return;
            }

            bool left = cell.Col == range.StartCol;
            bool top = cell.Row == range.StartRow;
            bool right = cell.Col == range.EndCol;
            bool bottom = cell.Row == range.EndRow;
            if (mode == "All") {
                right = bottom = true;
            }
            else if (left || top || right || bottom) {
                var border = cell.BorderThickness;
                left |= border.Left > 0;
                top |= border.Top > 0;
                right |= border.Right > 0;
                bottom |= border.Bottom > 0;
            }
            else {
                return;
            }

            // Core reserves the unspaced "0,0,1,1" for default gridlines.
            cell.SetBorder($"{(left ? 1 : 0)}, {(top ? 1 : 0)}, {(right ? 1 : 0)}, {(bottom ? 1 : 0)}");
        });
    }

    public void SetFontSizeForSelection(double size) {
        if (HasSelection) ApplyAndFitRows(Selection, cell => cell.FontSize = size);
    }

    internal void ApplyAndFitRows(SelectionRange range, Action<CellViewModel> apply) => History.Group(() => {
        foreach (var row in Rows.Take(range.Rows)) {
            var cells = row.Cells.Take(range.Cols);
            foreach (var cell in cells) apply(cell);
            FitRowHeight(row, cells.Max(cell => cell.FontSize));
        }
    });

    private void FitRowHeight(RowViewModel row, double fontSize) {
        double oldHeight = row.Height;
        double newHeight = row.IsHeightManual
            ? Math.Max(oldHeight, fontSize * RowViewModel.HeightPerFontSize)
            : row.AutoHeight;
        if (newHeight == oldHeight) return;

        History.Record(new CellStyleAction<double>(oldHeight, newHeight, height => {
            // Dragging a row header is not recorded, so keep a height the user set after this edit.
            if (row.Height == (height == newHeight ? oldHeight : newHeight)) row.Height = height;
        }));
        row.Height = newHeight;
    }

    public string CopySelection() => HasSelection ? SheetClipboard.Copy(this, Selection) : string.Empty;

    public string CutSelection() {
        if (!HasSelection) return string.Empty;
        string text = SheetClipboard.Copy(this, Selection, cut: true);
        var empty = new CellSnapshot();
        ApplyAndFitRows(Selection, cell => empty.Apply(cell, string.Empty));
        return text;
    }

    public void PasteData(string text) {
        if (HasSelection) SheetClipboard.Paste(this, text, Selection.StartRow, Selection.StartCol);
    }
}

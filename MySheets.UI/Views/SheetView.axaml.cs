using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public partial class SheetView : UserControl {
    private SheetViewModel? _sheet;
    private CellViewModel? _selectedCell;

    private TextBox? _formulaBar;
    private TextBox? _lastFocusedEditor;
    private bool _isCommandModifierActive;

    private bool _isSelecting;
    private (int Row, int Col)? _refAnchor;

    private IPointer? _fillPointer;
    private Point _fillStart;

    private ColumnViewModel? _resizedColumn;
    private RowViewModel? _resizedRow;
    private Point _lastResizePosition;

    // The edited cell is always the selected one.
    private bool IsEditing => FloatingEditor.IsVisible;
    private bool IsFilling => _fillPointer != null;
    private bool IsBlocked => ValidationPopup.IsVisible || IsWindowBlocked;
    private bool IsWindowBlocked => TopLevel.GetTopLevel(this) is MainWindow { IsSheetBlocked: true };

    private TextBox? ActiveEditor => !IsEditing ? null : _formulaBar?.IsFocused == true ? _formulaBar : FloatingEditor;

    public SheetView() {
        InitializeComponent();

        MainScrollViewer.ScrollChanged += (_, _) => {
            ColHeaderScrollViewer.Offset = new Vector(MainScrollViewer.Offset.X, 0);
            RowHeaderScrollViewer.Offset = new Vector(0, MainScrollViewer.Offset.Y);
        };

        CellPanel.AddHandler(PointerPressedEvent, OnCellPanelPointerPressed, RoutingStrategies.Tunnel);
        FillHandle.PointerCaptureLost += (_, _) => CancelFill();
        ValidationPopup.PropertyChanged += OnOverlayPropertyChanged;
        FloatingEditor.PropertyChanged += OnOverlayPropertyChanged;

        FloatingEditor.KeyDown += OnEditorKeyDown;
        FloatingEditor.GotFocus += (_, _) => _lastFocusedEditor = FloatingEditor;
        FloatingEditor.LostFocus += OnEditorLostFocus;
        FloatingEditor.PropertyChanged += OnEditorPropertyChanged;
    }

    private void OnOverlayPropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e) {
        if (e.Property == IsVisibleProperty) UpdateFillHandle();
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e) {
        base.OnAttachedToVisualTree(e);
        DataContextChanged += OnSheetChanged;
        ((TopLevel)e.Root).ScalingChanged += OnScalingChanged;
        _formulaBar = (e.Root as MainWindow)?.FormulaBar;
        if (_formulaBar != null) {
            _formulaBar.KeyDown += OnEditorKeyDown;
            _formulaBar.GotFocus += OnFormulaBarGotFocus;
            _formulaBar.LostFocus += OnEditorLostFocus;
            _formulaBar.PropertyChanged += OnEditorPropertyChanged;
        }
        ObserveSheet(DataContext as SheetViewModel);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e) {
        DataContextChanged -= OnSheetChanged;
        ((TopLevel)e.Root).ScalingChanged -= OnScalingChanged;
        ObserveSheet(null);
        if (_formulaBar != null) {
            _formulaBar.KeyDown -= OnEditorKeyDown;
            _formulaBar.GotFocus -= OnFormulaBarGotFocus;
            _formulaBar.LostFocus -= OnEditorLostFocus;
            _formulaBar.PropertyChanged -= OnEditorPropertyChanged;
        }
        _formulaBar = null;
        base.OnDetachedFromVisualTree(e);
    }

    private void OnSheetChanged(object? sender, EventArgs e) => ObserveSheet(DataContext as SheetViewModel);

    private void OnScalingChanged(object? sender, EventArgs e) => UpdateLayoutScale();

    private void UpdateLayoutScale() {
        if (_sheet != null) _sheet.LayoutScale = TopLevel.GetTopLevel(this)!.RenderScaling;
    }

    private void ObserveSheet(SheetViewModel? sheet) {
        if (_sheet != null) {
            _sheet.PropertyChanged -= OnSheetPropertyChanged;
            _sheet.GridChanged -= BorderLayer.InvalidateVisual;
            _sheet.HideRefSelection();
        }
        _sheet = sheet;
        if (sheet != null) {
            sheet.PropertyChanged += OnSheetPropertyChanged;
            sheet.GridChanged += BorderLayer.InvalidateVisual;
        }
        UpdateLayoutScale();
        OnSelectedCellChanged();
    }

    private void OnSheetPropertyChanged(object? sender, PropertyChangedEventArgs e) {
        if (e.PropertyName == nameof(SheetViewModel.SelectedCell)) OnSelectedCellChanged();
    }

    private void OnSelectedCellChanged() {
        if (_selectedCell != null) _selectedCell.PropertyChanged -= OnCellPropertyChanged;
        _selectedCell = _sheet?.SelectedCell;
        if (_selectedCell != null) _selectedCell.PropertyChanged += OnCellPropertyChanged;

        FloatingEditor.IsVisible = false;
        ValidationPopup.IsVisible = false;
        CancelFill();
        UpdateFillHandle();
        RefreshFormulaBar();
    }

    private void OnCellPropertyChanged(object? sender, PropertyChangedEventArgs e) {
        if (e.PropertyName == nameof(CellViewModel.Expression)) RefreshFormulaBar();
    }

    private void RefreshFormulaBar() {
        if (_formulaBar != null && !IsEditing) _formulaBar.Text = _selectedCell?.Expression ?? string.Empty;
    }

    // TextChanged is raised asynchronously and could copy a stale buffer after the edit has ended.
    private void OnEditorPropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e) {
        if (e.Property == TextBox.TextProperty && IsEditing) {
            _sheet?.HideRefSelection();
            SetEditorText(e.GetNewValue<string?>());
        }
    }

    private void SetEditorText(string? text) {
        FloatingEditor.Text = text;
        if (_formulaBar != null) _formulaBar.Text = text;
    }

    public void StartEditing(string initialText, int caretOffsetFromEnd = 0) {
        if (IsBlocked || _selectedCell == null) return;
        OpenEditor(setFocus: true);
        SetEditorText(initialText);
        FloatingEditor.CaretIndex = initialText.Length - caretOffsetFromEnd;
    }

    private void OpenEditor(bool setFocus) {
        SetEditorText(_selectedCell?.Expression);
        ClearTextHistory(FloatingEditor);
        if (_formulaBar != null) ClearTextHistory(_formulaBar);
        FloatingEditor.IsVisible = true;

        if (setFocus) {
            FloatingEditor.Focus();
            FloatingEditor.CaretIndex = FloatingEditor.Text?.Length ?? 0;
        }
    }

    // Disabling undo drops the text recorded for previously edited cells.
    private static void ClearTextHistory(TextBox editor) {
        editor.IsUndoEnabled = false;
        editor.IsUndoEnabled = true;
    }

    internal bool TryFinishEditing() {
        if (IsBlocked || IsFilling) return false;
        if (!IsEditing) return true;
        if (!TryCommitEditor()) return false;
        Focus();
        return true;
    }

    private bool TryCommitEditor() {
        if (!IsEditing || _sheet == null || _selectedCell == null) {
            RefreshFormulaBar();
            return true;
        }

        string expression = FloatingEditor.Text ?? string.Empty;
        _sheet.HideRefSelection();
        if (!_sheet.Worksheet.IsFormulaValid(expression)) {
            ShowValidationError();
            return false;
        }

        FloatingEditor.IsVisible = false;
        _selectedCell.Expression = expression;
        return true;
    }

    private void CancelEditor() {
        _sheet?.HideRefSelection();
        SetEditorText(_selectedCell?.Expression);
        FloatingEditor.IsVisible = false;
        Focus();
    }

    private void OnFormulaBarGotFocus(object? sender, GotFocusEventArgs e) {
        _lastFocusedEditor = _formulaBar;
        // The error does not cover the formula bar, so clicking the bar goes back to fixing the formula.
        ValidationPopup.IsVisible = false;

        // An edit in progress keeps its buffer when focus moves between the editors.
        if (!IsEditing && _selectedCell != null) OpenEditor(setFocus: false);
    }

    private void OnEditorLostFocus(object? sender, RoutedEventArgs e) {
        if (ValidationPopup.IsVisible) return;

        // IsFocused is not updated yet on the control receiving focus.
        var focused = TopLevel.GetTopLevel(this)?.FocusManager?.GetFocusedElement();
        if (focused != null && (focused == FloatingEditor || focused == _formulaBar)) return;

        // The editor's own cut/copy/paste menu takes focus while the edit is still in progress.
        if (sender is TextBox { ContextFlyout.IsOpen: true }) return;

        TryCommitEditor();
    }

    private void OnEditorKeyDown(object? sender, KeyEventArgs e) {
        if (IsBlocked) return;

        bool tab = e.Key == Key.Tab && e.KeyModifiers is KeyModifiers.None or KeyModifiers.Shift;
        if (e.Key == Key.Enter || tab) {
            e.Handled = true;
            if (!TryCommitEditor()) return;
            Focus();
            if (_sheet is not { HasSelection: true } sheet) return;
            if (tab) MoveSelection(sheet, 0, e.KeyModifiers == KeyModifiers.Shift ? -1 : 1);
            else MoveSelection(sheet, 1, 0);
        }
        else if (e.Key == Key.Escape) {
            CancelEditor();
            e.Handled = true;
        }
    }

    private void ShowValidationError() {
        ValidationPopup.IsVisible = true;

        // The error can be raised by a focus change that is still in progress and would override a direct call.
        Dispatcher.UIThread.Post(() => {
            if (ValidationPopup.IsVisible) ValidationOkButton.Focus();
        });
    }

    private void OnValidationOkClick(object? sender, RoutedEventArgs e) => DismissValidationError();

    private void DismissValidationError() {
        ValidationPopup.IsVisible = false;
        (_lastFocusedEditor ?? FloatingEditor).Focus();
    }

    // Windows reports AltGr, which types characters such as €, as Ctrl+Alt.
    private static bool HasCommandModifier(KeyModifiers modifiers) =>
        (modifiers & (KeyModifiers.Control | KeyModifiers.Meta)) != 0 && !modifiers.HasFlag(KeyModifiers.Alt);

    protected override void OnKeyUp(KeyEventArgs e) {
        base.OnKeyUp(e);
        _isCommandModifierActive = HasCommandModifier(e.KeyModifiers);
    }

    protected override void OnTextInput(TextInputEventArgs e) {
        base.OnTextInput(e);
        if (_isCommandModifierActive) e.Handled = true;
        else if (!IsFilling && !string.IsNullOrEmpty(e.Text)) StartEditing(e.Text);
    }

    protected override void OnKeyDown(KeyEventArgs e) {
        base.OnKeyDown(e);
        if (IsWindowBlocked) return;
        if (IsFilling) {
            if (e.Key == Key.Escape) {
                CancelFill();
                e.Handled = true;
            }
            return;
        }
        if (ValidationPopup.IsVisible) {
            if (e.Key is Key.Escape or Key.Enter) DismissValidationError();
            e.Handled = e.Key is Key.Escape or Key.Enter or Key.Tab;
            return;
        }

        _isCommandModifierActive = HasCommandModifier(e.KeyModifiers);
        if (IsEditing || _sheet is not { } sheet) return;

        e.Handled = e.KeyModifiers switch {
            KeyModifiers.Control or KeyModifiers.Meta => HandleShortcut(e.Key, sheet),
            KeyModifiers.None or KeyModifiers.Shift => HandleKey(e.Key, sheet, e.KeyModifiers == KeyModifiers.Shift),
            _ => false
        };
    }

    private bool HandleShortcut(Key key, SheetViewModel sheet) {
        switch (key) {
            case Key.Z:
                sheet.Undo();
                break;
            case Key.Y:
                sheet.Redo();
                break;
            case Key.B:
                sheet.ToggleBold();
                break;
            case Key.I:
                sheet.ToggleItalic();
                break;
            case Key.C or Key.X or Key.V:
                UseClipboard(key, sheet);
                break;
            default:
                return false;
        }
        return true;
    }

    private async void UseClipboard(Key key, SheetViewModel sheet) {
        if (!sheet.HasSelection || TopLevel.GetTopLevel(this)?.Clipboard is not { } clipboard) return;
        try {
            if (key != Key.V) {
                await clipboard.SetTextAsync(key == Key.X ? sheet.CutSelection() : sheet.CopySelection());
            }
            // The user may have moved on while the clipboard was being read.
            else if (await clipboard.TryGetTextAsync() is { } text &&
                     _sheet == sheet && !IsBlocked && !IsFilling && !IsEditing) {
                sheet.PasteData(text);
            }
        }
        catch (Exception ex) {
            Debug.WriteLine(ex);
        }
    }

    private bool HandleKey(Key key, SheetViewModel sheet, bool shift) {
        if (sheet.Rows.Count == 0 || sheet.ColumnHeaders.Count == 0) return false;
        switch (key) {
            case Key.Delete or Key.Back when sheet.HasSelection:
                sheet.ClearSelectionContent();
                break;
            case Key.F2 when !shift && sheet.HasSelection:
                OpenEditor(setFocus: true);
                break;
            case Key.Tab:
                MoveSelection(sheet, 0, shift ? -1 : 1);
                break;
            case Key.Up:
                MoveSelection(sheet, -1, 0, shift);
                break;
            case Key.Down:
                MoveSelection(sheet, 1, 0, shift);
                break;
            case Key.Left:
                MoveSelection(sheet, 0, -1, shift);
                break;
            case Key.Right:
                MoveSelection(sheet, 0, 1, shift);
                break;
            default:
                return false;
        }
        return true;
    }

    private void MoveSelection(SheetViewModel sheet, int rows, int cols, bool extend = false) {
        extend &= sheet.HasSelection;
        var (row, col) = extend ? sheet.SelectionEnd : (sheet.SelectedCell?.Row ?? 0, sheet.SelectedCell?.Col ?? 0);
        row = Math.Clamp(row + rows, 0, sheet.Rows.Count - 1);
        col = Math.Clamp(col + cols, 0, sheet.ColumnHeaders.Count - 1);
        if (extend) sheet.UpdateSelection(row, col);
        else sheet.StartSelection(row, col);
        EnsureCellVisible(sheet, row, col);
    }

    private void OnCellPanelPointerPressed(object? sender, PointerPressedEventArgs e) {
        if (IsBlocked) {
            e.Handled = true;
            return;
        }

        if (e.Source is Visual source && (FloatingEditor == source || FloatingEditor.IsVisualAncestorOf(source))) return;
        if (!e.GetCurrentPoint(this).Properties.IsLeftButtonPressed) return;

        if (e.Source == FillHandle) {
            Focus();
            _fillPointer = e.Pointer;
            _fillStart = e.GetPosition(OverlayCanvas);
            e.Pointer.Capture(FillHandle);
            e.Handled = true;
            return;
        }

        if (_sheet is not { } sheet || GetCellAt(e.GetPosition(OverlayCanvas), sheet) is not { } cell) return;

        e.Handled = true;
        bool isSelected = _selectedCell is { } selected && (selected.Row, selected.Col) == cell;
        if (!isSelected && ActiveEditor is { } editor &&
            FormulaReferenceHelper.GetTokenContext(editor.Text, editor.CaretIndex) != null) {
            _refAnchor = cell;
            InsertReference(editor, cell, cell, sheet);
        }
        else {
            if (!TryCommitEditor()) return;
            Focus();
            if (isSelected) {
                OpenEditor(setFocus: true);
                return;
            }
            sheet.StartSelection(cell.Row, cell.Col);
        }
        _isSelecting = true;
        e.Pointer.Capture(CellPanel);
    }

    private static void InsertReference(TextBox editor, (int Row, int Col) anchor, (int Row, int Col) end, SheetViewModel sheet) {
        if (editor.Text is not { } text ||
            FormulaReferenceHelper.GetTokenContext(text, editor.CaretIndex) is not var (start, length)) return;

        var range = SelectionRange.Between(anchor.Row, anchor.Col, end.Row, end.Col);
        editor.Text = text.Remove(start, length).Insert(start, range.Address);
        editor.CaretIndex = start + range.Address.Length;
        sheet.ShowRefSelection(range);
        editor.Focus();
    }

    private void OnPointerMoved(object? sender, PointerEventArgs e) {
        if (IsBlocked || _sheet is not { } sheet) return;

        if (_fillPointer == e.Pointer) {
            var target = GetFillEnd(e.GetPosition(OverlayCanvas), sheet) is { } end
                ? sheet.Selection.FillTarget(end.Row, end.Col) : null;
            FillPreview.IsVisible = target != null;
            if (target != null) {
                var bounds = sheet.GetBounds(target.Value);
                Canvas.SetLeft(FillPreview, bounds.X);
                Canvas.SetTop(FillPreview, bounds.Y);
                FillPreview.Width = bounds.Width;
                FillPreview.Height = bounds.Height;
            }
        }
        else if (_resizedColumn != null || _resizedRow != null) {
            var position = e.GetPosition(this);
            var delta = position - _lastResizePosition;
            _lastResizePosition = position;
            if (_resizedColumn != null) _resizedColumn.Width = Math.Max(30, _resizedColumn.Width + delta.X);
            if (_resizedRow != null) {
                _resizedRow.Height = Math.Max(20, _resizedRow.Height + delta.Y);
                _resizedRow.IsHeightManual = true;
            }
        }
        else if (_isSelecting && GetCellAt(e.GetPosition(OverlayCanvas), sheet) is { } cell) {
            if (_refAnchor is not { } anchor) sheet.UpdateSelection(cell.Row, cell.Col);
            else if (ActiveEditor is { } editor) InsertReference(editor, anchor, cell, sheet);
        }
    }

    private void OnPointerReleased(object? sender, PointerReleasedEventArgs e) {
        if (_fillPointer == e.Pointer) {
            CancelFill();
            if (!IsBlocked && _sheet is { } sheet && GetFillEnd(e.GetPosition(OverlayCanvas), sheet) is { } end &&
                sheet.Selection.FillTarget(end.Row, end.Col) != null) {
                sheet.FillRange(end.Row, end.Col);
                EnsureCellVisible(sheet, end.Row, end.Col);
            }
            e.Handled = true;
            return;
        }
        _isSelecting = false;
        _refAnchor = null;
        _resizedColumn = null;
        _resizedRow = null;
    }

    private void OnHeaderEdgePressed(object? sender, PointerPressedEventArgs e) {
        if (IsBlocked || !TryCommitEditor() || sender is not Control edge) return;
        _resizedColumn = edge.DataContext as ColumnViewModel;
        _resizedRow = edge.DataContext as RowViewModel;
        _lastResizePosition = e.GetPosition(this);
        e.Pointer.Capture(edge);
        e.Handled = true;
    }

    internal void UpdateFillHandle() {
        FillHandle.IsVisible = _selectedCell != null && !IsEditing && !IsBlocked;
        if (!FillHandle.IsVisible) CancelFill();
    }

    private void CancelFill() {
        var pointer = _fillPointer;
        _fillPointer = null;
        FillPreview.IsVisible = false;
        if (pointer?.Captured == FillHandle) pointer.Capture(null);
    }

    private (int Row, int Col)? GetFillEnd(Point point, SheetViewModel sheet) {
        // A click on the part of the handle outside the selection is not a drag.
        if (((Vector)(point - _fillStart)).Length < 4) return null;
        var bounds = sheet.SelectionBounds;
        double dx = point.X - Math.Clamp(point.X, bounds.Left, bounds.Right);
        double dy = point.Y - Math.Clamp(point.Y, bounds.Top, bounds.Bottom);
        if (dx == 0 && dy == 0) return null;
        if (GetCellAt(new Point(Math.Max(0, point.X), Math.Max(0, point.Y)), sheet) is not var (row, col)) return null;
        return Math.Abs(dy) >= Math.Abs(dx) ? (row, sheet.Selection.StartCol) : (sheet.Selection.StartRow, col);
    }

    private static (int Row, int Col)? GetCellAt(Point point, SheetViewModel sheet) {
        int row = IndexAt(sheet.RowHeights, point.Y);
        int col = IndexAt(sheet.ColumnWidths, point.X);
        return row < 0 || col < 0 ? null : (row, col);

        // Points past the end belong to the last row or column.
        static int IndexAt(IEnumerable<double> sizes, double position) {
            int index = -1;
            if (position < 0) return index;
            foreach (double size in sizes) {
                // Subtracting fractional sizes can leave the first pixel of a cell just below zero.
                if (position < -0.001) break;
                position -= size;
                index++;
            }
            return index;
        }
    }

    private void EnsureCellVisible(SheetViewModel sheet, int row, int col) {
        var viewport = MainScrollViewer.Viewport;
        if (viewport.Width <= 0 || viewport.Height <= 0) return;
        MainScrollViewer.Offset = GetOffsetToReveal(sheet.GetBounds(new SelectionRange(row, row, col, col)),
            MainScrollViewer.Offset, viewport, MainScrollViewer.Extent);
    }

    /// <summary>Returns the offset closest to <paramref name="offset"/> that shows the whole cell.</summary>
    public static Vector GetOffsetToReveal(Rect cell, Vector offset, Size viewport, Size extent) {
        return new Vector(
            Reveal(cell.Left, cell.Right, offset.X, viewport.Width, extent.Width),
            Reveal(cell.Top, cell.Bottom, offset.Y, viewport.Height, extent.Height));

        // The outer Min makes a cell larger than the viewport align to its start.
        static double Reveal(double start, double end, double current, double viewport, double extent) =>
            Math.Clamp(Math.Min(start, Math.Max(current, end - viewport)), 0, Math.Max(0, extent - viewport));
    }
}

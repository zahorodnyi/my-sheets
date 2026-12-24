using System;
using System.ComponentModel;
using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CommunityToolkit.Mvvm.Input;

using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public partial class SheetView : UserControl
{
    private bool _isResizingColumn;
    private bool _isResizingRow;
    private bool _isSelecting;
    private IPointer? _fillPointer;
    private bool IsFilling => _fillPointer != null;
    private Point _fillStart;
    private bool _isSyncingText;

    private bool _isCommandModifierActive;

    private Point _lastMousePosition;
    private ColumnViewModel? _targetColumn;
    private RowViewModel? _targetRow;
    private Control? _capturedControl;

    private int _anchorRowIndex = -1;
    private int _anchorColIndex = -1;

    private int _refAnchorRow = -1;
    private int _refAnchorCol = -1;

    private CellViewModel? _editingCellViewModel;
    private string _originalExpression = string.Empty;

    private TextBox? _formulaBar;
    private TextBox? _lastFocusedEditor;
    private SheetViewModel? _observedSheet;
    private CellViewModel? _observedCell;

    public SheetView()
    {
        InitializeComponent();

        MainScrollViewer.ScrollChanged += (s, e) =>
        {
            ColHeaderScrollViewer.Offset = new Vector(MainScrollViewer.Offset.X, 0);
            RowHeaderScrollViewer.Offset = new Vector(0, MainScrollViewer.Offset.Y);
        };

        CellPanel.AddHandler(PointerPressedEvent, OnCellPanelPointerPressed, RoutingStrategies.Tunnel);
        FillHandle.PointerCaptureLost += (_, _) => CancelFill();
        ValidationPopup.PropertyChanged += (_, e) =>
        {
            if (e.Property == IsVisibleProperty) UpdateFillHandle();
        };

        FloatingEditor.KeyDown += OnEditorKeyDown;
        FloatingEditor.GotFocus += (s, e) => _lastFocusedEditor = FloatingEditor;
        FloatingEditor.LostFocus += OnEditorLostFocus;
        FloatingEditor.PropertyChanged += OnEditorPropertyChanged;

        // Key bindings on the focused control win over the sheet's, so these edit the buffer, not the sheet history.
        OverrideHistoryKeys(FloatingEditor, FloatingEditor.Undo, FloatingEditor.Redo);
        // The sheet must not change behind the validation error.
        OverrideHistoryKeys(ValidationPopup, () => { }, () => { });
    }

    private static void OverrideHistoryKeys(InputElement target, Action undo, Action redo)
    {
        foreach (var modifier in new[] { KeyModifiers.Control, KeyModifiers.Meta })
        {
            target.KeyBindings.Add(new KeyBinding { Gesture = new KeyGesture(Key.Z, modifier), Command = new RelayCommand(undo) });
            target.KeyBindings.Add(new KeyBinding { Gesture = new KeyGesture(Key.Y, modifier), Command = new RelayCommand(redo) });
        }
    }

    public void StartEditing(string initialText, int caretOffsetFromEnd = 0)
    {
        if (ValidationPopup.IsVisible || DataContext is not SheetViewModel vm)
        {
            return;
        }

        if (_anchorRowIndex != -1 && _anchorColIndex != -1)
        {
            ActivateFloatingEditor(_anchorRowIndex, _anchorColIndex, vm, setFocus: true);

            if (FloatingEditor.IsVisible)
            {
                SetEditorText(initialText);
                FloatingEditor.CaretIndex = Math.Max(0, initialText.Length - caretOffsetFromEnd);
            }
        }
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        DataContextChanged += OnSheetChanged;
        _formulaBar = (TopLevel.GetTopLevel(this) as MainWindow)?.FormulaBarControl;
        if (_formulaBar != null)
        {
            _formulaBar.KeyDown += OnEditorKeyDown;
            _formulaBar.TextInput += OnEditorTextInput;
            _formulaBar.GotFocus += OnFormulaBarGotFocus;
            _formulaBar.LostFocus += OnEditorLostFocus;
            _formulaBar.PropertyChanged += OnEditorPropertyChanged;
        }
        ObserveSheet(DataContext as SheetViewModel);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        DataContextChanged -= OnSheetChanged;
        ObserveSheet(null);
        if (_formulaBar != null)
        {
            _formulaBar.KeyDown -= OnEditorKeyDown;
            _formulaBar.TextInput -= OnEditorTextInput;
            _formulaBar.GotFocus -= OnFormulaBarGotFocus;
            _formulaBar.LostFocus -= OnEditorLostFocus;
            _formulaBar.PropertyChanged -= OnEditorPropertyChanged;
        }
        _formulaBar = null;
        base.OnDetachedFromVisualTree(e);
    }

    private void OnSheetChanged(object? sender, EventArgs e) => ObserveSheet(DataContext as SheetViewModel);

    private void ObserveSheet(SheetViewModel? sheet)
    {
        if (_observedSheet != null)
        {
            _observedSheet.PropertyChanged -= OnSheetPropertyChanged;
            _observedSheet.SelectionGeometryUpdated -= OnSelectionGeometryUpdated;
        }
        _observedSheet = sheet;
        if (sheet != null)
        {
            sheet.PropertyChanged += OnSheetPropertyChanged;
            sheet.SelectionGeometryUpdated += OnSelectionGeometryUpdated;
        }
        SyncActiveCell();
    }

    private void OnSheetPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(SheetViewModel.SelectedCell))
        {
            SyncActiveCell();
        }
        if (e.PropertyName == nameof(SheetViewModel.IsSelectionVisible)) UpdateFillHandle();
    }

    private void OnSelectionGeometryUpdated(object? sender, EventArgs e)
    {
        if (_observedSheet != null)
        {
            UpdateActiveCellVisual(_observedSheet);
        }
    }

    private void SyncActiveCell()
    {
        CancelFill();
        var cell = _observedSheet?.SelectedCell;
        if (_observedCell != cell)
        {
            if (_observedCell != null)
            {
                _observedCell.PropertyChanged -= OnCellPropertyChanged;
            }
            _observedCell = cell;
            if (cell != null)
            {
                cell.PropertyChanged += OnCellPropertyChanged;
            }
        }
        _anchorRowIndex = cell?.Row ?? -1;
        _anchorColIndex = cell?.Col ?? -1;
        if (_editingCellViewModel != cell)
        {
            _editingCellViewModel = null;
            FloatingEditor.IsVisible = false;
            HideValidationError();
        }
        RefreshFormulaBar();
        if (_observedSheet != null)
        {
            UpdateActiveCellVisual(_observedSheet);
        }
        else
        {
            ActiveCellBorder.IsVisible = false;
            FillHandle.IsVisible = false;
        }
    }

    private void OnCellPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(CellViewModel.Expression))
        {
            RefreshFormulaBar();
        }
    }

    private void RefreshFormulaBar()
    {
        if (_formulaBar != null && _editingCellViewModel == null)
        {
            _formulaBar.Text = _observedCell?.Expression ?? string.Empty;
        }
    }

    // TextChanged is raised asynchronously and could copy a stale buffer after the edit has ended.
    private void OnEditorPropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e)
    {
        if (e.Property == IsVisibleProperty && sender == FloatingEditor) UpdateFillHandle();
        if (e.Property == TextBox.TextProperty && _editingCellViewModel != null && sender is TextBox editor)
        {
            SetEditorText(editor.Text);
        }
    }

    private void SetEditorText(string? text)
    {
        if (_isSyncingText)
        {
            return;
        }

        try
        {
            _isSyncingText = true;
            FloatingEditor.Text = text;
            if (_formulaBar != null)
            {
                _formulaBar.Text = text;
            }
        }
        finally
        {
            _isSyncingText = false;
        }
    }

    private void OnFormulaBarGotFocus(object? sender, GotFocusEventArgs e)
    {
        _lastFocusedEditor = _formulaBar;
        // The error does not cover the formula bar, so clicking the bar goes back to fixing the formula.
        HideValidationError();

        // An edit in progress keeps its buffer when focus moves between the editors.
        if (_editingCellViewModel != null)
        {
            return;
        }

        if (DataContext is SheetViewModel vm && vm.SelectedCell != null)
        {
            if (_anchorRowIndex != -1 && _anchorColIndex != -1)
            {
                ActivateFloatingEditor(_anchorRowIndex, _anchorColIndex, vm, setFocus: false);
            }
        }
    }

    private void OnEditorTextInput(object? sender, TextInputEventArgs e)
    {
        if (ValidationPopup.IsVisible)
        {
            return;
        }

        if (DataContext is SheetViewModel vm && vm.IsRefSelectionVisible)
        {
            vm.HideRefSelection();
        }
    }

    private void OnEditorKeyDown(object? sender, KeyEventArgs e)
    {
        if (IsBlocked)
        {
            return;
        }

        bool tab = e.Key == Key.Tab && e.KeyModifiers is KeyModifiers.None or KeyModifiers.Shift;
        if (e.Key == Key.Enter || tab)
        {
            e.Handled = true;
            if (TryCommitEditor())
            {
                Focus();
                if (DataContext is SheetViewModel { SelectedCell: not null } vm)
                {
                    int step = e.KeyModifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1;
                    MoveSelection(vm, tab ? 0 : 1, tab ? step : 0, extend: false);
                }
            }
            return;
        }

        if (e.Key == Key.Escape)
        {
            CancelEditor();
            e.Handled = true;
            return;
        }
    }

    private TextBox? GetActiveEditor()
    {
        if (FloatingEditor.IsVisible && FloatingEditor.IsFocused)
        {
            return FloatingEditor;
        }

        var globalBar = _formulaBar;
        if (globalBar != null)
        {
            if (globalBar.IsFocused)
            {
                return globalBar;
            }
            if (FloatingEditor.IsVisible)
            {
                return FloatingEditor;
            }
        }
        return null;
    }

    protected override void OnKeyUp(KeyEventArgs e)
    {
        base.OnKeyUp(e);
        _isCommandModifierActive = (e.KeyModifiers & KeyModifiers.Control) != 0 ||
                                   (e.KeyModifiers & KeyModifiers.Meta) != 0;
    }

    protected override void OnTextInput(TextInputEventArgs e)
    {
        base.OnTextInput(e);
        if (IsBlocked || IsFilling)
        {
            return;
        }

        if (_isCommandModifierActive)
        {
            e.Handled = true;
            return;
        }

        if (DataContext is SheetViewModel vm && vm.IsRefSelectionVisible)
        {
            vm.HideRefSelection();
        }

        var activeEditor = GetActiveEditor();
        if (activeEditor != null && activeEditor.IsFocused)
        {
            return;
        }

        if (!string.IsNullOrEmpty(e.Text) &&
            _anchorRowIndex != -1 &&
            _anchorColIndex != -1 &&
            DataContext is SheetViewModel viewModel)
        {

            ActivateFloatingEditor(_anchorRowIndex, _anchorColIndex, viewModel, setFocus: true);

            if (FloatingEditor.IsVisible)
            {
                FloatingEditor.Text = e.Text;
                FloatingEditor.CaretIndex = e.Text.Length;
            }
        }
    }

    protected override async void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (TopLevel.GetTopLevel(this) is MainWindow { IsSheetBlocked: true })
        {
            return;
        }
        if (IsFilling)
        {
            if (e.Key == Key.Escape)
            {
                CancelFill();
                e.Handled = true;
            }
            return;
        }
        if (ValidationPopup.IsVisible)
        {
            if (e.Key == Key.Tab) e.Handled = true;
            if (e.Key is Key.Escape or Key.Enter)
            {
                DismissValidationError();
                e.Handled = true;
            }
            return;
        }

        _isCommandModifierActive = (e.KeyModifiers & KeyModifiers.Control) != 0 ||
                                   (e.KeyModifiers & KeyModifiers.Meta) != 0;

        if (e.Handled || e.Source is TextBox || FloatingEditor.IsVisible || _formulaBar?.IsFocused == true ||
            DataContext is not SheetViewModel vm || vm.Rows.Count == 0 || vm.ColumnHeaders.Count == 0)
        {
            return;
        }

        if (e.KeyModifiers is KeyModifiers.Control or KeyModifiers.Meta)
        {
            if (vm.SelectedCell == null) return;
            if (e.Key is Key.B or Key.I)
            {
                e.Handled = true;
                if (e.Key == Key.B) vm.ToggleBold();
                else vm.ToggleItalic();
            }
            else if (e.Key is Key.C or Key.X or Key.V && TopLevel.GetTopLevel(this)?.Clipboard is { } clipboard)
            {
                e.Handled = true;
                try
                {
                    if (e.Key is Key.C or Key.X)
                    {
                        await clipboard.SetTextAsync(e.Key == Key.X ? vm.CutSelection() : vm.CopySelection());
                    }
                    else if (await clipboard.TryGetTextAsync() is { } text && DataContext == vm && !IsBlocked &&
                             !IsFilling && !FloatingEditor.IsVisible)
                    {
                        vm.PasteData(text);
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine(ex);
                }
            }
            return;
        }

        if (e.KeyModifiers is not (KeyModifiers.None or KeyModifiers.Shift)) return;
        bool shift = e.KeyModifiers == KeyModifiers.Shift;
        switch (e.Key)
        {
            case Key.Delete or Key.Back when vm.SelectedCell != null:
                vm.ClearSelectionContent();
                break;
            case Key.F2 when !shift && vm.SelectedCell != null:
                ActivateFloatingEditor(_anchorRowIndex, _anchorColIndex, vm, setFocus: true);
                break;
            case Key.Tab:
                MoveSelection(vm, 0, shift ? -1 : 1, extend: false);
                break;
            case Key.Up:
                MoveSelection(vm, -1, 0, shift);
                break;
            case Key.Down:
                MoveSelection(vm, 1, 0, shift);
                break;
            case Key.Left:
                MoveSelection(vm, 0, -1, shift);
                break;
            case Key.Right:
                MoveSelection(vm, 0, 1, shift);
                break;
            default:
                return;
        }
        e.Handled = true;
    }

    private void MoveSelection(SheetViewModel vm, int rows, int cols, bool extend)
    {
        var (row, col) = extend ? vm.SelectionEnd : (_anchorRowIndex, _anchorColIndex);
        row = Math.Clamp(Math.Max(0, row) + rows, 0, vm.Rows.Count - 1);
        col = Math.Clamp(Math.Max(0, col) + cols, 0, vm.ColumnHeaders.Count - 1);
        if (extend && vm.SelectedCell != null) vm.UpdateSelection(row, col);
        else vm.StartSelection(row, col);
        EnsureCellVisible(row, col, vm);
    }

    private void OnCellPanelPointerPressed(object? sender, PointerPressedEventArgs e)
    {
        if (IsBlocked)
        {
            e.Handled = true;
            return;
        }

        if (e.Source is Visual source && (FloatingEditor == source || FloatingEditor.IsVisualAncestorOf(source)))
        {
            return;
        }

        var properties = e.GetCurrentPoint(this).Properties;
        if (!properties.IsLeftButtonPressed)
        {
            return;
        }
        if (_isResizingColumn || _isResizingRow)
        {
            return;
        }

        if (e.Source == FillHandle)
        {
            Focus();
            _fillPointer = e.Pointer;
            _fillStart = e.GetPosition(OverlayCanvas);
            e.Pointer.Capture(FillHandle);
            e.Handled = true;
            return;
        }

        var activeEditor = GetActiveEditor();

        if (DataContext is SheetViewModel vm && sender is Control panel)
        {
            var mousePoint = e.GetPosition(MainScrollViewer);
            double absX = mousePoint.X + MainScrollViewer.Offset.X;
            double absY = mousePoint.Y + MainScrollViewer.Offset.Y;
            var (r, c) = GetRowColumnAt(absX, absY, vm);

            if (r != -1 && c != -1)
            {
                bool isSelfClick = (r == _anchorRowIndex && c == _anchorColIndex);

                if (!isSelfClick && activeEditor != null &&
                    FormulaReferenceHelper.GetTokenContext(activeEditor.Text, activeEditor.CaretIndex) != null)
                {
                    _capturedControl = panel;
                    _refAnchorRow = r;
                    _refAnchorCol = c;
                    HandleFormulaRefSelection(activeEditor, r, c, vm);
                    _isSelecting = true;
                    e.Pointer.Capture(panel);
                    e.Handled = true;
                    return;
                }

                if (!isSelfClick)
                {
                    if (!TryCommitEditor())
                    {
                        e.Handled = true;
                        return;
                    }
                }

                vm.HideRefSelection();
                this.Focus();

                if (isSelfClick)
                {
                    ActivateFloatingEditor(r, c, vm, setFocus: true);
                    e.Handled = true;
                    return;
                }

                _isSelecting = true;
                _anchorRowIndex = r;
                _anchorColIndex = c;

                vm.StartSelection(r, c);
                UpdateActiveCellVisual(vm);
                _capturedControl = panel;
                e.Pointer.Capture(panel);

                if (e.ClickCount == 2)
                {
                    ActivateFloatingEditor(r, c, vm, setFocus: true);
                }
            }
        }
    }

    private void HandleFormulaRefSelection(TextBox editor, int row, int col, SheetViewModel vm)
    {
        if (editor.Text is not { } text ||
            FormulaReferenceHelper.GetTokenContext(text, editor.CaretIndex) is not { } token) return;

        var result = FormulaReferenceHelper.Replace(text, token, _refAnchorRow, _refAnchorCol, row, col);
        editor.Text = result.Text;
        editor.CaretIndex = result.Caret;
        vm.ShowRefSelection(_refAnchorRow, _refAnchorCol, row, col);
        editor.Focus();
    }

    private void ActivateFloatingEditor(int r, int c, SheetViewModel vm, bool setFocus)
    {
        if (r < 0 || r >= vm.Rows.Count)
        {
            return;
        }
        var row = vm.Rows[r];
        if (c < 0 || c >= row.Cells.Count)
        {
            return;
        }
        var cell = row.Cells[c];

        _editingCellViewModel = cell;
        _originalExpression = cell.Expression;

        var rect = GetCellRect(r, c, vm);

        Canvas.SetLeft(FloatingEditor, rect.X);
        Canvas.SetTop(FloatingEditor, rect.Y);

        FloatingEditor.Width = rect.Width;
        FloatingEditor.Height = rect.Height;

        SetEditorText(_originalExpression);
        ClearTextHistory(FloatingEditor);
        if (_formulaBar != null)
        {
            ClearTextHistory(_formulaBar);
        }
        FloatingEditor.IsVisible = true;

        if (setFocus)
        {
            FloatingEditor.Focus();
            FloatingEditor.CaretIndex = FloatingEditor.Text?.Length ?? 0;
        }
    }

    // Disabling undo drops the text recorded for previously edited cells.
    private static void ClearTextHistory(TextBox editor)
    {
        editor.IsUndoEnabled = false;
        editor.IsUndoEnabled = true;
    }

    internal bool PrepareForSave()
    {
        if (IsBlocked || IsFilling) return false;
        if (_editingCellViewModel == null) return true;
        if (!TryCommitEditor()) return false;
        Focus();
        return true;
    }

    private bool TryCommitEditor()
    {
        if (_editingCellViewModel is not { } cell)
        {
            RefreshFormulaBar();
            return true;
        }

        string newExpression = FloatingEditor.Text ?? string.Empty;

        if (DataContext is SheetViewModel vm)
        {
            vm.HideRefSelection();
            if (newExpression.StartsWith("="))
            {
                if (!vm.ValidateFormula(newExpression))
                {
                    ShowValidationError();
                    return false;
                }
            }
        }

        // End the edit first: hiding the focused editor raises LostFocus, which would commit again.
        _editingCellViewModel = null;
        FloatingEditor.IsVisible = false;
        cell.Expression = newExpression;
        RefreshFormulaBar();
        return true;
    }

    private void CancelEditor()
    {
        if (DataContext is SheetViewModel vm)
        {
            vm.HideRefSelection();
        }

        if (_editingCellViewModel != null)
        {
            SetEditorText(_originalExpression);
            _editingCellViewModel = null;
            FloatingEditor.IsVisible = false;
            RefreshFormulaBar();
            this.Focus();
        }
        else if (_formulaBar != null && _formulaBar.IsFocused)
        {
            RefreshFormulaBar();
            this.Focus();
        }
    }

    private void OnEditorLostFocus(object? sender, RoutedEventArgs e)
    {
        if (ValidationPopup.IsVisible)
        {
            return;
        }

        // IsFocused is not updated yet on the control receiving focus.
        var focused = TopLevel.GetTopLevel(this)?.FocusManager?.GetFocusedElement();
        if (focused != null && (focused == FloatingEditor || focused == _formulaBar))
        {
            return;
        }

        // The editor's own cut/copy/paste menu takes focus while the edit is still in progress.
        if (sender is TextBox { ContextFlyout.IsOpen: true })
        {
            return;
        }

        TryCommitEditor();
    }

    private void ShowValidationError()
    {
        ValidationPopup.IsVisible = true;

        // The error can be raised by a focus change that is still in progress and would override a direct call.
        Dispatcher.UIThread.Post(() =>
        {
            if (ValidationPopup.IsVisible)
            {
                ValidationOkButton.Focus();
            }
        });
    }

    private void HideValidationError()
    {
        ValidationPopup.IsVisible = false;
    }

    private void OnValidationOkClick(object? sender, RoutedEventArgs e) => DismissValidationError();

    private void DismissValidationError()
    {
        HideValidationError();
        (_lastFocusedEditor ?? FloatingEditor).Focus();
    }

    private bool IsBlocked => ValidationPopup.IsVisible || TopLevel.GetTopLevel(this) is MainWindow { IsSheetBlocked: true };

    internal void UpdateFillHandle()
    {
        if (_observedSheet is not { IsSelectionVisible: true } vm || FloatingEditor.IsVisible || IsBlocked)
        {
            FillHandle.IsVisible = false;
            CancelFill();
            return;
        }
        Canvas.SetLeft(FillHandle, vm.SelectionX + vm.SelectionWidth - FillHandle.Width / 2);
        Canvas.SetTop(FillHandle, vm.SelectionY + vm.SelectionHeight - FillHandle.Height / 2);
        FillHandle.IsVisible = true;
    }

    private void CancelFill()
    {
        var pointer = _fillPointer;
        _fillPointer = null;
        FillPreview.IsVisible = false;
        if (pointer?.Captured == FillHandle) pointer.Capture(null);
    }

    private (int Row, int Col)? GetFillEnd(Point point, SheetViewModel vm)
    {
        // A click on the part of the handle outside the selection is not a drag.
        if (((Vector)(point - _fillStart)).Length < 4) return null;
        double dx = point.X - Math.Clamp(point.X, vm.SelectionX, vm.SelectionX + vm.SelectionWidth);
        double dy = point.Y - Math.Clamp(point.Y, vm.SelectionY, vm.SelectionY + vm.SelectionHeight);
        if (dx == 0 && dy == 0) return null;
        var (row, col) = GetRowColumnAt(Math.Max(0, point.X), Math.Max(0, point.Y), vm);
        return Math.Abs(dy) >= Math.Abs(dx) ? (row, vm.Selection.StartCol) : (vm.Selection.StartRow, col);
    }

    private void OnPointerMoved(object? sender, PointerEventArgs e)
    {
        if (DataContext is not SheetViewModel vm)
        {
            return;
        }
        if (IsBlocked)
        {
            return;
        }

        if (_fillPointer == e.Pointer)
        {
            var end = GetFillEnd(e.GetPosition(OverlayCanvas), vm);
            if (end is { } cell && vm.Selection.FillTarget(cell.Row, cell.Col) is { } target)
            {
                var (x, y, width, height) = vm.GetGeometry(target);
                Canvas.SetLeft(FillPreview, x);
                Canvas.SetTop(FillPreview, y);
                FillPreview.Width = width;
                FillPreview.Height = height;
                FillPreview.IsVisible = true;
            }
            else
            {
                FillPreview.IsVisible = false;
            }
        }
        else if (_isResizingColumn && _targetColumn != null)
        {
            var currentPosition = e.GetPosition(this);
            var delta = currentPosition.X - _lastMousePosition.X;
            _targetColumn.Width = Math.Max(30, _targetColumn.Width + delta);
            _lastMousePosition = currentPosition;

        }
        else if (_isResizingRow && _targetRow != null)
        {
            var currentPosition = e.GetPosition(this);
            var delta = currentPosition.Y - _lastMousePosition.Y;
            _targetRow.Height = Math.Max(20, _targetRow.Height + delta);
            _targetRow.IsHeightManual = true;
            _lastMousePosition = currentPosition;

        }
        else if (_isSelecting)
        {
            var mousePoint = e.GetPosition(MainScrollViewer);
            double absX = mousePoint.X + MainScrollViewer.Offset.X;
            double absY = mousePoint.Y + MainScrollViewer.Offset.Y;

            var (r, c) = GetRowColumnAt(absX, absY, vm);
            if (r != -1 && c != -1)
            {
                var activeEditor = GetActiveEditor();
                bool isFormulaMode = activeEditor != null && activeEditor.Text?.StartsWith("=") == true;

                if (isFormulaMode && (_refAnchorRow != -1))
                {
                    HandleFormulaRefSelection(activeEditor!, r, c, vm);
                }
                else
                {
                    vm.UpdateSelection(r, c);
                }
            }
        }
    }

    private void OnPointerReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (_fillPointer == e.Pointer)
        {
            CancelFill();
            if (!IsBlocked && DataContext is SheetViewModel vm &&
                GetFillEnd(e.GetPosition(OverlayCanvas), vm) is { } end &&
                vm.Selection.FillTarget(end.Row, end.Col) != null)
            {
                vm.FillRange(end.Row, end.Col);
                EnsureCellVisible(end.Row, end.Col, vm);
            }
            e.Handled = true;
            return;
        }
        _isResizingColumn = false;
        _isResizingRow = false;
        _isSelecting = false;
        _targetColumn = null;
        _targetRow = null;
        _refAnchorRow = _refAnchorCol = -1;
        if (_capturedControl != null)
        {
            e.Pointer.Capture(null);
            _capturedControl = null;
        }
    }

    private void OnColumnHeaderPressed(object? sender, PointerPressedEventArgs e)
    {
        if (ValidationPopup.IsVisible)
        {
            return;
        }
        TryCommitEditor();
        if (sender is Border border && border.Tag is ColumnViewModel column)
        {
            _isResizingColumn = true;
            _targetColumn = column;
            _lastMousePosition = e.GetPosition(this);
            _capturedControl = border;
            e.Pointer.Capture(border);
            e.Handled = true;
        }
    }

    private void OnRowHeaderPressed(object? sender, PointerPressedEventArgs e)
    {
        if (ValidationPopup.IsVisible)
        {
            return;
        }
        TryCommitEditor();
        if (sender is Border border && border.Tag is RowViewModel row)
        {
            _isResizingRow = true;
            _targetRow = row;
            _lastMousePosition = e.GetPosition(this);
            _capturedControl = border;
            e.Pointer.Capture(border);
            e.Handled = true;
        }
    }

    private void UpdateActiveCellVisual(SheetViewModel vm)
    {
        UpdateFillHandle();
        if (_anchorRowIndex < 0 || _anchorRowIndex >= vm.Rows.Count ||
            _anchorColIndex < 0 || _anchorColIndex >= vm.ColumnHeaders.Count)
        {
            ActiveCellBorder.IsVisible = false;
            return;
        }
        var rect = GetCellRect(_anchorRowIndex, _anchorColIndex, vm);
        Canvas.SetLeft(ActiveCellBorder, rect.X);
        Canvas.SetTop(ActiveCellBorder, rect.Y);
        ActiveCellBorder.Width = rect.Width;
        ActiveCellBorder.Height = rect.Height;
        ActiveCellBorder.IsVisible = true;
    }

    private void EnsureCellVisible(int row, int col, SheetViewModel vm)
    {
        var viewport = MainScrollViewer.Viewport;
        if (viewport.Width <= 0 || viewport.Height <= 0)
        {
            return;
        }
        MainScrollViewer.Offset = GetOffsetToReveal(
            GetCellRect(row, col, vm), MainScrollViewer.Offset, viewport, MainScrollViewer.Extent);
    }

    /// <summary>Returns the offset closest to <paramref name="offset"/> that shows the whole cell.</summary>
    public static Vector GetOffsetToReveal(Rect cell, Vector offset, Size viewport, Size extent)
    {
        return new Vector(
            Reveal(cell.Left, cell.Right, offset.X, viewport.Width, extent.Width),
            Reveal(cell.Top, cell.Bottom, offset.Y, viewport.Height, extent.Height));

        // The outer Min makes a cell larger than the viewport align to its start.
        static double Reveal(double start, double end, double current, double viewport, double extent) =>
            Math.Clamp(Math.Min(start, Math.Max(current, end - viewport)), 0, Math.Max(0, extent - viewport));
    }

    private Rect GetCellRect(int rowIdx, int colIdx, SheetViewModel vm)
    {
        double x = 0;
        for (int i = 0; i < colIdx && i < vm.ColumnHeaders.Count; i++)
        {
            x += vm.ColumnHeaders[i].Width;
        }
        double y = 0;
        for (int i = 0; i < rowIdx && i < vm.Rows.Count; i++)
        {
            y += vm.Rows[i].Height;
        }

        double w = (colIdx >= 0 && colIdx < vm.ColumnHeaders.Count) ? vm.ColumnHeaders[colIdx].Width : 0;
        double h = (rowIdx >= 0 && rowIdx < vm.Rows.Count) ? vm.Rows[rowIdx].Height : 0;
        return new Rect(x, y, w, h);
    }

    private (int row, int col) GetRowColumnAt(double x, double y, SheetViewModel vm)
    {
        int colIndex = -1;
        double currentX = 0;
        for (int i = 0; i < vm.ColumnHeaders.Count; i++)
        {
            double w = vm.ColumnHeaders[i].Width;
            if (x >= currentX && x < currentX + w)
            {
                colIndex = i;
                break;
            }
            currentX += w;
        }
        int rowIndex = -1;
        double currentY = 0;
        for (int i = 0; i < vm.Rows.Count; i++)
        {
            double h = vm.Rows[i].Height;
            if (y >= currentY && y < currentY + h)
            {
                rowIndex = i;
                break;
            }
            currentY += h;
        }
        if (colIndex == -1 && x >= currentX && vm.ColumnHeaders.Count > 0)
        {
            colIndex = vm.ColumnHeaders.Count - 1;
        }
        if (rowIndex == -1 && y >= currentY && vm.Rows.Count > 0)
        {
            rowIndex = vm.Rows.Count - 1;
        }
        return (rowIndex, colIndex);
    }
}

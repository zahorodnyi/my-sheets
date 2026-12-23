using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public sealed class SheetBorderLayer : Control
{
    public static readonly StyledProperty<SheetViewModel?> SheetProperty =
        AvaloniaProperty.Register<SheetBorderLayer, SheetViewModel?>(nameof(Sheet));

    private SheetViewModel? _observedSheet;
    private readonly List<RowViewModel> _observedRows = new();
    private readonly List<ColumnViewModel> _observedColumns = new();

    public SheetViewModel? Sheet
    {
        get => GetValue(SheetProperty);
        set => SetValue(SheetProperty, value);
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (change.Property == SheetProperty && VisualRoot != null)
        {
            ObserveSheet(change.GetNewValue<SheetViewModel?>());
        }
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        ObserveSheet(Sheet);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        ObserveSheet(null);
        base.OnDetachedFromVisualTree(e);
    }

    public override void Render(DrawingContext context)
    {
        base.Render(context);
        var sheet = Sheet;
        if (sheet == null)
        {
            return;
        }

        double scale = UseLayoutRounding && VisualRoot != null ? VisualRoot.RenderScaling : 0;
        var rects = SheetBorderLayout.ComputeBorderRects(sheet, scale);
        foreach (var rect in rects)
        {
            context.FillRectangle(Brushes.Black, rect);
        }
    }

    private void ObserveSheet(SheetViewModel? sheet)
    {
        if (_observedSheet == sheet)
        {
            InvalidateVisual();
            return;
        }

        DetachObservedSheet();
        _observedSheet = sheet;

        if (sheet != null)
        {
            sheet.BordersChanged += OnBordersChanged;
            sheet.Rows.CollectionChanged += OnRowsCollectionChanged;
            sheet.ColumnHeaders.CollectionChanged += OnColumnsCollectionChanged;
            SyncObservedRows();
            SyncObservedColumns();
        }

        InvalidateVisual();
    }

    private void DetachObservedSheet()
    {
        if (_observedSheet == null)
        {
            return;
        }

        _observedSheet.BordersChanged -= OnBordersChanged;
        _observedSheet.Rows.CollectionChanged -= OnRowsCollectionChanged;
        _observedSheet.ColumnHeaders.CollectionChanged -= OnColumnsCollectionChanged;
        ClearObservedRows();
        ClearObservedColumns();
        _observedSheet = null;
    }

    private void SyncObservedRows()
    {
        ClearObservedRows();
        if (_observedSheet == null)
        {
            return;
        }

        foreach (var row in _observedSheet.Rows)
        {
            row.PropertyChanged += OnRowPropertyChanged;
            _observedRows.Add(row);
        }
    }

    private void ClearObservedRows()
    {
        foreach (var row in _observedRows)
        {
            row.PropertyChanged -= OnRowPropertyChanged;
        }

        _observedRows.Clear();
    }

    private void SyncObservedColumns()
    {
        ClearObservedColumns();
        if (_observedSheet == null)
        {
            return;
        }

        foreach (var column in _observedSheet.ColumnHeaders)
        {
            column.PropertyChanged += OnColumnPropertyChanged;
            _observedColumns.Add(column);
        }
    }

    private void ClearObservedColumns()
    {
        foreach (var column in _observedColumns)
        {
            column.PropertyChanged -= OnColumnPropertyChanged;
        }

        _observedColumns.Clear();
    }

    private void OnBordersChanged() => InvalidateVisual();

    private void OnRowsCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        SyncObservedRows();
        InvalidateVisual();
    }

    private void OnColumnsCollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        SyncObservedColumns();
        InvalidateVisual();
    }

    private void OnRowPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(RowViewModel.Height))
        {
            InvalidateVisual();
        }
    }

    private void OnColumnPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(ColumnViewModel.Width))
        {
            InvalidateVisual();
        }
    }
}

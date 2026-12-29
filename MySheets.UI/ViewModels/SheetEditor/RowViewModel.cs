using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using CommunityToolkit.Mvvm.ComponentModel;

namespace MySheets.UI.ViewModels.SheetEditor;

public partial class RowViewModel(IEnumerable<CellViewModel> cells, int rowNumber) : ObservableObject {
    private const double DefaultHeight = 25;
    internal const double HeightPerFontSize = 1.4;

    public ObservableCollection<CellViewModel> Cells { get; } = new(cells);
    public string Header { get; } = rowNumber.ToString();

    [ObservableProperty] private double _height = DefaultHeight;
    [ObservableProperty] private bool _isActive;

    public bool IsHeightManual { get; set; }

    internal double AutoHeight => Math.Max(DefaultHeight, Cells.Max(cell => cell.FontSize) * HeightPerFontSize);
}

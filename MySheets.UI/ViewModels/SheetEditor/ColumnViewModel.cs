using CommunityToolkit.Mvvm.ComponentModel;

namespace MySheets.UI.ViewModels.SheetEditor;

public partial class ColumnViewModel(string header) : ObservableObject {
    public string Header { get; } = header;

    [ObservableProperty] private double _width = 120;
    [ObservableProperty] private bool _isActive;
}

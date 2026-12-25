using System;
using Avalonia.Controls;
using Avalonia.Interactivity;

namespace MySheets.UI.Views;

public partial class RenameSheetDialog : Window
{
    private readonly Action<string>? _rename;

    public RenameSheetDialog()
    {
        InitializeComponent();
        Opened += (_, _) =>
        {
            SheetName.Focus();
            SheetName.SelectAll();
        };
    }

    public RenameSheetDialog(string name, Action<string> rename) : this()
    {
        _rename = rename;
        SheetName.Text = name;
    }

    private void OnCancel(object? sender, RoutedEventArgs e) => Close();

    private void OnRename(object? sender, RoutedEventArgs e)
    {
        try
        {
            _rename?.Invoke(SheetName.Text ?? string.Empty);
            Close();
        }
        catch (ArgumentException ex)
        {
            Error.Text = ex.Message;
            Error.IsVisible = true;
            SheetName.Focus();
        }
    }
}

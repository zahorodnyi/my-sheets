using System;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;

namespace MySheets.UI.Views;

public partial class MainWindow : Window
{
    internal TextBox FormulaBarControl => FormulaBar;

    public MainWindow()
    {
        InitializeComponent();
    }

    private async void OnOpenFileClick(object? sender, RoutedEventArgs e)
    {
        try
        {
            var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Open Spreadsheet",
                AllowMultiple = false,
                FileTypeFilter = new[] {
                    new FilePickerFileType("Supported Files") { Patterns = new[] { "*.json", "*.xlsx" } },
                    new FilePickerFileType("JSON Files") { Patterns = new[] { "*.json" } },
                    new FilePickerFileType("Excel Workbook") { Patterns = new[] { "*.xlsx" } }
                }
            });

            if (files.Count >= 1 && DataContext is MainWindowViewModel vm)
            {
                vm.LoadData(files[0].Path.LocalPath);
            }
        }
        catch (Exception ex)
        {
            Debug.WriteLine(ex);
        }
    }

    private async void OnSaveFileClick(object? sender, RoutedEventArgs e)
    {
        try
        {
            await SaveFileAs();
        }
        catch (Exception ex)
        {
            Debug.WriteLine(ex);
        }
    }

    private async void OnSaveClick(object? sender, RoutedEventArgs e)
    {
        try
        {
            if (DataContext is MainWindowViewModel vm)
            {
                if (vm.ActiveSheet != null && !string.IsNullOrEmpty(vm.ActiveSheet.FilePath))
                {
                    vm.SaveCurrentSheetCommand.Execute(null);
                }
                else
                {
                    await SaveFileAs();
                }
            }
        }
        catch (Exception ex)
        {
            Debug.WriteLine(ex);
        }
    }

    private async System.Threading.Tasks.Task SaveFileAs()
    {
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save Spreadsheet",
            DefaultExtension = "json",
            SuggestedFileName = DataContext is MainWindowViewModel vm && vm.ActiveSheet != null ? vm.ActiveSheet.Name : "Sheet1",
            FileTypeChoices = new[] {
                new FilePickerFileType("JSON Files") { Patterns = new[] { "*.json" } },
                new FilePickerFileType("Excel Workbook") { Patterns = new[] { "*.xlsx" } }
            }
        });

        if (file != null && DataContext is MainWindowViewModel vm2)
        {
            vm2.SaveData(file.Path.LocalPath);
        }
    }

    private void OnInsertFunctionClick(object? sender, RoutedEventArgs e)
    {
        if (sender is Control control && control.Tag is string functionName)
        {
            if (DataContext is MainWindowViewModel vm && vm.ActiveSheet?.SelectedCell != null)
            {
                string formula = $"={functionName.ToUpperInvariant()}()";

                vm.ActiveSheet.SelectedCell.Expression = formula;

                var sheetView = this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault();

                if (sheetView != null)
                {
                    sheetView.StartEditing(caretOffsetFromEnd: 1);
                }
            }
        }
    }

    private void OnFontSizeKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            if (sender is TextBox tb && double.TryParse(tb.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
            {
                if (DataContext is MainWindowViewModel vm)
                {
                    vm.CurrentFontSize = val;
                    tb.Text = vm.CurrentFontSize.ToString(CultureInfo.InvariantCulture);
                    e.Handled = true;
                    this.Focus();
                }
            }
        }
    }

    private void OnFontSizeLostFocus(object? sender, RoutedEventArgs e)
    {
        if (sender is TextBox tb && DataContext is MainWindowViewModel vm)
        {
            tb.Text = vm.CurrentFontSize.ToString(CultureInfo.InvariantCulture);
        }
    }
}

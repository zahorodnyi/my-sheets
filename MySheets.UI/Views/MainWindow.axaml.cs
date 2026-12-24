using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using Avalonia.VisualTree;
using MySheets.UI.ViewModels;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.Views;

public partial class MainWindow : Window, IUnsavedChangesDialogs
{
    private bool _isCloseConfirmed;

    internal TextBox FormulaBarControl => FormulaBar;
    internal bool IsSheetBlocked => FileErrorPopup.IsVisible || OwnedWindows.Count > 0;
    private SheetView? SheetView => this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault();

    public MainWindow()
    {
        InitializeComponent();
        FileErrorPopup.PropertyChanged += (_, e) =>
        {
            if (e.Property == IsVisibleProperty) SheetView?.UpdateFillHandle();
        };
    }

    protected override void OnDataContextChanged(EventArgs e)
    {
        base.OnDataContextChanged(e);
        if (DataContext is MainWindowViewModel vm)
        {
            vm.Dialogs = this;
        }
    }

    protected override async void OnClosing(WindowClosingEventArgs e)
    {
        base.OnClosing(e);
        if (e.Cancel || _isCloseConfirmed || DataContext is not MainWindowViewModel vm)
        {
            return;
        }

        // Taking focus from the cell editor commits the edit in progress. An open dialog must keep its focus.
        if (OwnedWindows.Count == 0)
        {
            this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault()?.Focus();
        }
        if (!vm.Sheets.Any(sheet => sheet.HasUnsavedChanges))
        {
            return;
        }

        // The window cannot wait for the answer, so it stays open and closes again once confirmed.
        e.Cancel = true;
        try
        {
            if (await vm.ConfirmCloseAllAsync())
            {
                _isCloseConfirmed = true;
                Close();
            }
        }
        catch (Exception ex)
        {
            Debug.WriteLine(ex);
        }
    }

    public async Task<UnsavedChangesChoice> AskToSaveAsync(SheetViewModel sheet, string? saveError)
    {
        if (WindowState == WindowState.Minimized)
        {
            WindowState = WindowState.Normal;
        }
        var choice = new UnsavedChangesDialog(sheet.Name, saveError).ShowDialog<UnsavedChangesChoice>(this);
        SheetView?.UpdateFillHandle();
        try
        {
            return await choice;
        }
        finally
        {
            SheetView?.UpdateFillHandle();
        }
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

            if (files.Count >= 1)
            {
                OpenFile(files[0].Path.LocalPath);
            }
        }
        catch (Exception ex)
        {
            ShowOpenError(ex);
        }
    }

    public void OpenFile(string path)
    {
        try
        {
            (DataContext as MainWindowViewModel)?.LoadData(path);
        }
        catch (Exception ex)
        {
            ShowOpenError(ex);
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
            ShowSaveError(ex);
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
            ShowSaveError(ex);
        }
    }

    private async Task SaveFileAs()
    {
        if (DataContext is MainWindowViewModel { ActiveSheet: { } sheet } vm &&
            await PickSavePathAsync(sheet) is { } path)
        {
            vm.SaveSheet(sheet, path);
        }
    }

    public async Task<string?> PickSavePathAsync(SheetViewModel sheet)
    {
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save Spreadsheet",
            DefaultExtension = "json",
            SuggestedFileName = sheet.Name,
            FileTypeChoices = new[] {
                new FilePickerFileType("JSON Files") { Patterns = new[] { "*.json" } },
                new FilePickerFileType("Excel Workbook") { Patterns = new[] { "*.xlsx" } }
            }
        });
        return file?.Path.LocalPath;
    }

    private void ShowOpenError(Exception ex) =>
        ShowFileError("Couldn't open the file", ex, "The file is damaged or isn't a supported spreadsheet.");

    private void ShowSaveError(Exception ex) =>
        ShowFileError("Couldn't save the file", ex, "The spreadsheet couldn't be written. Try a different name or location.");

    private void ShowFileError(string title, Exception ex, string fallbackMessage)
    {
        Debug.WriteLine(ex);

        FileErrorTitle.Text = $"⚠️ {title}";
        FileErrorMessage.Text = ex switch
        {
            SheetTooLargeException => ex.Message,
            UnauthorizedAccessException => "You don't have permission to use this file or folder.",
            FileNotFoundException or DirectoryNotFoundException =>
                "The file or folder can't be found. It may have been moved or deleted.",
            IOException => "The file can't be accessed. It may be open in another program, or the disk may be full or disconnected.",
            _ => fallbackMessage
        };
        FileErrorPopup.IsVisible = true;

        // The File menu takes focus back while it closes, so wait until it has finished.
        Dispatcher.UIThread.Post(() =>
        {
            if (FileErrorPopup.IsVisible)
            {
                FileErrorOkButton.Focus();
            }
        });
    }

    private void OnFileErrorOkClick(object? sender, RoutedEventArgs e)
    {
        FileErrorPopup.IsVisible = false;

        // Return to the sheet: the File menu that had focus is already closed.
        var sheetView = this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault();
        (sheetView ?? (InputElement)this).Focus();
    }

    private void OnInsertFunctionClick(object? sender, RoutedEventArgs e)
    {
        if (sender is Control control && control.Tag is string functionName)
        {
            if (DataContext is MainWindowViewModel vm && vm.ActiveSheet?.SelectedCell != null)
            {
                string formula = $"={functionName.ToUpperInvariant()}()";

                var sheetView = this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault();

                if (sheetView != null)
                {
                    sheetView.StartEditing(formula, caretOffsetFromEnd: 1);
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

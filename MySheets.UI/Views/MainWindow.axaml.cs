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

public partial class MainWindow : Window, IUnsavedChangesDialogs {
    private static readonly FilePickerFileType JsonFiles = new("JSON Files") { Patterns = ["*.json"] };
    private static readonly FilePickerFileType ExcelFiles = new("Excel Workbook") { Patterns = ["*.xlsx"] };

    private bool _isCloseConfirmed;

    internal bool IsSheetBlocked => FileErrorPopup.IsVisible || OwnedWindows.Count > 0;
    private MainWindowViewModel? ViewModel => DataContext as MainWindowViewModel;
    private SheetView? SheetView => this.GetVisualDescendants().OfType<SheetView>().FirstOrDefault();

    public MainWindow() {
        InitializeComponent();
        AddHandler(KeyDownEvent, OnSaveShortcut, RoutingStrategies.Tunnel);
        FileErrorPopup.PropertyChanged += (_, e) => {
            if (e.Property == IsVisibleProperty) SheetView?.UpdateFillHandle();
        };
    }

    protected override void OnDataContextChanged(EventArgs e) {
        base.OnDataContextChanged(e);
        if (ViewModel is { } vm) vm.Dialogs = this;
    }

    protected override async void OnClosing(WindowClosingEventArgs e) {
        base.OnClosing(e);
        if (e.Cancel || _isCloseConfirmed || ViewModel is not { } vm) return;

        // Taking focus from the cell editor commits the edit in progress. An open dialog must keep its focus.
        if (OwnedWindows.Count == 0) SheetView?.Focus();
        if (!vm.HasUnsavedChanges) return;

        // The window cannot wait for the answer, so it stays open and closes again once confirmed.
        e.Cancel = true;
        try {
            if (await vm.ConfirmCloseAllAsync()) {
                _isCloseConfirmed = true;
                Close();
            }
        }
        catch (Exception ex) {
            Debug.WriteLine(ex);
        }
    }

    public Task<UnsavedChangesChoice> AskToSaveAsync(string? removedSheet, string? saveError) {
        if (WindowState == WindowState.Minimized) WindowState = WindowState.Normal;
        var file = Path.GetFileName(ViewModel?.WorkbookFilePath) ?? "Untitled workbook";
        return ShowSheetDialogAsync<UnsavedChangesChoice>(new UnsavedChangesDialog(file, removedSheet, saveError));
    }

    private async Task<T> ShowSheetDialogAsync<T>(Window dialog) {
        var result = dialog.ShowDialog<T>(this);
        SheetView?.UpdateFillHandle();
        try {
            return await result;
        }
        finally {
            // ShowDialog can complete before Avalonia removes the dialog from OwnedWindows.
            Dispatcher.UIThread.Post(() => SheetView?.UpdateFillHandle());
        }
    }

    private async void OnRenameSheet(object? sender, TappedEventArgs e) {
        if (sender is not Control { DataContext: SheetViewModel sheet } || ViewModel is not { } vm ||
            IsSheetBlocked || SheetView?.TryFinishEditing() == false) return;

        e.Handled = true;
        await ShowSheetDialogAsync<object?>(new RenameSheetDialog(sheet.Name, name => vm.RenameSheet(sheet, name)));
    }

    private async void OnOpenFileClick(object? sender, RoutedEventArgs e) {
        try {
            var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions {
                Title = "Open Spreadsheet",
                FileTypeFilter = [
                    new FilePickerFileType("Supported Files") { Patterns = ["*.json", "*.xlsx"] }, JsonFiles, ExcelFiles
                ]
            });
            if (files.Count > 0) OpenFile(files[0].Path.LocalPath);
        }
        catch (Exception ex) {
            ShowOpenError(ex);
        }
    }

    public async void OpenFile(string path) {
        try {
            if (ViewModel is not { } vm || SheetView?.TryFinishEditing() == false) return;
            if (!File.Exists(path)) throw new FileNotFoundException();
            if (await vm.ConfirmCloseAllAsync()) vm.LoadWorkbook(path);
        }
        catch (Exception ex) {
            ShowOpenError(ex);
        }
    }

    private async void OnSaveShortcut(object? sender, KeyEventArgs e) {
        if (e.Key != Key.S || (e.KeyModifiers & ~KeyModifiers.Shift) is not (KeyModifiers.Control or KeyModifiers.Meta) ||
            FontSizeEditor.IsFocused) return;
        e.Handled = true;
        await SaveAsync(e.KeyModifiers.HasFlag(KeyModifiers.Shift));
    }

    private async void OnSaveClick(object? sender, RoutedEventArgs e) => await SaveAsync(saveAs: false);

    private async void OnSaveAsClick(object? sender, RoutedEventArgs e) => await SaveAsync(saveAs: true);

    private async Task SaveAsync(bool saveAs) {
        if (IsSheetBlocked || ViewModel is not { ActiveSheet: not null } vm || SheetView?.TryFinishEditing() == false) return;
        try {
            var path = saveAs ? null : vm.WorkbookFilePath;
            path ??= await (vm.Dialogs ?? this).PickSavePathAsync();
            if (path != null) vm.SaveWorkbook(path);
        }
        catch (Exception ex) {
            ShowFileError("Couldn't save the file", ex, "The spreadsheet couldn't be written. Try a different name or location.");
        }
    }

    public async Task<string?> PickSavePathAsync() {
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions {
            Title = "Save Spreadsheet",
            DefaultExtension = "json",
            SuggestedFileName = Path.GetFileNameWithoutExtension(ViewModel?.WorkbookFilePath) ?? "Workbook",
            FileTypeChoices = [JsonFiles, ExcelFiles]
        });
        return file?.Path.LocalPath;
    }

    private void ShowOpenError(Exception ex) =>
        ShowFileError("Couldn't open the file", ex, "The file is damaged or isn't a supported spreadsheet.");

    private void ShowFileError(string title, Exception ex, string fallbackMessage) {
        Debug.WriteLine(ex);

        FileErrorTitle.Text = $"⚠️ {title}";
        FileErrorMessage.Text = ex switch {
            SheetTooLargeException => ex.Message,
            UnauthorizedAccessException => "You don't have permission to use this file or folder.",
            FileNotFoundException or DirectoryNotFoundException =>
                "The file or folder can't be found. It may have been moved or deleted.",
            IOException => "The file can't be accessed. It may be open in another program, or the disk may be full or disconnected.",
            _ => fallbackMessage
        };
        FileErrorPopup.IsVisible = true;

        // The File menu takes focus back while it closes, so wait until it has finished.
        Dispatcher.UIThread.Post(() => {
            if (FileErrorPopup.IsVisible) FileErrorOkButton.Focus();
        });
    }

    private void OnFileErrorOkClick(object? sender, RoutedEventArgs e) {
        FileErrorPopup.IsVisible = false;
        // Return to the sheet: the File menu that had focus is already closed.
        (SheetView ?? (InputElement)this).Focus();
    }

    private void OnInsertFunctionClick(object? sender, RoutedEventArgs e) {
        if (sender is MenuItem { Header: string function }) {
            SheetView?.StartEditing($"={function}()", caretOffsetFromEnd: 1);
        }
    }

    private void OnFontSizeKeyDown(object? sender, KeyEventArgs e) {
        if (e.Key != Key.Enter) return;
        if (ViewModel is { } vm &&
            double.TryParse(FontSizeEditor.Text, NumberStyles.Float, CultureInfo.CurrentCulture, out double size)) {
            vm.CurrentFontSize = size;
        }
        e.Handled = true;
        SheetView?.Focus();
    }

    private void OnFontSizeLostFocus(object? sender, RoutedEventArgs e) =>
        FontSizeEditor.Text = ViewModel?.CurrentFontSize.ToString(CultureInfo.CurrentCulture);
}

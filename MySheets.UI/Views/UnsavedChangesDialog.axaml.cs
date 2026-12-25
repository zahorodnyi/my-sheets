using Avalonia.Controls;
using Avalonia.Interactivity;
using MySheets.UI.ViewModels;

namespace MySheets.UI.Views;

public partial class UnsavedChangesDialog : Window
{
    public UnsavedChangesDialog()
    {
        InitializeComponent();
        Opened += (_, _) => (SaveButton.IsDefault ? SaveButton : CancelButton).Focus();
    }

    public UnsavedChangesDialog(string workbookName, string? saveError, string? removedSheet) : this()
    {
        Question.Text = $"Do you want to save the changes to \"{workbookName}\"?";
        if (removedSheet != null)
        {
            Title = "Remove Sheet";
            Question.Text = $"Remove \"{removedSheet}\" from \"{workbookName}\"?";
            Details.Text = "Removing this sheet discards its edits. Choose “Remove and Save” to save the workbook without it.";
            DiscardButton.Content = "Remove";
            SaveButton.Content = "Remove and Save";
            SaveButton.IsDefault = false;
            CancelButton.IsDefault = true;
        }
        SaveError.Text = $"The workbook could not be saved. {saveError}";
        SaveError.IsVisible = saveError != null;
    }

    private void OnSaveClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Save);

    private void OnDiscardClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Discard);

    private void OnCancelClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Cancel);
}

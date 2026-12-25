using Avalonia.Controls;
using Avalonia.Interactivity;
using MySheets.UI.ViewModels;

namespace MySheets.UI.Views;

public partial class UnsavedChangesDialog : Window
{
    public UnsavedChangesDialog()
    {
        InitializeComponent();
        Opened += (_, _) => SaveButton.Focus();
    }

    public UnsavedChangesDialog(string workbookName, string? saveError) : this()
    {
        Question.Text = $"Do you want to save the changes to \"{workbookName}\"?";
        SaveError.Text = $"The workbook could not be saved. {saveError}";
        SaveError.IsVisible = saveError != null;
    }

    private void OnSaveClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Save);

    private void OnDiscardClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Discard);

    private void OnCancelClick(object? sender, RoutedEventArgs e) => Close(UnsavedChangesChoice.Cancel);
}

using System.Threading.Tasks;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.UI.ViewModels;

public enum UnsavedChangesChoice
{
    // The default, so dismissing the dialog without choosing keeps the sheet open.
    Cancel,
    Save,
    Discard
}

public interface IUnsavedChangesDialogs
{
    // Sheet-specific dialogs need a separate answer for each dirty tab.
    bool ConfirmsWholeWorkbook => false;

    /// <param name="sheet">The sheet about to be closed.</param>
    /// <param name="saveError">Why the previous attempt to save failed, if there was one.</param>
    Task<UnsavedChangesChoice> AskToSaveAsync(SheetViewModel sheet, string? saveError);

    /// <returns>The chosen path, or null if the user cancelled.</returns>
    Task<string?> PickSavePathAsync(SheetViewModel sheet);
}

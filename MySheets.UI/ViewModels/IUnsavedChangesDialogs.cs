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
    /// <param name="sheet">The current tab or the tab being removed.</param>
    /// <param name="saveError">Why the previous attempt to save failed, if there was one.</param>
    /// <param name="removingSheet">Saving will exclude this tab and discard its edits.</param>
    Task<UnsavedChangesChoice> AskToSaveAsync(SheetViewModel sheet, string? saveError, bool removingSheet);

    /// <returns>The chosen path, or null if the user cancelled.</returns>
    Task<string?> PickSavePathAsync(SheetViewModel sheet);
}

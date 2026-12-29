using System.Threading.Tasks;

namespace MySheets.UI.ViewModels;

public enum UnsavedChangesChoice {
    // The default, so dismissing the dialog without choosing keeps the sheet open.
    Cancel,
    Save,
    Discard
}

public interface IUnsavedChangesDialogs {
    /// <param name="removedSheet">The tab being removed, if any. Saving excludes it and discards its edits.</param>
    /// <param name="saveError">Why the previous attempt to save failed, if there was one.</param>
    Task<UnsavedChangesChoice> AskToSaveAsync(string? removedSheet, string? saveError);

    /// <returns>The chosen path, or null if the user cancelled.</returns>
    Task<string?> PickSavePathAsync();
}

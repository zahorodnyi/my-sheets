namespace MySheets.Core.Common;

internal class CompositeAction : IUndoableAction {
    public List<IUndoableAction> Actions { get; } = [];

    public void Execute() {
        foreach (var action in Actions) action.Execute();
    }

    public void Undo() {
        for (int i = Actions.Count - 1; i >= 0; i--) Actions[i].Undo();
    }
}

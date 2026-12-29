using MySheets.Core.Domain;
using Node = (MySheets.Core.Domain.Worksheet Sheet, int Row, int Col);

namespace MySheets.Core.Calculation;

public class DependencyGraph {
    private readonly Dictionary<Node, HashSet<Node>> _dependents = new();
    private readonly Dictionary<Node, HashSet<Node>> _dependencies = new();
    private readonly Worksheet _owner;

    internal DependencyGraph(Worksheet owner) => _owner = owner;

    public bool TryAddDependency(int row, int col, Node provider) {
        Node target = (_owner, row, col);
        if (_dependencies.TryGetValue(target, out var inputs) && inputs.Contains(provider)) return true;
        if (target == provider || (_dependents.ContainsKey(target) && Reaches(provider, target))) return false;

        if (inputs == null) _dependencies[target] = inputs = [];
        inputs.Add(provider);
        var dependents = provider.Sheet.DependencyGraph._dependents;
        if (!dependents.TryGetValue(provider, out var outputs)) dependents[provider] = outputs = [];
        outputs.Add(target);
        return true;
    }

    public Node[] GetDependents(int row, int col) =>
        _dependents.TryGetValue((_owner, row, col), out var nodes) ? nodes.ToArray() : [];

    public void ClearDependencies(int row, int col) {
        Node target = (_owner, row, col);
        if (!_dependencies.Remove(target, out var providers)) return;
        foreach (var provider in providers) {
            var dependents = provider.Sheet.DependencyGraph._dependents;
            var consumers = dependents[provider];
            consumers.Remove(target);
            if (consumers.Count == 0) dependents.Remove(provider);
        }
    }

    private static bool Reaches(Node start, Node target) {
        var visited = new HashSet<Node> { start };
        var stack = new Stack<Node>();
        stack.Push(start);
        while (stack.TryPop(out var current)) {
            if (!current.Sheet.DependencyGraph._dependencies.TryGetValue(current, out var inputs)) continue;
            foreach (var input in inputs) {
                if (input == target) return true;
                if (visited.Add(input)) stack.Push(input);
            }
        }
        return false;
    }
}

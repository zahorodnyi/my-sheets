using MySheets.Core.Domain;

namespace MySheets.Core.Calculation;

public class DependencyGraph {
    // Each sheet owns its edges. A node's graph distinguishes equal coordinates on different sheets.
    private readonly record struct Node(DependencyGraph Graph, int Row, int Col);
    private readonly Dictionary<Node, HashSet<Node>> _dependents = new();
    private readonly Dictionary<Node, HashSet<Node>> _dependencies = new();
    private readonly Worksheet? _owner;

    public DependencyGraph() { }
    internal DependencyGraph(Worksheet owner) => _owner = owner;

    public bool TryAddDependency(int row, int col, int depRow, int depCol, out List<(int, int)> cyclePath) =>
        TryAddDependency(row, col, this, depRow, depCol, out cyclePath);

    internal bool TryAddDependency(int row, int col, DependencyGraph source, int depRow, int depCol,
        out List<(int, int)> cyclePath) {
        var target = new Node(this, row, col);
        var provider = new Node(source, depRow, depCol);
        cyclePath = [];
        if ((target == provider || _dependents.ContainsKey(target)) && TryFindCyclePath(target, provider, cyclePath)) {
            return false;
        }

        if (!_dependencies.TryGetValue(target, out var inputs)) _dependencies[target] = inputs = [];
        inputs.Add(provider);
        if (!source._dependents.TryGetValue(provider, out var outputs)) source._dependents[provider] = outputs = [];
        outputs.Add(target);
        return true;
    }

    public IEnumerable<(int, int)> GetDependents(int row, int col) =>
        Dependents(row, col).Where(node => node.Graph == this).Select(node => (node.Row, node.Col));

    internal IEnumerable<(Worksheet Sheet, int Row, int Col)> GetDependentCells(int row, int col) =>
        Dependents(row, col).Select(node => (node.Graph._owner!, node.Row, node.Col));

    private Node[] Dependents(int row, int col) =>
        _dependents.TryGetValue(new Node(this, row, col), out var nodes) ? nodes.ToArray() : [];

    public void ClearDependencies(int row, int col) {
        var target = new Node(this, row, col);
        if (!_dependencies.Remove(target, out var providers)) return;
        foreach (var provider in providers) {
            var dependents = provider.Graph._dependents;
            var consumers = dependents[provider];
            consumers.Remove(target);
            if (consumers.Count == 0) dependents.Remove(provider);
        }
    }

    private static bool TryFindCyclePath(Node target, Node start, List<(int, int)> path) {
        var parents = new Dictionary<Node, Node> { [start] = start };
        var stack = new Stack<Node>();
        stack.Push(start);

        while (stack.TryPop(out var current)) {
            if (current == target) {
                for (var node = target; node != start; node = parents[node]) {
                    path.Add((node.Row, node.Col));
                }
                path.Add((start.Row, start.Col));
                return true;
            }

            if (!current.Graph._dependencies.TryGetValue(current, out var nextNodes)) continue;
            foreach (var node in nextNodes) {
                if (parents.TryAdd(node, current)) stack.Push(node);
            }
        }
        return false;
    }
}

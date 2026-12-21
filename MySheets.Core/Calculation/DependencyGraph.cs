namespace MySheets.Core.Calculation;

public class DependencyGraph {
    private readonly Dictionary<(int, int), HashSet<(int, int)>> _dependents = new();
    private readonly Dictionary<(int, int), HashSet<(int, int)>> _dependencies = new();

    public bool TryAddDependency(int row, int col, int depRow, int depCol, out List<(int, int)> cyclePath) {
        cyclePath = new List<(int, int)>();

        if (row == depRow && col == depCol) {
            cyclePath.Add((row, col));
            return false;
        }

        if (_dependents.ContainsKey((row, col)) && TryFindCyclePath((row, col), (depRow, depCol), cyclePath)) {
            return false;
        }

        if (!_dependencies.ContainsKey((row, col))) {
            _dependencies[(row, col)] = new HashSet<(int, int)>();
        }
        _dependencies[(row, col)].Add((depRow, depCol));

        if (!_dependents.ContainsKey((depRow, depCol))) {
            _dependents[(depRow, depCol)] = new HashSet<(int, int)>();
        }
        _dependents[(depRow, depCol)].Add((row, col));

        return true;
    }

    public IEnumerable<(int, int)> GetDependents(int row, int col) {
        if (_dependents.TryGetValue((row, col), out var dependents)) {
            return dependents.ToArray();
        }
        return Enumerable.Empty<(int, int)>();
    }

    public void ClearDependencies(int row, int col) {
        if (_dependencies.TryGetValue((row, col), out var providers)) {
            foreach (var provider in providers) {
                if (_dependents.TryGetValue(provider, out var consumers)) {
                    consumers.Remove((row, col));
                    if (consumers.Count == 0) _dependents.Remove(provider);
                }
            }
            _dependencies.Remove((row, col));
        }
    }

    private bool TryFindCyclePath((int, int) target, (int, int) start, List<(int, int)> path) {
        var parents = new Dictionary<(int, int), (int, int)> { [start] = start };
        var stack = new Stack<(int, int)>();
        stack.Push(start);

        while (stack.TryPop(out var current)) {
            if (current == target) {
                for (var node = target; node != start; node = parents[node]) {
                    path.Add(node);
                }
                path.Add(start);
                return true;
            }

            if (!_dependencies.TryGetValue(current, out var nextNodes)) continue;
            foreach (var node in nextNodes) {
                if (parents.TryAdd(node, current)) stack.Push(node);
            }
        }
        return false;
    }
}

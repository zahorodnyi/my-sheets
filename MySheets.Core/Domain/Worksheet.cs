using System.Globalization;
using System.Text.RegularExpressions;
using MySheets.Core.Calculation;
using MySheets.Core.Common;

namespace MySheets.Core.Domain;

public partial class Worksheet {
    private readonly Dictionary<(int Row, int Col), Cell> _cells = new();
    // Only formulas whose edges were rejected need to be retried after edits.
    private readonly HashSet<Cell> _blocked = new();

    [GeneratedRegex(@"\$?[A-Za-z]+\$?[1-9][0-9]*:\$?[A-Za-z]+\$?[1-9][0-9]*")]
    private static partial Regex RangeRegex();

    private readonly FormulaEvaluator _evaluator = new();

    public DependencyGraph DependencyGraph { get; private set; } = new();

    public event Action<int, int>? CellStateChanged;

    public IEnumerable<Cell> Cells => _cells.Values;

    public void Clear() {
        _cells.Clear();
        _blocked.Clear();
        DependencyGraph = new DependencyGraph();
    }

    public Cell GetCell(int row, int col) {
        var key = (row, col);
        if (_cells.TryGetValue(key, out var cell)) {
            return cell;
        }
        var newCell = new Cell(row, col);
        _cells[key] = newCell;
        return newCell;
    }

    public bool IsFormulaValid(string formula) =>
        string.IsNullOrEmpty(formula) || !formula.StartsWith('=') || _evaluator.IsValid(formula);

    public void SetCell(int row, int col, string value) {
        var cell = GetCell(row, col);
        DependencyGraph.ClearDependencies(row, col);
        _blocked.Remove(cell);
        cell.Expression = value;
        if (cell.Type == CellType.Formula) UpdateCellInternal(cell);

        CellStateChanged?.Invoke(row, col);
        Recalculate(row, col);
        RecoverCyclicCells();
    }

    private void UpdateCellInternal(Cell cell) {
        if (!_evaluator.IsValid(cell.Expression)) {
            cell.Value = "#ERROR!";
            return;
        }

        var references = CellReferenceUtility.ExtractReferences(cell.Expression)
            .Concat(RangeRegex().Matches(cell.Expression)
                .SelectMany(match => CellReferenceUtility.ParseRange(match.Value)));

        foreach (var (row, col) in references.Distinct()) {
            if (!DependencyGraph.TryAddDependency(cell.Row, cell.Col, row, col, out _)) {
                DependencyGraph.ClearDependencies(cell.Row, cell.Col);
                _blocked.Add(cell);
                cell.Value = "#CYCLE!";
                return;
            }
        }

        cell.Value = _evaluator.Evaluate(cell.Expression, GetCellValue);
    }

    private void RecoverCyclicCells() {
        int remaining = _blocked.Count;
        while (remaining-- > 0 && _blocked.Count > 0) {
            int before = _blocked.Count;
            foreach (var cell in _blocked.ToArray()) {
                _blocked.Remove(cell);
                UpdateCellInternal(cell);
                if (_blocked.Contains(cell)) continue;

                CellStateChanged?.Invoke(cell.Row, cell.Col);
                Recalculate(cell.Row, cell.Col);
            }
            if (_blocked.Count == before) break;
        }
    }

    private void Recalculate(int row, int col) {
        // Count incoming edges within the affected subgraph only. A shorter path
        // to a shared dependent must not trigger it before its other inputs settle.
        var pending = new Dictionary<(int Row, int Col), int> { [(row, col)] = 0 };
        var queue = new Queue<(int Row, int Col)>();
        queue.Enqueue((row, col));
        while (queue.TryDequeue(out var node)) {
            foreach (var next in DependencyGraph.GetDependents(node.Row, node.Col)) {
                if (pending.TryAdd(next, 0)) queue.Enqueue(next);
                pending[next]++;
            }
        }

        queue.Enqueue((row, col));
        while (queue.TryDequeue(out var node)) {
            foreach (var next in DependencyGraph.GetDependents(node.Row, node.Col)) {
                if (--pending[next] != 0) continue;
                var cell = _cells[next];
                cell.Value = _evaluator.Evaluate(cell.Expression, GetCellValue);
                CellStateChanged?.Invoke(cell.Row, cell.Col);
                queue.Enqueue(next);
            }
        }
    }

    private object? GetCellValue(string cellReference) {
        if (!_cells.TryGetValue(CellReferenceUtility.ParseReference(cellReference), out var cell)) return null;
        return cell.Value switch {
            "#CYCLE!" or "#ERROR!" => cell.Value,
            double number => number,
            int integer => (double)integer,
            string text when double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var number) => number,
            _ => null
        };
    }

    public int ActiveCellCount => _cells.Count;
}

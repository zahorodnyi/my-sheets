using MySheets.Core.Calculation;

namespace MySheets.Core.Domain;

public class Worksheet {
    private readonly Dictionary<(int Row, int Col), Cell> _cells = new();
    // Only formulas whose edges were rejected need to be retried after edits.
    private readonly HashSet<Cell> _blocked = new();

    public string Name { get; internal set; } = "Sheet1";
    public Workbook? Workbook { get; internal set; }
    public DependencyGraph DependencyGraph { get; }

    public Worksheet() => DependencyGraph = new DependencyGraph(this);

    public event Action<int, int>? CellStateChanged;

    public IEnumerable<Cell> Cells => _cells.Values;

    public void Clear() => RemoveCells(_ => true);

    public Cell GetCell(int row, int col) {
        var key = (row, col);
        if (_cells.TryGetValue(key, out var cell)) {
            return cell;
        }
        var newCell = new Cell(row, col);
        _cells[key] = newCell;
        return newCell;
    }

    public void RemoveRow(int row) => RemoveCells(key => key.Row == row);

    public void RemoveColumn(int col) => RemoveCells(key => key.Col == col);

    private void RemoveCells(Func<(int Row, int Col), bool> isRemoved) {
        var removed = _cells.Keys.Where(isRemoved).ToArray();
        if (removed.Length == 0) return;

        // Keep references to removed coordinates live in case a value is entered again.
        foreach (var key in removed) {
            DependencyGraph.ClearDependencies(key.Row, key.Col);
            _blocked.Remove(_cells[key]);
            _cells.Remove(key);
        }

        Recalculate(removed);
        RecoverCyclicCells();
    }

    public bool IsFormulaValid(string formula) =>
        string.IsNullOrEmpty(formula) || !formula.StartsWith('=') || FormulaParser.Parse(formula) != null;

    public void SetCell(int row, int col, string value) {
        var cell = GetCell(row, col);
        DependencyGraph.ClearDependencies(row, col);
        _blocked.Remove(cell);
        cell.Expression = value;
        if (cell.Type == CellType.Formula) BindFormula(cell);

        CellStateChanged?.Invoke(row, col);
        Recalculate((row, col));
        RecoverCyclicCells();
    }

    private void BindFormula(Cell cell) {
        var formula = FormulaParser.Parse(cell.Expression);
        if (formula == null) {
            cell.CalculationValue = FormulaValue.Error;
            return;
        }

        foreach (var (name, row, col) in formula.References()) {
            var source = ResolveSheet(name);
            if (source == null) continue;
            if (!DependencyGraph.TryAddDependency(cell.Row, cell.Col, (source, row, col))) {
                DependencyGraph.ClearDependencies(cell.Row, cell.Col);
                _blocked.Add(cell);
                cell.CalculationValue = FormulaValue.Cycle;
                return;
            }
        }

        cell.CalculationValue = Evaluate(formula);
    }

    private void RecoverCyclicCells() {
        if (Workbook == null) {
            RetryBlockedCells();
            return;
        }
        foreach (var sheet in Workbook.Sheets) sheet.RetryBlockedCells();
    }

    private void RetryBlockedCells() {
        if (_blocked.Count == 0) return;
        // Retrying can only add edges, so another pass cannot unblock more formulas.
        foreach (var cell in _blocked.ToArray()) {
            _blocked.Remove(cell);
            BindFormula(cell);
            if (_blocked.Contains(cell)) continue;

            CellStateChanged?.Invoke(cell.Row, cell.Col);
            Recalculate((cell.Row, cell.Col));
        }
    }

    private void Recalculate(params (int Row, int Col)[] changed) {
        // Shared dependents must wait for every affected input, even on unequal paths.
        var pending = changed.ToDictionary(key => (Sheet: this, key.Row, key.Col), _ => 0);
        var queue = new Queue<(Worksheet Sheet, int Row, int Col)>(pending.Keys);
        while (queue.TryDequeue(out var node)) {
            foreach (var next in node.Sheet.DependencyGraph.GetDependents(node.Row, node.Col)) {
                if (pending.TryAdd(next, 0)) queue.Enqueue(next);
                pending[next]++;
            }
        }

        foreach (var key in changed) queue.Enqueue((this, key.Row, key.Col));
        while (queue.TryDequeue(out var node)) {
            foreach (var next in node.Sheet.DependencyGraph.GetDependents(node.Row, node.Col)) {
                if (--pending[next] != 0) continue;
                var cell = next.Sheet._cells[(next.Row, next.Col)];
                cell.CalculationValue = FormulaParser.Parse(cell.Expression) is { } formula
                    ? next.Sheet.Evaluate(formula) : FormulaValue.Error;
                next.Sheet.CellStateChanged?.Invoke(cell.Row, cell.Col);
                queue.Enqueue(next);
            }
        }
    }

    private FormulaValue Evaluate(Expression formula) =>
        FormulaEvaluator.Evaluate(formula, GetCellValue, name => ResolveSheet(name) != null);

    private Worksheet? ResolveSheet(string? name) => name == null ? this : Workbook?.GetSheet(name);

    private FormulaValue GetCellValue(string? name, int row, int col) {
        var sheet = ResolveSheet(name);
        if (sheet == null) return FormulaValue.Error;
        return sheet._cells.TryGetValue((row, col), out var cell) ? cell.CalculationValue : default;
    }
}

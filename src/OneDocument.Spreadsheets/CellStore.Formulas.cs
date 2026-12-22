using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Spreadsheets;

// Formulas that reach over several cells. A shared formula keeps its text on one cell (the master) and the others only name the
// group; an array formula or data table sits on its first cell and names a range (ECMA-376 Part 1 §18.3.1.40). An edit of one cell
// must not leave the others without their formula, or the sheet with a structure Excel rejects.
public sealed partial class CellStore
{
    // Built on the first edit that needs them, then kept up to date by SetFormula. Entries may be stale (the cell was changed or
    // removed since), so every use reads the cell's current formula.
    private Dictionary<int, (HashSet<long> Cells, HashSet<long> Masters)>? _sharedCells;
    private Dictionary<long, CellRange>? _blockAnchors;

    /// <summary>The sheet the store belongs to; gives the limits and the sheet name for errors.</summary>
    internal Worksheet? Owner { get; set; }

    private OfficeLimits Limits => Owner?.Workbook.Limits ?? OfficeLimits.Default;

    private static bool IsMaster(CellFormula? f) => f is { Kind: CellFormulaKind.Shared, Text.Length: > 0, SharedIndex: >= 0 };

    // True when the new record is the group's own master again with other text (a rewrite of the whole group's formula).
    private static bool RedefinesGroup(CellFormula master, CellFormula? replacement) =>
        IsMaster(replacement) && replacement!.SharedIndex == master.SharedIndex && string.Equals(replacement.Reference, master.Reference, StringComparison.Ordinal);

    private static bool Covers(string? reference, int row, int column) =>
        reference is not null && CellRange.TryParse(reference, out CellRange range) && range.Contains(new CellAddress(row, column));

    private static (int Row, int Column) Position(long key) => ((int)(key >> 14), (int)(key & 0x3FFF) + 1);

    private DefectLocation At(int row, int column) => DefectLocation.InCell(Owner?.Name ?? "?", new CellAddress(row, column).ToString());

    /// <summary>The formula text as it reads <paramref name="rowDelta"/> rows and <paramref name="columnDelta"/> columns away, or null when it cannot be parsed.</summary>
    internal static string? TranslateFormula(string text, int rowDelta, int columnDelta, OfficeLimits limits)
    {
        if (rowDelta == 0 && columnDelta == 0)
        {
            return text;
        }

        return FormulaParser.TryParse(text, out FormulaNode? node, out _, new FormulaParserOptions { Limits = limits }) && node is not null
            ? FormulaPrinter.Print(FormulaTranslator.Translate(node, rowDelta, columnDelta))
            : null;
    }

    private void EnsureReachIndex()
    {
        if (_sharedCells is not null)
        {
            return;
        }

        _sharedCells = [];
        _blockAnchors = [];
        foreach (RowData r in _rows)
        {
            if (r.Formulas is null)
            {
                continue;
            }

            for (int i = 0; i < r.Count; i++)
            {
                if (r.Formulas[i] != 0)
                {
                    IndexFormula(r.Row, r.Cols[i] + 1, _formulas[r.Formulas[i] - 1]);
                }
            }
        }
    }

    private void IndexFormula(int row, int column, CellFormula f)
    {
        if (_sharedCells is null)
        {
            return;
        }

        if (f.Kind == CellFormulaKind.Shared && f.SharedIndex >= 0)
        {
            if (!_sharedCells.TryGetValue(f.SharedIndex, out var group))
            {
                _sharedCells[f.SharedIndex] = group = ([], []);
            }

            group.Cells.Add(ExtraKey(row, column));
            if (IsMaster(f))
            {
                group.Masters.Add(ExtraKey(row, column));
            }
        }
        else if (f.Kind is CellFormulaKind.Array or CellFormulaKind.DataTable && f.Reference is { } rf && CellRange.TryParse(rf, out CellRange range)
            && (range.RowCount > 1 || range.ColumnCount > 1))
        {
            _blockAnchors![ExtraKey(row, column)] = range;
        }
    }

    // The cells that currently belong to a shared group, or only its masters, in row then column order.
    private List<(int Row, int Column, CellFormula Formula)> SharedGroup(int sharedIndex, bool mastersOnly)
    {
        EnsureReachIndex();
        var result = new List<(int, int, CellFormula)>();
        if (_sharedCells!.TryGetValue(sharedIndex, out var group))
        {
            HashSet<long> set = mastersOnly ? group.Masters : group.Cells;
            long[] keys = [.. set];
            Array.Sort(keys);
            foreach (long key in keys)
            {
                (int row, int column) = Position(key);
                if (GetFormula(row, column) is { Kind: CellFormulaKind.Shared } f && f.SharedIndex == sharedIndex && (!mastersOnly || IsMaster(f)))
                {
                    result.Add((row, column, f));
                }
                else
                {
                    set.Remove(key);
                }
            }
        }

        return result;
    }

    // The master a cell of the group reads its formula from: the last one whose range holds the cell, else the last one (the reading
    // the calculation and the binary writers use).
    private static bool TryFindMaster(List<(int Row, int Column, CellFormula Formula)> masters, int row, int column, out (int Row, int Column, CellFormula Formula) master)
    {
        master = default;
        for (int i = masters.Count - 1; i >= 0; i--)
        {
            if (Covers(masters[i].Formula.Reference, row, column))
            {
                master = masters[i];
                return true;
            }
        }

        if (masters.Count == 0)
        {
            return false;
        }

        master = masters[^1];
        return true;
    }

    // Before the master at (row, column) is replaced or removed, every other cell of its group gets its own ordinary formula. Cached
    // values stay: what each cell computes does not change.
    private void DetachSharedGroup(int sharedIndex, int row, int column)
    {
        List<(int Row, int Column, CellFormula Formula)> group = SharedGroup(sharedIndex, mastersOnly: false);
        List<(int Row, int Column, CellFormula Formula)> masters = SharedGroup(sharedIndex, mastersOnly: true);
        var trees = new Dictionary<CellFormula, FormulaNode>();
        var changes = new List<(int Row, int Column, CellFormula Formula)>(group.Count);
        foreach ((int r, int c, CellFormula f) in group)
        {
            if (r == row && c == column)
            {
                continue;
            }

            string? text = f.Text;
            if (text.Length == 0)
            {
                if (!TryFindMaster(masters, r, c, out var m))
                {
                    continue;
                }

                if (!trees.TryGetValue(m.Formula, out FormulaNode? tree))
                {
                    if (!FormulaParser.TryParse(m.Formula.Text, out tree, out _, new FormulaParserOptions { Limits = Limits }) || tree is null)
                    {
                        throw new OfficeUnsupportedException("changing the master of a shared formula whose text cannot be read", At(m.Row, m.Column));
                    }

                    trees[m.Formula] = tree;
                }

                text = FormulaPrinter.Print(FormulaTranslator.Translate(tree, r - m.Row, c - m.Column));
            }

            changes.Add((r, c, new CellFormula(text, CellFormulaKind.Normal, null, -1, f.RawAttributes)));
        }

        foreach ((int r, int c, CellFormula f) in changes)
        {
            SetFormulaCore(r, c, f);
        }
    }

    /// <summary>
    /// Checks a formula a caller is about to put into a cell, and returns the record to store. A record copied from another cell
    /// becomes an ordinary formula where keeping its kind would give the group a second master or a member outside it. A cell inside
    /// an array formula or data table is refused; a cell inside a dynamic array's spill range stops the spill.
    /// </summary>
    internal CellFormula PrepareFormula(int row, int column, CellFormula formula)
    {
        CellFormula? current = GetFormula(row, column);
        if (formula.Kind == CellFormulaKind.Shared)
        {
            formula = PrepareShared(row, column, current, formula);
        }
        else if (formula.Kind is CellFormulaKind.Array or CellFormulaKind.DataTable
            && formula.Reference is { } reference && !string.Equals(current?.Reference, reference, StringComparison.Ordinal)
            && CellRange.TryParse(reference, out CellRange range) && (range.TopLeft.Row != row || range.TopLeft.Column != column))
        {
            throw new OfficeUnsupportedException("an array formula or data table on a cell that is not the first cell of its range", At(row, column));
        }

        if (current is null)
        {
            LeaveBlocks(row, column);
        }

        return formula;
    }

    private CellFormula PrepareShared(int row, int column, CellFormula? current, CellFormula formula)
    {
        if (formula.Text.Length > 0 && IsMaster(current) && RedefinesGroup(current!, formula))
        {
            return formula;
        }

        List<(int Row, int Column, CellFormula Formula)> masters = SharedGroup(formula.SharedIndex, mastersOnly: true);
        masters.RemoveAll(m => m.Row == row && m.Column == column);
        bool found = TryFindMaster(masters, row, column, out var master);
        if (formula.Text.Length > 0)
        {
            return !found && formula.SharedIndex >= 0 && Covers(formula.Reference, row, column)
                ? formula
                : new CellFormula(formula.Text, CellFormulaKind.Normal, null, -1, formula.RawAttributes);
        }

        if (found && Covers(master.Formula.Reference, row, column))
        {
            return formula;
        }

        // Outside the group (or the group's own master): the cell gets the formula as it reads there, as a copy in Excel does.
        if (!found)
        {
            if (!IsMaster(current) || current!.SharedIndex != formula.SharedIndex)
            {
                throw new OfficeUnsupportedException("a shared formula cell without a master on the sheet", At(row, column));
            }

            master = (row, column, current);
        }

        string text = TranslateFormula(master.Formula.Text, row - master.Row, column - master.Column, Limits)
            ?? throw new OfficeUnsupportedException("copying a shared formula whose text cannot be read", At(master.Row, master.Column));
        return new CellFormula(text, CellFormulaKind.Normal, null, -1, formula.RawAttributes);
    }

    // A cell that is about to get its first formula must not sit inside another formula's range.
    internal void LeaveBlocks(int row, int column)
    {
        EnsureReachIndex();
        if (_blockAnchors!.Count == 0)
        {
            return;
        }

        var spills = new List<(int Row, int Column, CellFormula Formula, CellRange Range)>();
        foreach ((long key, CellRange indexed) in _blockAnchors)
        {
            (int r, int c) = Position(key);
            // The index may be stale, so a hit is checked against the cell's formula as it is now.
            if ((r == row && c == column) || !indexed.Contains(new CellAddress(row, column))
                || GetFormula(r, c) is not { Kind: CellFormulaKind.Array or CellFormulaKind.DataTable } f
                || f.Reference is null || !CellRange.TryParse(f.Reference, out CellRange range) || !range.Contains(new CellAddress(row, column)))
            {
                continue;
            }

            if (f.Kind == CellFormulaKind.DataTable || !Calc.CalcGraph.IsDynamicArray(this, r, c))
            {
                string what = f.Kind == CellFormulaKind.DataTable ? "data table" : "array formula";
                throw new OfficeUnsupportedException("changing part of the " + what + " in " + f.Reference, At(row, column));
            }

            spills.Add((r, c, f, range));
        }

        foreach ((int r, int c, CellFormula f, CellRange range) in spills)
        {
            CollapseSpill(r, c, f, range);
        }
    }

    // What a blocked spill looks like: the formula keeps only its own cell and the cells it had filled are empty again.
    private void CollapseSpill(int row, int column, CellFormula formula, CellRange range)
    {
        var filled = new List<(int Row, int Column, int Style)>();
        foreach (RowData r in _rows)
        {
            if (r.Row < range.TopLeft.Row || r.Row > range.BottomRight.Row)
            {
                continue;
            }

            for (int i = 0; i < r.Count; i++)
            {
                int c = r.Cols[i] + 1;
                if (c >= range.TopLeft.Column && c <= range.BottomRight.Column && (r.Row != row || c != column) && (r.Kinds[i] & RowData.HasFormulaBit) == 0)
                {
                    filled.Add((r.Row, c, r.Styles[i]));
                }
            }
        }

        foreach ((int r, int c, int style) in filled)
        {
            if (style == 0 && GetExtras(r, c) is null)
            {
                RemoveCell(r, c);
            }
            else
            {
                SetValue(r, c, default);
            }
        }

        SetFormulaCore(row, column, formula with { Reference = new CellAddress(row, column).ToString() });
    }
}

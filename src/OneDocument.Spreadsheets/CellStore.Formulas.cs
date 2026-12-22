using System.Diagnostics.CodeAnalysis;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Spreadsheets;

// The Excel file about to be written; each can hold different things.
internal enum ExcelTarget
{
    Xlsx,
    Xlsb,
    Xls,
}

// Formulas that reach over several cells. A shared formula keeps its text on one cell (the master) and the others only name the
// group; an array formula or data table sits on its first cell and names a range (ECMA-376 Part 1 §18.3.1.40). An edit of one cell
// must not leave the others without their formula, or the sheet with a structure Excel rejects.
public sealed partial class CellStore
{
    // Built on the first edit that needs them, then kept up to date by SetFormula. Entries may be stale (the cell was changed or
    // removed since), so every use reads the cell's current formula.
    private Dictionary<int, (HashSet<long> Cells, HashSet<long> Masters)>? _sharedCells;
    private Dictionary<long, CellRange>? _blockAnchors;

    // Cells whose formula was given in a state that Excel cannot store. A later edit may still put it right, so nothing is refused
    // until an Excel file is about to be written (see Settle).
    private HashSet<long>? _unsettled;

    // Cells given a formula while they lie inside an array formula or data table that starts elsewhere. Excel refuses that edit
    // and cannot open a file that holds it; a later edit may still take the formula or the array away.
    private HashSet<long>? _inBlock;

    // Shared formulas given while another group already used their index: written as ordinary formulas, kept here so that their
    // members, which arrive one by one, take their text from them and not from the other group.
    private List<(int SharedIndex, CellRange Range, int Row, int Column, string Text)>? _detached;

    // Member records stored as ordinary formulas, in case the group they belong to turns out to arrive after them.
    private List<(int SharedIndex, int Row, int Column, string Text)>? _copies;

    /// <summary>The sheet the store belongs to; gives the limits and the sheet name for errors.</summary>
    internal Worksheet? Owner { get; set; }

    private OfficeLimits Limits => Owner?.Workbook.Limits ?? OfficeLimits.Default;

    private static bool IsMaster(CellFormula? f) => f is { Kind: CellFormulaKind.Shared, Text.Length: > 0, SharedIndex: >= 0 };

    // True when the new record is the group's own master again with other text (a rewrite of the whole group's formula): the same
    // range, or a larger one that still holds every cell of the old one.
    private static bool RedefinesGroup(CellFormula master, CellFormula? replacement) =>
        IsMaster(replacement) && replacement!.SharedIndex == master.SharedIndex
        && (string.Equals(replacement.Reference, master.Reference, StringComparison.Ordinal)
            || (CellRange.TryParse(master.Reference, out CellRange before) && CellRange.TryParse(replacement.Reference, out CellRange after)
                && after.Contains(before.TopLeft) && after.Contains(before.BottomRight)));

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

        return TryParseStored(text, limits, out FormulaNode? node)
            ? FormulaPrinter.Print(FormulaTranslator.Translate(node, rowDelta, columnDelta))
            : null;
    }

    // A formula already in a workbook is read with at least the default limits: a caller who lowered them bounds what may be
    // added, not which existing formulas can be moved.
    private static bool TryParseStored(string text, OfficeLimits limits, [NotNullWhen(true)] out FormulaNode? node)
    {
        var options = new FormulaParserOptions
        {
            Limits = new OfficeLimits
            {
                MaxFormulaLength = Math.Max(limits.MaxFormulaLength, OfficeLimits.DefaultMaxFormulaLength),
                MaxFormulaDepth = Math.Max(limits.MaxFormulaDepth, OfficeLimits.DefaultMaxFormulaDepth),
            },
        };
        return FormulaParser.TryParse(text, out node, out _, options) && node is not null;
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
                    if (!TryParseStored(m.Formula.Text, Limits, out tree))
                    {
                        // Without its text the cell cannot get a formula of its own. It stays a member; if the group is left without
                        // a master, writing the file is refused.
                        MarkUnsettled(r, c);
                        continue;
                    }

                    trees[m.Formula] = tree;
                }

                text = FormulaPrinter.Print(FormulaTranslator.Translate(tree!, r - m.Row, c - m.Column));
            }

            changes.Add((r, c, new CellFormula(text, CellFormulaKind.Normal, null, -1, f.RawAttributes)));
        }

        foreach ((int r, int c, CellFormula f) in changes)
        {
            SetFormulaCore(r, c, f);
        }
    }

    /// <summary>
    /// Returns the record to store for a formula a caller is about to put into a cell. A record copied from another cell becomes an
    /// ordinary formula where keeping its kind would give the group a second master or a member outside it. An array or data
    /// table record is handled by PrepareBlock. A cell inside a dynamic array's spill range stops the spill. A shared cell whose
    /// master is not there, or a formula inside another array or table, is remembered and checked when the file is written,
    /// because a later edit may put it right.
    /// </summary>
    internal CellFormula PrepareFormula(int row, int column, CellFormula formula)
    {
        CellFormula? current = GetFormula(row, column);
        if (formula.Kind == CellFormulaKind.Shared)
        {
            formula = PrepareShared(row, column, current, formula);
        }
        else if (formula.Kind is CellFormulaKind.Array or CellFormulaKind.DataTable
            && formula.Reference is { } reference && CellRange.TryParse(reference, out CellRange range))
        {
            formula = PrepareBlock(row, column, current, formula, range);
        }

        if (current is null)
        {
            LeaveBlocks(row, column);
        }

        if (TryFindBlock(row, column, tables: true, out _, out _))
        {
            (_inBlock ??= []).Add(ExtraKey(row, column));
        }

        return formula;
    }

    // An array formula or data table given to a cell. An array copied from elsewhere (its range does not start at this cell)
    // shrinks to the cell it lands in: Excel cannot open it otherwise. A data table copied that way opens and is kept, as is a
    // one-cell table's existing move. A new range replaces the formulas of the other cells in it, as entering it in Excel does.
    private CellFormula PrepareBlock(int row, int column, CellFormula? current, CellFormula formula, CellRange range)
    {
        bool single = range.RowCount == 1 && range.ColumnCount == 1;
        bool changed = current?.Kind != formula.Kind || !string.Equals(current.Reference, formula.Reference, StringComparison.Ordinal);
        bool inside = TryFindBlock(row, column, tables: true, out _, out _);
        if (range.TopLeft.Row != row || range.TopLeft.Column != column)
        {
            bool move = formula.Kind == CellFormulaKind.Array ? !inside : single && !range.Contains(new CellAddress(row, column));
            return changed && move ? formula with { Reference = new CellAddress(row, column).ToString() } : formula;
        }

        if (!single && !inside)
        {
            ReplaceFormulas(row, column, range, all: changed);
        }

        return formula;
    }

    // Removes the formula and stale result of the other cells in a range; with all false only of those a caller put there.
    private void ReplaceFormulas(int row, int column, CellRange range, bool all)
    {
        var cells = new List<(int Row, int Column)>();
        foreach (RowData r in _rows)
        {
            if (r.Row < range.TopLeft.Row || r.Row > range.BottomRight.Row)
            {
                continue;
            }

            for (int i = 0; i < r.Count; i++)
            {
                int c = r.Cols[i] + 1;
                if (c >= range.TopLeft.Column && c <= range.BottomRight.Column && (r.Row != row || c != column)
                    && (r.Kinds[i] & RowData.HasFormulaBit) != 0 && (all || (_inBlock?.Contains(ExtraKey(r.Row, c)) ?? false)))
                {
                    cells.Add((r.Row, c));
                }
            }
        }

        foreach ((int r, int c) in cells)
        {
            if (GetFormula(r, c) is { Kind: CellFormulaKind.Array, Reference: { } spill } spilling && Calc.CalcGraph.IsDynamicArray(this, r, c)
                && CellRange.TryParse(spill, out CellRange filled))
            {
                CollapseSpill(r, c, spilling, filled);
            }

            SetFormula(r, c, null);
            SetValue(r, c, default);
            RemoveDynamicMark(r, c);
        }
    }

    // Without its formula a cell must not keep the pointer to the dynamic-array metadata.
    private void RemoveDynamicMark(int row, int column)
    {
        CellExtras? extras = GetExtras(row, column);
        int at = extras?.Attributes?.IndexOf(" cm=\"", StringComparison.Ordinal) ?? -1;
        if (at >= 0)
        {
            int end = extras!.Attributes!.IndexOf('"', at + 5);
            string rest = extras.Attributes.Remove(at, end - at + 1);
            SetExtras(row, column, new CellExtras { Attributes = rest.Length == 0 ? null : rest, Children = extras.Children });
        }
    }

    // The legacy array formula or data table that holds a cell and starts at another one. A dynamic array is not one: a formula
    // in its spill range blocks the spill.
    private bool TryFindBlock(int row, int column, bool tables, out CellAddress anchor, out CellRange range)
    {
        EnsureReachIndex();
        var cell = new CellAddress(row, column);
        foreach ((long key, CellRange indexed) in _blockAnchors!)
        {
            (int r, int c) = Position(key);
            // The index may be stale, so a hit is checked against the cell's formula as it is now.
            if ((r != row || c != column) && indexed.Contains(cell)
                && GetFormula(r, c) is { Kind: CellFormulaKind.Array or CellFormulaKind.DataTable } f
                && (tables || f.Kind == CellFormulaKind.Array)
                && f.Reference is not null && CellRange.TryParse(f.Reference, out range) && range.Contains(cell)
                && range.TopLeft.Row == r && range.TopLeft.Column == c
                && !(f.Kind == CellFormulaKind.Array && Calc.CalcGraph.IsDynamicArray(this, r, c)))
            {
                anchor = new CellAddress(r, c);
                return true;
            }
        }

        anchor = default;
        range = default;
        return false;
    }

    /// <summary>Marks every formula that lies inside an array formula or data table, for a sheet just filled by copying another.</summary>
    internal void MarkFormulasInBlocks()
    {
        EnsureReachIndex();
        foreach ((long key, CellRange range) in _blockAnchors!)
        {
            (int anchorRow, int anchorColumn) = Position(key);
            if (GetFormula(anchorRow, anchorColumn) is not { Kind: CellFormulaKind.Array or CellFormulaKind.DataTable })
            {
                continue;
            }

            // Only the rows the range covers, so a sheet with many arrays is not searched once per formula.
            for (int row = range.TopLeft.Row; row <= range.BottomRight.Row; row++)
            {
                if (FindRow(row) is not { } r)
                {
                    continue;
                }

                for (int i = 0; i < r.Count; i++)
                {
                    int column = r.Cols[i] + 1;
                    if (column >= range.TopLeft.Column && column <= range.BottomRight.Column && (r.Kinds[i] & RowData.HasFormulaBit) != 0
                        && TryFindBlock(row, column, tables: true, out _, out _))
                    {
                        (_inBlock ??= []).Add(ExtraKey(row, column));
                    }
                }
            }
        }
    }

    // The binary (BIFF8) writer turns every cell of an array or table into a reference to it, and the XLSB writer stores a data
    // table as its values, so those files can be opened; only what would not is refused.
    private void RefuseFormulasInBlocks(ExcelTarget target)
    {
        if (_inBlock is null || target == ExcelTarget.Xls)
        {
            return;
        }

        long[] keys = [.. _inBlock];
        Array.Sort(keys);
        foreach (long key in keys)
        {
            (int row, int column) = Position(key);
            if (GetFormula(row, column) is not null
                && TryFindBlock(row, column, tables: target == ExcelTarget.Xlsx, out CellAddress anchor, out CellRange range))
            {
                string kind = GetFormula(anchor.Row, anchor.Column)!.Kind == CellFormulaKind.Array ? "array formula" : "data table";
                throw new OfficeUnsupportedException(
                    "saving a formula in " + new CellAddress(row, column) + ", inside the " + kind + " at " + anchor + " (" + range + "),", At(row, column));
            }
        }
    }

    private CellFormula PrepareShared(int row, int column, CellFormula? current, CellFormula formula)
    {
        if (formula.Text.Length > 0 && IsMaster(current) && RedefinesGroup(current!, formula))
        {
            return formula;
        }

        List<(int Row, int Column, CellFormula Formula)> masters = SharedGroup(formula.SharedIndex, mastersOnly: true);
        masters.RemoveAll(m => m.Row == row && m.Column == column);
        var here = new CellAddress(row, column);
        if (formula.Text.Length > 0)
        {
            bool coversSelf = CellRange.TryParse(formula.Reference, out CellRange own) && own.Contains(here);
            if (masters.Count == 0 && formula.SharedIndex >= 0 && coversSelf)
            {
                return formula;
            }

            if (coversSelf)
            {
                Detach(formula.SharedIndex, own, row, column, formula.Text);
            }

            return Ordinary(formula.Text, formula);
        }

        if (masters.Exists(m => Covers(m.Formula.Reference, row, column)))
        {
            return formula;
        }

        if (TryTranslateDetached(formula.SharedIndex, row, column, out string? translated))
        {
            return Ordinary(translated, formula);
        }

        // Outside the group (or the group's own master): the cell gets the formula as it reads there, as a copy in Excel does.
        (int Row, int Column, CellFormula Formula) master;
        if (masters.Count > 0)
        {
            master = masters[^1];
        }
        else if (IsMaster(current) && current!.SharedIndex == formula.SharedIndex)
        {
            master = (row, column, current);
        }
        else
        {
            // The master may still be on its way.
            MarkUnsettled(row, column);
            return formula;
        }

        if (TranslateFormula(master.Formula.Text, row - master.Row, column - master.Column, Limits) is not { } text)
        {
            MarkUnsettled(row, column);
            return formula;
        }

        (_copies ??= []).Add((formula.SharedIndex, row, column, text));
        return Ordinary(text, formula);
    }

    private static CellFormula Ordinary(string text, CellFormula from) => new(text, CellFormulaKind.Normal, null, -1, from.RawAttributes);

    private void Detach(int sharedIndex, CellRange range, int row, int column, string text)
    {
        (_detached ??= []).Add((sharedIndex, range, row, column, text));
        if (_copies is null)
        {
            return;
        }

        // Members given before this master took their text from the other group.
        foreach ((int si, int r, int c, string copied) in _copies)
        {
            if (si == sharedIndex && range.Contains(new CellAddress(r, c)) && GetFormula(r, c) is { Kind: CellFormulaKind.Normal } f && f.Text == copied
                && TranslateFormula(text, r - row, c - column, Limits) is { } own)
            {
                SetFormulaCore(r, c, f with { Text = own });
            }
        }
    }

    private bool TryTranslateDetached(int sharedIndex, int row, int column, [NotNullWhen(true)] out string? text)
    {
        text = null;
        for (int i = (_detached?.Count ?? 0) - 1; i >= 0 && text is null; i--)
        {
            (int si, CellRange range, int r, int c, string master) = _detached![i];
            if (si == sharedIndex && range.Contains(new CellAddress(row, column)) && GetFormula(r, c) is { Kind: CellFormulaKind.Normal } f && f.Text == master)
            {
                text = TranslateFormula(master, row - r, column - c, Limits);
            }
        }

        return text is not null;
    }

    // A cell that is about to get its first formula stops the spill of a dynamic array around it. A legacy array formula
    // or data table around it is left alone; saving refuses the formula while it is inside (see RefuseFormulasInBlocks).
    private void LeaveBlocks(int row, int column)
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
                || f.Reference is null || !CellRange.TryParse(f.Reference, out CellRange range) || !range.Contains(new CellAddress(row, column))
                || range.TopLeft.Row != r || range.TopLeft.Column != c)
            {
                continue;
            }

            if (f.Kind == CellFormulaKind.Array && Calc.CalcGraph.IsDynamicArray(this, r, c))
            {
                spills.Add((r, c, f, range));
            }
        }

        foreach ((int r, int c, CellFormula f, CellRange range) in spills)
        {
            CollapseSpill(r, c, f, range);
        }
    }

    private void MarkUnsettled(int row, int column) => (_unsettled ??= []).Add(ExtraKey(row, column));

    /// <summary>Takes over the cells still to be checked from the store this one is a copy of.</summary>
    internal void AdoptUnsettled(CellStore source)
    {
        if (source._unsettled is { } cells)
        {
            (_unsettled ??= []).UnionWith(cells);
        }
    }

    /// <summary>
    /// Run before the sheet goes into an Excel file: gives the shared cells whose master arrived late or went away a formula they
    /// can keep, and refuses those that are left without one.
    /// </summary>
    /// <exception cref="OfficeUnsupportedException">A shared formula cell has no master, or a formula was put inside an array formula or data table.</exception>
    internal void Settle(ExcelTarget target)
    {
        RefuseFormulasInBlocks(target);
        if (_unsettled is null)
        {
            return;
        }

        long[] keys = [.. _unsettled];
        Array.Sort(keys);
        foreach (long key in keys)
        {
            (int row, int column) = Position(key);
            if (GetFormula(row, column) is { Kind: CellFormulaKind.Shared, Text.Length: 0 } formula)
            {
                SettleMember(row, column, formula);
            }
        }
    }

    private void SettleMember(int row, int column, CellFormula formula)
    {
        List<(int Row, int Column, CellFormula Formula)> masters = SharedGroup(formula.SharedIndex, mastersOnly: true);
        if (masters.Exists(m => Covers(m.Formula.Reference, row, column)))
        {
            return;
        }

        if (TryTranslateDetached(formula.SharedIndex, row, column, out string? text))
        {
            SetFormulaCore(row, column, Ordinary(text, formula));
            return;
        }

        if (masters.Count == 0)
        {
            throw new OfficeUnsupportedException("saving a shared formula cell without a master on the sheet", At(row, column));
        }

        (int r, int c, CellFormula master) = masters[^1];
        if (TranslateFormula(master.Text, row - r, column - c, Limits) is { } translated)
        {
            SetFormulaCore(row, column, Ordinary(translated, formula));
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

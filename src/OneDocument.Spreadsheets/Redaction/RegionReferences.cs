using System.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.IO;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Spreadsheets;

// A block of cells on one sheet, one-based and inclusive.
internal readonly record struct SheetArea(int Sheet, int Row1, int Column1, int Row2, int Column2);

// A table as the region code needs it.
internal sealed record RegionTable(string Name, int Sheet, int Row1, int Column1, int Row2, int Column2, int HeaderRows, int TotalsRows, List<string> Columns);

// A reference into another workbook, whose values this file caches.
internal readonly record struct ExternalArea(string Workbook, string Sheet, int Row1, int Column1, int Row2, int Column2);

// Which cells a formula, a defined name or a table stands for, and whether any of them is one a region takes away. Every cache in the
// workbook is judged by this one answer. A reference that cannot be told (INDIRECT, OFFSET, a broken formula) counts as touching.
internal sealed class RegionReferences
{
    private const int MaxNameDepth = 32;

    private readonly Dictionary<int, List<CellRangeRegion>> _regions = [];
    private readonly Dictionary<int, Dictionary<int, SortedSet<int>>> _dependents = [];
    private readonly Dictionary<string, FormulaNode?> _parsed = new(StringComparer.Ordinal);
    private readonly OfficeLimits _limits;

    public RegionReferences(OfficeLimits limits) => _limits = limits;

    public List<string> Sheets { get; } = [];

    // Keyed by the sheet the name belongs to (-1 for the workbook) and the name in upper case.
    public Dictionary<(int Sheet, string Name), string> Names { get; } = [];

    public Dictionary<string, RegionTable> Tables { get; } = new(StringComparer.OrdinalIgnoreCase);

    public int SheetIndex(string name) => Sheets.FindIndex(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase));

    public void AddRegion(int sheet, CellRangeRegion region)
    {
        if (!_regions.TryGetValue(sheet, out List<CellRangeRegion>? list))
        {
            _regions[sheet] = list = [];
        }

        list.Add(region);
    }

    // A cell that holds something computed from a removed cell.
    public bool AddDependent(int sheet, int row, int column)
    {
        if (!_dependents.TryGetValue(sheet, out Dictionary<int, SortedSet<int>>? columns))
        {
            _dependents[sheet] = columns = [];
        }

        if (!columns.TryGetValue(column, out SortedSet<int>? rows))
        {
            columns[column] = rows = [];
        }

        return rows.Add(row);
    }

    public bool Removed(int sheet, int row, int column) => _regions.TryGetValue(sheet, out List<CellRangeRegion>? list) && list.Exists(r => r.Contains(row, column));

    // Is any of these cells removed, or computed from a removed one?
    public bool Dirty(SheetArea a)
    {
        if (_regions.TryGetValue(a.Sheet, out List<CellRangeRegion>? list) && list.Exists(r => r.Intersects(a.Row1, a.Column1, a.Row2, a.Column2)))
        {
            return true;
        }

        if (!_dependents.TryGetValue(a.Sheet, out Dictionary<int, SortedSet<int>>? columns))
        {
            return false;
        }

        bool Hit(SortedSet<int> rows) => rows.Count > 0 && rows.Max >= a.Row1 && rows.Min <= a.Row2 && rows.GetViewBetween(a.Row1, a.Row2).Min != 0;
        if (a.Column2 - a.Column1 < columns.Count)
        {
            for (int c = a.Column1; c <= a.Column2; c++)
            {
                if (columns.TryGetValue(c, out SortedSet<int>? rows) && Hit(rows))
                {
                    return true;
                }
            }

            return false;
        }

        return columns.Any(c => c.Key >= a.Column1 && c.Key <= a.Column2 && Hit(c.Value));
    }

    public FormulaNode? Parse(string formula)
    {
        if (!_parsed.TryGetValue(formula, out FormulaNode? node))
        {
            string text = formula.StartsWith('=') ? formula[1..] : formula;
            if (!FormulaParser.TryParse(text, out node, out _, new FormulaParserOptions { Limits = _limits }))
            {
                node = null;
            }

            _parsed[formula] = node;
        }

        return node;
    }

    // Does the formula read a removed cell, or can it not be told? The offsets move relative references, as a shared formula does.
    public bool Touches(string formula, int sheet, int row = 0, int rowOffset = 0, int columnOffset = 0, RegionTable? inside = null)
    {
        var areas = new List<SheetArea>();
        return !TryResolve(formula, sheet, areas, row, rowOffset, columnOffset, inside) || areas.Exists(Dirty);
    }

    // The cells a formula refers to. False when some part of it cannot be told; what could be told is in the list either way.
    public bool TryResolve(string formula, int sheet, List<SheetArea> areas, int row = 0, int rowOffset = 0, int columnOffset = 0, RegionTable? inside = null, List<ExternalArea>? external = null)
    {
        FormulaNode? node = Parse(formula);
        return node is not null && Walk(node, new Scope(sheet, row, rowOffset, columnOffset, inside, false, 0), areas, external);
    }

    private readonly record struct Scope(int Sheet, int Row, int RowOffset, int ColumnOffset, RegionTable? Inside, bool InName, int Depth);

    private bool Walk(FormulaNode node, Scope scope, List<SheetArea> areas, List<ExternalArea>? external)
    {
        Nesting.Check();
        switch (node)
        {
            case CellReferenceNode c:
                // A relative reference in a defined name counts from the cell that uses the name.
                if (scope.InName && (!c.Row.Absolute || !c.Column.Absolute))
                {
                    return false;
                }

                return Add(c.Prefix, scope, c.Row.Index + (c.Row.Absolute ? 0 : scope.RowOffset), c.Column.Index + (c.Column.Absolute ? 0 : scope.ColumnOffset),
                    c.Row.Index + (c.Row.Absolute ? 0 : scope.RowOffset), c.Column.Index + (c.Column.Absolute ? 0 : scope.ColumnOffset), areas, external);

            case AreaReferenceNode a:
                bool rows = a.AreaKind != AreaKind.Columns;
                bool columns = a.AreaKind != AreaKind.Rows;
                if (scope.InName && ((rows && (!a.Row1.Absolute || !a.Row2.Absolute)) || (columns && (!a.Column1.Absolute || !a.Column2.Absolute))))
                {
                    return false;
                }

                int r1 = rows ? a.Row1.Index + (a.Row1.Absolute ? 0 : scope.RowOffset) : 1;
                int r2 = rows ? a.Row2.Index + (a.Row2.Absolute ? 0 : scope.RowOffset) : 1048576;
                int c1 = columns ? a.Column1.Index + (a.Column1.Absolute ? 0 : scope.ColumnOffset) : 1;
                int c2 = columns ? a.Column2.Index + (a.Column2.Absolute ? 0 : scope.ColumnOffset) : 16384;
                return Add(a.Prefix, scope, Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2), areas, external);

            case NameNode n:
                return Name(n, scope, areas, external);

            case StructuredReferenceNode s:
                return Structured(s, scope, areas);

            case BinaryNode { Operator: BinaryOperator.Range }:
                // The block between two computed ends is larger than the ends.
                return false;

            case FunctionCallNode f when IsIndirect(f.Name):
                foreach (FormulaNode child in f.Children)
                {
                    Walk(child, scope, areas, external);
                }

                return false;

            default:
                bool all = true;
                foreach (FormulaNode child in node.Children)
                {
                    all &= Walk(child, scope, areas, external);
                }

                return all;
        }
    }

    // [0] stands for the workbook itself.
    private static string? OtherWorkbook(SheetPrefix? prefix) => prefix?.Workbook is { } workbook && workbook != "0" ? workbook : null;

    private static bool IsIndirect(string name) => name.EndsWith("INDIRECT", StringComparison.OrdinalIgnoreCase) || name.EndsWith("OFFSET", StringComparison.OrdinalIgnoreCase);

    private bool Add(SheetPrefix? prefix, Scope scope, int r1, int c1, int r2, int c2, List<SheetArea> areas, List<ExternalArea>? external)
    {
        if (OtherWorkbook(prefix) is { } workbook)
        {
            external?.Add(new ExternalArea(workbook, prefix!.Sheet ?? string.Empty, r1, c1, r2, c2));
            return true;
        }

        int first = prefix?.Sheet is { } name ? SheetIndex(name) : scope.Sheet;
        int last = prefix?.LastSheet is { } end ? SheetIndex(end) : first;
        if (first < 0 || last < 0)
        {
            return false;
        }

        for (int s = Math.Min(first, last); s <= Math.Max(first, last); s++)
        {
            areas.Add(new SheetArea(s, r1, c1, r2, c2));
        }

        return true;
    }

    private bool Name(NameNode n, Scope scope, List<SheetArea> areas, List<ExternalArea>? external)
    {
        // A LET or LAMBDA parameter, or a name of another workbook.
        if (n.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) || OtherWorkbook(n.Prefix) is not null)
        {
            return true;
        }

        int local = n.Prefix?.Sheet is { } sheet ? SheetIndex(sheet) : scope.Sheet;
        string key = n.Name.ToUpperInvariant();
        if (!Names.TryGetValue((local, key), out string? text) && !Names.TryGetValue((-1, key), out text))
        {
            if (Tables.TryGetValue(n.Name, out RegionTable? table))
            {
                areas.Add(new SheetArea(table.Sheet, table.Row1, table.Column1, table.Row2, table.Column2));
                return true;
            }

            return false; // a name that is not defined here cannot be told
        }

        if (scope.Depth >= MaxNameDepth || Parse(text) is not { } node)
        {
            return false;
        }

        return Walk(node, scope with { Sheet = local, InName = true, Depth = scope.Depth + 1 }, areas, external);
    }

    private bool Structured(StructuredReferenceNode s, Scope scope, List<SheetArea> areas)
    {
        if (OtherWorkbook(s.Prefix) is not null)
        {
            return true;
        }

        RegionTable? table = s.Table is null ? scope.Inside : Tables.GetValueOrDefault(s.Table);
        if (table is null)
        {
            return false;
        }

        int first = int.MaxValue;
        int last = 0;
        bool thisRow = false;
        bool headers = false;
        bool other = false;
        foreach (string item in s.GetItems())
        {
            if (item.StartsWith('#'))
            {
                thisRow |= item.Equals("#This Row", StringComparison.OrdinalIgnoreCase);
                headers |= item.Equals("#Headers", StringComparison.OrdinalIgnoreCase);
                other |= !item.Equals("#Headers", StringComparison.OrdinalIgnoreCase);
                continue;
            }

            int column = table.Columns.FindIndex(c => string.Equals(c, item, StringComparison.OrdinalIgnoreCase));
            if (column < 0)
            {
                return false;
            }

            first = Math.Min(first, table.Column1 + column);
            last = Math.Max(last, table.Column1 + column);
        }

        if (last == 0)
        {
            (first, last) = (table.Column1, table.Column2);
        }

        (int r1, int r2) = thisRow && scope.Row > 0 ? (scope.Row, scope.Row)
            : headers && !other ? (table.Row1, table.Row1)
            : (table.Row1, table.Row2);
        areas.Add(new SheetArea(table.Sheet, r1, first, r2, last));
        return true;
    }
}

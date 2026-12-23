namespace RecursiveAI.OneDocument.Spreadsheets;

/// <summary>
/// The cells covered by the array formulas and data tables of one sheet, row by row (zero-based). The binary formats need a record for
/// every covered cell, whether or not the sheet holds that cell: Excel ends without a message when it opens an array with cells missing.
/// Where ranges overlap, the range added first owns the cell. Covered cells are limited by <see cref="OfficeLimits.MaxAllocationBytes"/>.
/// </summary>
internal sealed class RangeCover<T>(OfficeLimits limits)
    where T : class
{
    // A rough size of one written cell, which turns the allocation ceiling into a cell count.
    private const int BytesPerCell = 64;

    private readonly SortedDictionary<int, List<(int First, int Last, T Owner)>> _rows = [];
    private long _cells;

    public IEnumerable<int> Rows => _rows.Keys;

    public bool HasRow(int row) => _rows.ContainsKey(row);

    public void Add(int firstRow, int lastRow, int firstColumn, int lastColumn, T owner)
    {
        _cells += (long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1);
        if (_cells > limits.MaxAllocationBytes / BytesPerCell)
        {
            throw new OfficeLimitException(nameof(OfficeLimits.MaxAllocationBytes), limits.MaxAllocationBytes, _cells * BytesPerCell);
        }

        for (int row = firstRow; row <= lastRow; row++)
        {
            if (!_rows.TryGetValue(row, out List<(int, int, T)>? spans))
            {
                _rows[row] = spans = [];
            }

            spans.Add((firstColumn, lastColumn, owner));
        }
    }

    public T? Find(int row, int column)
    {
        if (_rows.TryGetValue(row, out List<(int First, int Last, T Owner)>? spans))
        {
            foreach ((int first, int last, T owner) in spans)
            {
                if (column >= first && column <= last)
                {
                    return owner;
                }
            }
        }

        return null;
    }

    /// <summary>The columns a row has to write, in order: those the sheet holds and those a range covers.</summary>
    public IEnumerable<int> Columns(int row, IEnumerable<int> held)
    {
        if (!_rows.TryGetValue(row, out List<(int First, int Last, T Owner)>? spans))
        {
            return held;
        }

        var all = new SortedSet<int>(held);
        foreach ((int first, int last, _) in spans)
        {
            for (int column = first; column <= last; column++)
            {
                all.Add(column);
            }
        }

        return all;
    }
}

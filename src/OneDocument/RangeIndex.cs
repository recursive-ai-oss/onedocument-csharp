using System.Linq;

namespace RecursiveAI.OneDocument;

// Which of a sheet's ranges hold a cell, without listing every cell of every range: a few bytes of a file can name a range of billions.
// The ranges are ordered by their first row, each with the greatest last row up to it, so a search goes back only as far as it must.
internal sealed class RangeIndex
{
    private readonly (int Top, int Left, int Bottom, int Right, int Order)[] _ranges;
    private readonly int[] _reach;

    public RangeIndex(IEnumerable<(int Top, int Left, int Bottom, int Right)> ranges)
    {
        _ranges = [.. ranges.Select(static (r, i) => (r.Top, r.Left, r.Bottom, r.Right, i)).OrderBy(static r => r.Top)];
        _reach = new int[_ranges.Length];
        for (int i = 0; i < _ranges.Length; i++)
        {
            _reach[i] = Math.Max(_ranges[i].Bottom, i > 0 ? _reach[i - 1] : 0);
        }
    }

    /// <summary>The position in the list given of the last range that holds the cell, or -1.</summary>
    public int Find(int row, int column)
    {
        int found = -1;
        for (int i = From(row); i >= 0 && _reach[i] >= row; i--)
        {
            var r = _ranges[i];
            if (r.Bottom >= row && column >= r.Left && column <= r.Right)
            {
                found = Math.Max(found, r.Order);
            }
        }

        return found;
    }

    /// <summary>Whether a range holds the cell other than as its top left one.</summary>
    public bool Covers(int row, int column)
    {
        for (int i = From(row); i >= 0 && _reach[i] >= row; i--)
        {
            var r = _ranges[i];
            if (r.Bottom >= row && column >= r.Left && column <= r.Right && (row != r.Top || column != r.Left))
            {
                return true;
            }
        }

        return false;
    }

    // The last range that starts at or above the row.
    private int From(int row)
    {
        int lo = 0, hi = _ranges.Length;
        while (lo < hi)
        {
            int mid = (lo + hi) >>> 1;
            if (_ranges[mid].Top <= row)
            {
                lo = mid + 1;
            }
            else
            {
                hi = mid;
            }
        }

        return lo - 1;
    }
}

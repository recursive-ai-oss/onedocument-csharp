using System.Linq;

namespace RecursiveAI.OneDocument;

// Which of a sheet's ranges hold a cell, without listing every cell of every range: a few bytes of a file can name a range of billions.
// A segment tree over the rows: each range is filed at the few nodes that together span its rows, and each node holds its ranges as
// runs of columns. A lookup reads one path of the tree, whatever the number of ranges and however tall they are.
internal sealed class RangeIndex
{
    // The columns from Starts[i] to the next start are held by Count[i] ranges, of which Last[i] comes last in the list given.
    private sealed record Columns(int[] Starts, int[] Count, int[] Last);

    // Leaf i of the tree stands for the rows from _rows[i] up to _rows[i + 1]; node n has the children 2n and 2n + 1.
    private readonly int[] _rows;
    private readonly Columns?[] _nodes;
    private readonly Dictionary<(int Row, int Column), int> _topLefts = [];

    public RangeIndex(IEnumerable<(int Top, int Left, int Bottom, int Right)> ranges)
    {
        (int Top, int Left, int Bottom, int Right)[] all = [.. ranges];
        _rows = [.. all.Select(static r => r.Top).Concat(all.Select(static r => r.Bottom + 1)).Distinct().Order()];
        int leaves = Math.Max(0, _rows.Length - 1);
        var filed = new List<int>?[2 * leaves];
        for (int i = 0; i < all.Length; i++)
        {
            (int top, int left, int bottom, _) = all[i];
            _topLefts[(top, left)] = _topLefts.GetValueOrDefault((top, left)) + 1;
            for (int lo = Array.BinarySearch(_rows, top) + leaves, hi = Array.BinarySearch(_rows, bottom + 1) + leaves; lo < hi; lo >>= 1, hi >>= 1)
            {
                if ((lo & 1) != 0)
                {
                    (filed[lo++] ??= []).Add(i);
                }

                if ((hi & 1) != 0)
                {
                    (filed[--hi] ??= []).Add(i);
                }
            }
        }

        _nodes = [.. filed.Select(f => f is null ? null : Runs(all, f))];
    }

    /// <summary>The position in the list given of the last range that holds the cell, or -1.</summary>
    public int Find(int row, int column) => Look(row, column).Last;

    /// <summary>Whether a range holds the cell other than as its top left one.</summary>
    public bool Covers(int row, int column) => Look(row, column).Count > _topLefts.GetValueOrDefault((row, column));

    private (int Count, int Last) Look(int row, int column)
    {
        int count = 0, last = -1;
        int leaves = _rows.Length - 1;
        int leaf = At(_rows, row);
        if (leaf >= 0 && leaf < leaves)
        {
            for (int node = leaf + leaves; node > 0; node >>= 1)
            {
                if (_nodes[node] is { } runs && At(runs.Starts, column) is int i && i >= 0)
                {
                    count += runs.Count[i];
                    last = Math.Max(last, runs.Last[i]);
                }
            }
        }

        return (count, last);
    }

    // The last of the sorted starts at or before the value, or -1.
    private static int At(int[] starts, int value)
    {
        int i = Array.BinarySearch(starts, value);
        return i >= 0 ? i : ~i - 1;
    }

    private static Columns Runs((int Top, int Left, int Bottom, int Right)[] all, List<int> filed)
    {
        // Where a range begins to hold columns and where it stops.
        var edges = new List<(int Column, int Range, bool Begins)>(2 * filed.Count);
        foreach (int i in filed)
        {
            edges.Add((all[i].Left, i, true));
            edges.Add((all[i].Right + 1, i, false));
        }

        edges.Sort(static (a, b) => a.Column.CompareTo(b.Column));
        var open = new SortedSet<int>();
        var starts = new List<int>();
        var count = new List<int>();
        var last = new List<int>();
        for (int e = 0; e < edges.Count;)
        {
            int column = edges[e].Column;
            for (; e < edges.Count && edges[e].Column == column; e++)
            {
                _ = edges[e].Begins ? open.Add(edges[e].Range) : open.Remove(edges[e].Range);
            }

            starts.Add(column);
            count.Add(open.Count);
            last.Add(open.Count == 0 ? -1 : open.Max);
        }

        return new Columns([.. starts], [.. count], [.. last]);
    }
}

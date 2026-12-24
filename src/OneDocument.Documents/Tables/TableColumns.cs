namespace RecursiveAI.OneDocument.Documents;

// Word allows 63 columns in a table and other writers more. A file can claim any number of them with gridSpan and gridBefore
// (ECMA-376 Part 1 §17.4.17, §17.4.15), and the exporters that write something for every column stop here: at so many in a row, and
// at so many added columns in one export, since the rows are as many as the file likes. One instance serves one export.
internal sealed class TableColumns
{
    public const int Max = 1000;

    /// <summary>The columns beyond one for each cell that one export writes.</summary>
    public const int Budget = 1_000_000;

    private int _added;

    /// <summary>The columns a row skips before its first cell, 0 to <see cref="Max"/>.</summary>
    public int Before(int claimed) => Take(Math.Clamp(claimed, 0, Max));

    /// <summary>The columns a cell starting at <paramref name="column"/> covers: at least 1, so that no cell is lost.</summary>
    public int Span(int claimed, int column) => 1 + Take(Math.Clamp(claimed, 1, Math.Max(1, Max - column)) - 1);

    private int Take(int columns)
    {
        if (columns > Budget - _added)
        {
            return 0;
        }

        _added += columns;
        return columns;
    }
}

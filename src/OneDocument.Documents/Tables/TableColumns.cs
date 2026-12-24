namespace RecursiveAI.OneDocument.Documents;

// Word allows 63 columns in a table and other writers more. A file can claim any number of them with gridSpan and gridBefore
// (ECMA-376 Part 1 §17.4.17, §17.4.15), and the exporters that write something for every column stop here.
internal static class TableColumns
{
    public const int Max = 1000;

    /// <summary>The columns a row skips before its first cell, 0 to <see cref="Max"/>.</summary>
    public static int Before(int claimed) => Math.Clamp(claimed, 0, Max);

    /// <summary>The columns a cell starting at <paramref name="column"/> covers: at least 1, so that no cell is lost.</summary>
    public static int Span(int claimed, int column) => Math.Clamp(claimed, 1, Math.Max(1, Max - column));
}

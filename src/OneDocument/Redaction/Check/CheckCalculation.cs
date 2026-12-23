namespace RecursiveAI.OneDocument.Redaction.Check;

// What a workbook would show that the file does not store: results of formulas saved without one, defined names and drop-down lists.
// Covered holds the formula cells that were worked out, so their missing result is no longer a reason to refuse.
internal sealed class CheckCalculation
{
    public HashSet<(string Part, int Row, int Column)> Covered { get; } = [];

    public List<(string Where, string Text)> Results { get; } = [];

    // Where something would be shown that could not be worked out.
    public List<(string Where, string What)> Unknown { get; } = [];
}

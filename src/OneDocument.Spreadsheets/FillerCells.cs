using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Spreadsheets;

// HTML and Markdown write empty cells so that the ones with content stand in their columns, and HTML empty rows so that they stand in
// their rows. A few cells far apart ask for billions, so one export, over all its sheets, writes only so many; an empty row counts as
// one, and cells with content do not count, however many there are.
internal static class FillerCells
{
    // A rough size of one written cell, which turns the allocation ceiling into a cell count (as for ranges of cells elsewhere).
    private const int BytesPerCell = 64;

    public static void Add(ref long written, int more, OfficeLimits limits, Worksheet sheet, int row)
    {
        written += more;
        if (written > limits.MaxAllocationBytes / BytesPerCell)
        {
            throw new OfficeLimitException(nameof(OfficeLimits.MaxAllocationBytes), limits.MaxAllocationBytes, written * BytesPerCell,
                DefectLocation.InCell(sheet.Name, "A" + row.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        }
    }
}

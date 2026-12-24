using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Documents;

// RTF and .doc give a paragraph's table depth as a number, and a table is opened for every level up to it, again each time a paragraph
// comes back to that depth. Each level is three elements deep in the part that is written (w:tbl, w:tr, w:tc), so a deeper table than
// MaxXmlDepth holds could not be read back.
internal static class TableDepth
{
    // Where a raised limit stops, as for RTF groups.
    private const int Ceiling = 1000;

    public static void Check(int depth, OfficeLimits limits, DefectLocation location = default)
    {
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxRecursionDepth), Math.Min(limits.MaxRecursionDepth, Ceiling), depth, location);
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxXmlDepth), limits.MaxXmlDepth, depth * 3L, location);
    }
}

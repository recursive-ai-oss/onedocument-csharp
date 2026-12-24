using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Odf;

// What a few bytes of OpenDocument can make a reader write: repeat counts, spans and runs of spaces. One budget per document,
// counted in bytes against OfficeLimits.MaxAllocationBytes and charged before the copies are made, so a small file is refused
// before it takes the memory. What stands in the file once costs nothing.
internal sealed class OdfExpansionBudget(OfficeLimits limits)
{
    /// <summary>The bytes one space of a text:s costs, beyond the first.</summary>
    private const int SpaceCost = 64;

    private long _used;

    public void Charge(long bytes, MarkupNode at, string part = OdfPackage.ContentName)
    {
        _used += bytes;
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxAllocationBytes), limits.MaxAllocationBytes, _used, DefectLocation.InPart(part, Math.Max(0, at.IsNull ? 0 : at.SourceStart)));
    }

    /// <summary>Returns the spaces a text:s stands for, its text:c cut to <paramref name="most"/>, and charges for them.</summary>
    public int Spaces(MarkupNode element, string? count, int most)
    {
        int n = int.TryParse(count, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int c) ? Math.Clamp(c, 1, most) : 1;
        if (n > 1)
        {
            Charge((n - 1L) * SpaceCost, element);
        }

        return n;
    }

    /// <summary>The bytes of the file an element takes, at least <paramref name="floor"/>: what one more copy of it is worth.</summary>
    public static long SizeOf(MarkupNode element, int floor) => Math.Max(floor, element.SourceEnd - element.SourceStart);
}

namespace RecursiveAI.OneDocument;

// What one stored thing can make an operation write or draw again: a long shared text in every cell that names it, the shapes of a
// master on every slide. One budget per output operation, counted in bytes against OfficeLimits.MaxAllocationBytes. What stands in
// the file once costs nothing.
internal sealed class RepeatBudget(OfficeLimits limits)
{
    /// <summary>A text shorter than this is not counted: ordinary workbooks repeat short texts millions of times.</summary>
    private const int LongText = 1000;

    private HashSet<int>? _written;
    private long _used;

    /// <summary>Charges for a text that is written again; <paramref name="id"/> names the stored text.</summary>
    public void Text(int id, string text)
    {
        if (text.Length > LongText && !(_written ??= []).Add(id))
        {
            Charge(2L * text.Length, "a long text repeated in many cells");
        }
    }

    public void Charge(long bytes, string what)
    {
        _used += bytes;
        if (_used > limits.MaxAllocationBytes)
        {
            throw new OfficeLimitException(nameof(OfficeLimits.MaxAllocationBytes), limits.MaxAllocationBytes, _used, what);
        }
    }
}

using System.Runtime.CompilerServices;

namespace RecursiveAI.OneDocument;

// How deeply a method recurses is often decided by the input, so such a method asks first whether there is room for another level,
// whatever the size of the thread's stack and whatever the limits are set to.
internal static class Nesting
{
    /// <summary>Throws <see cref="OfficeLimitException"/> (MaxRecursionDepth) when the stack is nearly used up.</summary>
    public static void Check(OfficeLimits? limits = null)
    {
        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            throw new OfficeLimitException(nameof(OfficeLimits.MaxRecursionDepth), (limits ?? OfficeLimits.Default).MaxRecursionDepth);
        }
    }

    /// <summary>For chains a file can make as long as it likes: at most <see cref="OfficeLimits.MaxRecursionDepth"/> levels, and never past the stack.</summary>
    public static void Check(int depth, OfficeLimits limits)
    {
        OfficeLimitException.ThrowIfExceeded(nameof(OfficeLimits.MaxRecursionDepth), limits.MaxRecursionDepth, depth);
        Check(limits);
    }
}

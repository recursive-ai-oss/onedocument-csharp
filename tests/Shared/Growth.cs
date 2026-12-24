using System.Diagnostics;

namespace RecursiveAI.OneDocument.TestSupport;

// How work grows with the size of an input. Times are compared with each other, never with a number of seconds.
internal static class Growth
{
    /// <summary>
    /// Runs the work at a size and at four times it. Work that grows with the input takes about four times as long, work that
    /// grows with its square sixteen times. The best run of each size counts, and the first pair that fits ends the test, so a busy machine
    /// costs further attempts but does not fail it.
    /// </summary>
    internal static void AssertLinear(int size, Func<int, Action> prepare)
    {
        Action small = prepare(size);
        Action large = prepare(size * 4);
        small();
        double before = double.MaxValue;
        double after = double.MaxValue;
        for (int attempt = 0; attempt < 12; attempt++)
        {
            before = Math.Min(before, Time(small));
            after = Math.Min(after, Time(large));
            if (after <= Math.Max(before, 20) * 10)
            {
                return;
            }
        }

        Assert.Fail($"{size} took {before:F0} ms and {size * 4} took {after:F0} ms.");
    }

    private static double Time(Action work)
    {
        long start = Stopwatch.GetTimestamp();
        work();
        return Stopwatch.GetElapsedTime(start).TotalMilliseconds;
    }
}

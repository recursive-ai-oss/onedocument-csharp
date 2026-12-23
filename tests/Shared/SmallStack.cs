using System;
using System.Runtime.ExceptionServices;
using System.Threading;

// Runs a test body on a thread with a 1 MB stack, as a server's worker thread may have, so that code which recurses as deeply as its
// input says shows it. Running out of stack takes the whole test process with it; it cannot be reported as one failed test.
internal static class SmallStack
{
    public static void Run(Action body)
    {
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(
            () =>
            {
                try
                {
                    body();
                }
                catch (Exception e)
                {
                    failure = ExceptionDispatchInfo.Capture(e);
                }
            },
            1 << 20);
        thread.Start();
        thread.Join();
        failure?.Throw();
    }
}

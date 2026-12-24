using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Spreadsheets.Calc;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// A custom function cancels the token from inside the calculation, so no test depends on how long anything takes.
public sealed class CalcCancelTests
{
    private const int Rows = 2000;

    private CancellationTokenSource? _cancelOnCall;
    private int _calls;

    private FunctionRegistry Registry()
    {
        FunctionRegistry registry = FunctionRegistry.CreateDefault();
        registry.AddCustom("STOP", 1, 1, args =>
        {
            Interlocked.Increment(ref _calls);
            _cancelOnCall?.Cancel();
            return args[0];
        });
        return registry;
    }

    private void CancelledRecalculate(Workbook workbook, RecalcOptions options)
    {
        using var cancel = new CancellationTokenSource();
        _cancelOnCall = cancel;
        _calls = 0;
        Assert.ThrowsAny<OperationCanceledException>(() => workbook.Recalculate(options, cancel.Token));
        _cancelOnCall = null;
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void CancellingStopsWithinALevelAndTheNextCallFinishes(int threads)
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        for (int i = 1; i <= Rows; i++)
        {
            sheet["A" + i].Value = i;
            sheet["B" + i].Formula = "STOP(A" + i + ")";
        }

        var options = new RecalcOptions { Functions = Registry(), MaxDegreeOfParallelism = threads };
        CancelledRecalculate(workbook, options);
        Assert.InRange(_calls, 1, threads);

        workbook.Recalculate(options);
        Assert.All(Enumerable.Range(1, Rows), i => Assert.Equal(i, sheet["B" + i].Value.Number));

        // After an edit, only the dependents are calculated: a cancelled call must not lose track of them.
        for (int i = 1; i <= Rows; i++)
        {
            sheet["A" + i].Value = i + 1;
        }

        CancelledRecalculate(workbook, options);
        workbook.Recalculate(options);
        Assert.All(Enumerable.Range(1, Rows), i => Assert.Equal(i + 1, sheet["B" + i].Value.Number));
    }

    [Fact]
    public void CancellingStopsInsideOneFormula()
    {
        using Workbook workbook = Workbook.Create();
        workbook.Sheets[0]["A1"].Formula = "SUM(MAP(SEQUENCE(100000),LAMBDA(x,STOP(x))))";
        var options = new RecalcOptions { Functions = Registry() };

        CancelledRecalculate(workbook, options);

        Assert.InRange(_calls, 1, 2000);
    }

    [Fact]
    public void CancellingStopsInsideTheFormulaOfAName()
    {
        using Workbook workbook = Workbook.Create();
        workbook.Names.Add("big", "SUM(MAP(SEQUENCE(100000),LAMBDA(x,STOP(x))))");
        workbook.Sheets[0]["A1"].Formula = "big";
        var options = new RecalcOptions { Functions = Registry() };

        CancelledRecalculate(workbook, options);

        Assert.InRange(_calls, 1, 2000);
    }
}

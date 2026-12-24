namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// INDIRECT and OFFSET build their references while they run, so what they read may not have been calculated yet.
public sealed class CalcRunTimeReferenceTests
{
    [Theory]
    [InlineData("INDIRECT(\"B3\")", 3)]
    [InlineData("OFFSET(A1,2,1)", 3)]
    [InlineData("SUM(INDIRECT(\"B1:B3\"))", 6)]
    [InlineData("SUM(OFFSET(B1,0,0,3,1))", 6)]
    [InlineData("INDEX(INDIRECT(\"B1:B3\"),3)", 3)]
    [InlineData("CHOOSE(1,INDIRECT(\"B3\"))", 3)]
    [InlineData("FromName+0", 3)]
    public void TheReferencedFormulaIsCalculatedFirst(string formula, double expected)
    {
        foreach (int threads in new[] { 1, 4 })
        {
            using Workbook workbook = Workbook.Create();
            Worksheet sheet = workbook.Sheets[0];
            workbook.Names.Add("FromName", "INDIRECT(\"" + sheet.Name + "!B3\")");
            sheet["A1"].Value = 1;
            sheet["H1"].Formula = formula;
            sheet["B1"].Formula = "A1";
            sheet["B2"].Formula = "B1+1";
            sheet["B3"].Formula = "B2+1";
            var options = new Calc.RecalcOptions { MaxDegreeOfParallelism = threads, ParallelThreshold = 1 };

            workbook.Recalculate(options);
            Assert.Equal(expected, sheet["H1"].Value.Number);

            sheet["A1"].Value = 11;
            workbook.Recalculate(options);
            Assert.Equal(expected == 3 ? 13 : 36, sheet["H1"].Value.Number);
        }
    }

    [Fact]
    public void AChainOfFormulasIsNotTooDeepToFollow()
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        sheet["H1"].Formula = "INDIRECT(\"B1000\")";
        sheet["B1"].Formula = "1";
        for (int i = 2; i <= 1000; i++)
        {
            sheet["B" + i].Formula = "B" + (i - 1) + "+1";
        }

        workbook.Recalculate();

        Assert.Equal(1000, sheet["H1"].Value.Number);
    }

    [Fact]
    public void ACircleThroughIndirectIsReportedAsOne()
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        sheet["A1"].Formula = "INDIRECT(\"B1\")+1";
        sheet["B1"].Formula = "A1+1";

        Calc.RecalcResult result = workbook.Recalculate();

        Assert.True(result.CircularCells > 0);
    }

    // INDIRECT formulas that read each other: each is calculated while the one that reads it waits, and that one then goes on.
    [Fact]
    public void TheWaitingFormulaGoesOnWhereItWas()
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        sheet["A1"].Value = 1;
        sheet["H1"].Formula = "100+INDIRECT(\"B1\")+SUM(ROW(A1),INDIRECT(\"C1\"))";
        sheet["B1"].Formula = "10+INDIRECT(\"C1\")";
        sheet["C1"].Formula = "INDIRECT(\"A1\")+2";

        workbook.Recalculate();

        Assert.Equal(13, sheet["B1"].Value.Number);
        Assert.Equal(117, sheet["H1"].Value.Number);
    }

    // A running number written as "one more than the cell above" names its own cell, which is only where OFFSET starts from.
    [Fact]
    public void TheCellOffsetStartsFromIsNotRead()
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        sheet["A1"].Value = 1;
        for (int i = 2; i <= 6; i++)
        {
            sheet["A" + i].Formula = "1+OFFSET(A" + i + ",-1,0)";
        }

        sheet["H3"].Formula = "MAX(A:A)";

        Calc.RecalcResult result = workbook.Recalculate();

        Assert.Equal(0, result.CircularCells);
        Assert.Equal(6, sheet["H3"].Value.Number);
    }

    // A running total written with OFFSET, adding up downwards (from the row above) or upwards (from the row below). Upwards, each
    // formula is calculated while the one that reads it waits.
    private static Workbook RunningTotal(int rows, bool down, string add)
    {
        Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        for (int i = 2; i <= rows + 1; i++)
        {
            sheet["B" + i].Value = 1;
            sheet["C" + i].Formula = "OFFSET(C" + i + "," + (down ? "-1" : "1") + ",0)+" + add + "(B" + i + ")";
        }

        return workbook;
    }

    private static void AssertTotals(Worksheet sheet, int rows, bool down, int first)
    {
        for (int k = 1; k <= rows; k++)
        {
            int row = down ? k + 1 : rows + 2 - k;
            Assert.Equal(first + k - 1, sheet["C" + row].Value.Number);
        }
    }

    [Theory]
    [InlineData(1000, true, 1)]
    [InlineData(1000, false, 1)]
    [InlineData(1000, false, 4)]
    [InlineData(50000, true, 1)]
    [InlineData(50000, true, 4)]
    [InlineData(50000, false, 1)]
    [InlineData(50000, false, 4)]
    public void ARunningTotalOfAnyLengthAddsUp(int rows, bool down, int threads)
    {
        using Workbook workbook = RunningTotal(rows, down, "N");
        Worksheet sheet = workbook.Sheets[0];
        var options = new Calc.RecalcOptions { MaxDegreeOfParallelism = threads };

        Calc.RecalcResult result = workbook.Recalculate(options);

        Assert.Equal(0, result.CircularCells);
        Assert.Empty(result.LimitCells);
        AssertTotals(sheet, rows, down, 1);

        sheet[down ? "B2" : "B" + (rows + 1)].Value = 11;
        workbook.Recalculate(options);
        AssertTotals(sheet, rows, down, 11);
    }

    [Fact]
    public void ACancelledLongChainIsFinishedByTheNextCall()
    {
        using var cancel = new CancellationTokenSource();
        int calls = 0;
        RecursiveAI.OneDocument.Calc.FunctionRegistry registry = RecursiveAI.OneDocument.Calc.FunctionRegistry.CreateDefault();
        registry.AddCustom("STOP", 1, 1, args =>
        {
            if (++calls == 700)
            {
                cancel.Cancel();
            }

            return args[0];
        });
        using Workbook workbook = RunningTotal(1000, false, "STOP");
        var options = new Calc.RecalcOptions { Functions = registry, MaxDegreeOfParallelism = 1 };

        Assert.ThrowsAny<OperationCanceledException>(() => workbook.Recalculate(options, cancel.Token));
        workbook.Recalculate(options);

        AssertTotals(workbook.Sheets[0], 1000, false, 1);
    }

    [Theory]
    [InlineData(50)]
    [InlineData(1000)]
    public void ALongCircleThroughOffsetIsReportedAsOne(int rows)
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        for (int i = 1; i < rows; i++)
        {
            sheet["A" + i].Formula = "OFFSET(A" + i + ",1,0)+1";
        }

        sheet["A" + rows].Formula = "OFFSET(A" + rows + "," + (1 - rows) + ",0)+1";
        sheet["B1"].Formula = "A1+7";

        Calc.RecalcResult result = workbook.Recalculate();

        Assert.Equal(rows, result.CircularCells);
        Assert.All(Enumerable.Range(1, rows), i => Assert.Equal(0, sheet["A" + i].Value.Number));
        Assert.Equal(7, sheet["B1"].Value.Number);
    }

    // Every formula of a long chain closes a circle of its own back to the first. Marking each circle formula by formula took
    // minutes for 100,000.
    [Fact(Timeout = 60_000)]
    public async Task ManyCirclesBackToOneFormulaTakeNoLongerThanTheirNumber()
    {
        const int Rows = 100_000;
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        sheet["B1"].Formula = "OFFSET(B1,1,0)+1";
        for (int i = 2; i < Rows; i++)
        {
            sheet["B" + i].Formula = "$B$1*0+OFFSET(B" + i + ",1,0)+1";
        }

        sheet["B" + Rows].Value = 1;

        CancellationToken stop = TestContext.Current.CancellationToken;
        Calc.RecalcResult result = await Task.Run(() => workbook.Recalculate(new Calc.RecalcOptions { MaxDegreeOfParallelism = 1 }, stop), stop);

        Assert.Equal(Rows - 1, result.CircularCells);
        Assert.Equal(0, sheet["B1"].Value.Number);
        Assert.Equal(0, sheet["B" + (Rows - 1)].Value.Number);
    }
}

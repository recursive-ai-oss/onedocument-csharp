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

    [Fact]
    public void AChainTooDeepToFollowIsReported()
    {
        using Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        for (int i = 1; i <= 300; i++)
        {
            sheet["B" + i].Formula = "INDIRECT(\"B" + (i + 1) + "\")+1";
        }

        sheet["B301"].Value = 0;

        Calc.RecalcResult result = workbook.Recalculate();

        Assert.NotEqual(300, sheet["B1"].Value.Number);
        Assert.NotEmpty(result.LimitCells);
    }
}

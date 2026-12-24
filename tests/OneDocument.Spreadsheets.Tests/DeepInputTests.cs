using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

public class DeepInputTests
{
    [Fact]
    public void AStoredFormulaOfTensOfThousandsOfOperatorsIsRefused() => SmallStack.Run(() =>
    {
        byte[] tokens = [0x1E, 1, 0, .. Enumerable.Repeat((byte)0x13, 60_000)]; // [MS-XLS] 2.5.198: PtgInt, then PtgUminus over and over
        byte[] book = XlsBuilder.Workbook([("S", new[] { XlsBuilder.Formula(0, 0, 15, XlsBuilder.NumValue(1), tokens) })]);
        using var cfb = RecursiveAI.OneDocument.Cfb.CfbPackage.Create();
        cfb.AddPart("/Workbook", string.Empty, book);
        using var file = new MemoryStream();
        cfb.WriteTo(file);
        file.Position = 0;

        var e = Assert.Throws<OfficeLimitException>(() =>
        {
            using Workbook wb = Workbook.Open(file);
            _ = wb.Sheets[0]["A1"].Formula;
        });
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
    });

    // Excel accepts these: each is under the length limit. On a thread with less stack than they need, the cell gets an error or keeps
    // its stored value (here none), and a defect names it. How much stack that is differs between systems and builds.
    [Theory]
    [InlineData("1", "+1", 4090)]
    [InlineData("1", "%", 8000)]
    [InlineData("A2", ":A2", 2700)]
    public void RecalculatingAVeryLongFormulaEndsWithAValueOrAnError(string first, string next, int times) => SmallStack.Run(() =>
    {
        using Workbook wb = Workbook.Create();
        var defects = (DefectCollection)wb.OpenContext.Defects;
        Cell cell = wb.Sheets[0]["B1"];
        cell.Formula = first + string.Concat(Enumerable.Repeat(next, times));

        wb.Recalculate();

        Assert.True(!cell.Value.IsEmpty || defects.ToArray().Any(d => d.Code is "calc.formula-unparsable" or "calc.limit-exceeded"));
    });

    [Fact]
    public void NamesThatReferToEachOtherGiveAnError() => SmallStack.Run(() =>
    {
        using Workbook wb = Workbook.Create();
        wb.Names.Add("first", "second+1");
        wb.Names.Add("second", "first+1");

        CalcValue value = wb.EvaluateFormula("first", wb.Sheets[0], 1, 1, 1, 1);

        Assert.Equal(ValueKind.Error, value.Kind);
    });

    [Theory]
    [InlineData(20, false)]
    [InlineData(5_000, true)]
    public void SplittingFollowsAChainOfNamesOnlySoFar(int length, bool refused) => SmallStack.Run(() =>
    {
        using Workbook wb = Workbook.Create();
        for (int i = 0; i < length; i++)
        {
            wb.Names.Add("chain_" + i, i + 1 < length ? "chain_" + (i + 1) + "+1" : "1");
        }

        wb.Sheets[0]["A1"].Formula = "chain_0";
        wb.Sheets.Add("Other");

        if (refused)
        {
            var e = Assert.Throws<OfficeLimitException>(() => wb.SplitBySheet());
            Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        }
        else
        {
            Assert.NotNull(wb.SplitBySheet());
        }
    });

    [Fact]
    public void APivotTableWithThousandsOfRowFieldsIsRefused() => SmallStack.Run(() =>
    {
        const int fields = 12_000;
        var book = new PivotBook
        {
            DataHeaders = [.. Enumerable.Range(0, fields).Select(i => "f" + i), "v"],
            Data = [[.. Enumerable.Repeat((object)"a", fields), 1.0]],
            RowFields = [.. Enumerable.Range(0, fields)],
            DataFields = [$"<dataField name=\"s\" fld=\"{fields}\"/>"],
            SourceXml = $"<worksheetSource ref=\"A1:{CellAddress.ColumnName(fields + 1)}2\" sheet=\"Data\"/>",
        };
        using Workbook wb = Workbook.Open(new MemoryStream(book.Build()));

        var e = Assert.Throws<OfficeLimitException>(() => wb.RefreshPivots());
        Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
    });
}

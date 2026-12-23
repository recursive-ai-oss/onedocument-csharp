using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Tests.Calc;

public class FileFormulaTests
{
    // testdata/calc/future-functions-excel.tsv: what Excel stored in front of each function name.
    private static string Source([System.Runtime.CompilerServices.CallerFilePath] string path = "") => path;

    [Fact]
    public void EveryNewerFunctionTypedBareGetsThePrefixExcelStores()
    {
        string path = Path.Combine(Path.GetDirectoryName(Source())!, "..", "..", "..", "testdata", "calc", "future-functions-excel.tsv");
        int newer = 0;
        foreach (string[] row in File.ReadLines(path).Select(static l => l.Split('\t')).Where(static r => r.Length > 2 && r[2].StartsWith("excel=_xl", StringComparison.Ordinal)))
        {
            string prefix = row[2]["excel=".Length..];
            Assert.Equal(prefix + row[1] + "(A1)", FileFormulas.ToFileForm(row[1] + "(A1)", OfficeLimits.Default));
            Assert.Equal(prefix + row[1] + "(A1)", FileFormulas.ToFileForm(prefix + row[1] + "(A1)", OfficeLimits.Default));
            newer++;
        }

        Assert.True(newer > 140);
    }

    [Theory]
    [InlineData("SUM(A1:B2)+VLOOKUP(1,A:B,2)", false)]
    [InlineData("_xlfn.XLOOKUP(1,A1,B1)", false)]
    [InlineData("TEXT(A1,\"#,##0.00\")&Table1[[#This Row],[a]]&Sheet1!#REF!", false)]
    [InlineData("IFNA(A1,0)", true)]
    [InlineData("SUM(A1#)", true)]
    [InlineData("@A1:A2", true)]
    public void OnlyAFormulaThatMayChangeIsParsed(string formula, bool may) =>
        Assert.Equal(may, FileFormulas.MayNeedChange(formula));
}

using System.Globalization;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// Formulas entered without Ctrl+Shift+Enter (no dynamic-array metadata). Excel cuts a range to the formula's row or column where one
// value is wanted, except below a parameter that works on whole arrays.
public sealed class CalcArrayParameterTests
{
    private static Workbook Data()
    {
        Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets[0];
        (int A, int B, string C)[] rows = [(1, 10, "a"), (1, 20, "bb"), (2, 30, "a")];
        for (int i = 0; i < rows.Length; i++)
        {
            sheet["A" + (i + 1)].Value = rows[i].A;
            sheet["B" + (i + 1)].Value = rows[i].B;
            sheet["C" + (i + 1)].SetString(rows[i].C);
        }

        return workbook;
    }

    private static string Calculate(string formula, string cell)
    {
        using Workbook workbook = Data();
        Cell target = workbook.Sheets[0][cell];
        target.Formula = formula;
        workbook.Recalculate();
        CellValue value = target.Value;
        return value.Kind switch
        {
            CellValueKind.Number => value.Number.ToString(CultureInfo.InvariantCulture),
            CellValueKind.Error => value.Error.ToString(),
            _ => target.Sheet.Workbook.Sheets[0].GetText(value),
        };
    }

    [Theory]
    [InlineData("SUMPRODUCT(COUNTIF(A1:A3,A1:A3))", "5")]
    [InlineData("SUMPRODUCT(1/COUNTIF(A1:A3,A1:A3))", "2")]
    [InlineData("SUMPRODUCT(SUMIF(A1:A3,A1:A3,B1:B3))", "90")]
    [InlineData("SUMPRODUCT(AVERAGEIF(A1:A3,A1:A3))", "4")]
    [InlineData("SUMPRODUCT(MATCH(A1:A3,A1:A3,0))", "5")]
    [InlineData("SUMPRODUCT(VLOOKUP(A1:A3,A1:B3,2,FALSE))", "Value")] // the value looked up is one value even here
    [InlineData("SUMPRODUCT(LEN(C1:C3))", "4")]
    [InlineData("SUMPRODUCT(--ISNUMBER(SEARCH(\"a\",C1:C3)))", "2")]
    [InlineData("SUMPRODUCT((A1:A3=1)*B1:B3)", "30")]
    [InlineData("SUMPRODUCT(A1:A3,B1:B3*1)", "90")]
    [InlineData("SUMPRODUCT(SUM(A1:A3*B1:B3))", "90")]
    [InlineData("SUMPRODUCT(MAX((A1:A3=1)*B1:B3))", "20")]
    [InlineData("SUM(SUMPRODUCT((A1:A3=1)*1),10)", "12")]
    [InlineData("MAX(MMULT(--(A1:A3=1),{1,2}))", "2")]
    [InlineData("INDEX((A1:A3=2)*B1:B3,3)", "30")]
    [InlineData("MATCH(TRUE,INDEX(A1:A3>1,0),0)", "3")]
    [InlineData("LOOKUP(2,1/(A1:A3=1),B1:B3)", "20")]
    [InlineData("AGGREGATE(14,6,B1:B3/(A1:A3=1),1)", "20")]
    [InlineData("SUMX2MY2(A1:A3*1,B1:B3*1)", "-1394")]
    // What IF, CHOOSE and IFERROR choose from is cut where it is computed, but a range stays a range.
    [InlineData("SUMPRODUCT(IF(TRUE,A1:A3))", "4")]
    [InlineData("SUMPRODUCT(IF(TRUE,A1:A3*1))", "Value")]
    [InlineData("SUMPRODUCT(CHOOSE(2,A1:A3,B1:B3))", "60")]
    [InlineData("SUMPRODUCT(SUBTOTAL(9,OFFSET(B1,ROW(B1:B3)-1,0)))", "60")]
    [InlineData("SUM(LEN({\"a\",\"bb\"}))", "3")]
    [InlineData("SUMPRODUCT(N(+A1:A3))", "4")]
    [InlineData("SUMPRODUCT(QUOTIENT(B1:B3*1,10))", "6")]
    [InlineData("SUMPRODUCT(QUOTIENT(B1:B3,10))", "Value")]
    // IF, IFERROR and TRANSPOSE want the array entry even inside SUMPRODUCT, and SUM, MAX and LEN do on their own.
    [InlineData("SUMPRODUCT(IF(A1:A3=1,B1:B3,0))", "Value")]
    [InlineData("SUMPRODUCT(MMULT(TRANSPOSE(--(A1:A3=1)),B1:B3))", "Value")]
    [InlineData("SUM((A1:A3=1)*B1:B3)", "Value")]
    [InlineData("MAX((A1:A3=1)*B1:B3)", "Value")]
    [InlineData("SUM(LEN(C1:C3))", "Value")]
    public void ArrayParametersKeepTheirRangesWhole(string formula, string expected) => Assert.Equal(expected, Calculate(formula, "H10"));

    [Theory]
    [InlineData("SUMPRODUCT(COUNTIF(A1:A3,A1:A3))", "H1", "5")] // beside the data, where the cut gave a number and not an error
    [InlineData("LEN(C2:C4)", "H3", "1")] // the cell of row 3, not the third of the range
    [InlineData("IFERROR(B1:B3,0)", "H2", "20")]
    [InlineData("IF(A1:A3=2,\"two\",\"other\")", "H3", "two")]
    public void OneValueIsTakenFromTheFormulasOwnRow(string formula, string cell, string expected) => Assert.Equal(expected, Calculate(formula, cell));
}

using System.Text.Json;
using System.Xml.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Operations;
using RecursiveAI.OneDocument.Spreadsheets.Templating;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>Formulas that are read, moved to another cell and written again keep their meaning and their stored spelling.</summary>
public class FormulaTranslationTests
{
    static FormulaTranslationTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private static readonly XNamespace S = TestBook.Main;

    // A group D3:D4 whose master is removed: D4 then holds the master's text moved one row down.
    private static string Detached(string master)
    {
        using Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws["D3"].FormulaDetail = new CellFormula(master, CellFormulaKind.Shared, "D3:D4", 0);
        ws["D4"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        ws["D3"].Clear();
        using Workbook again = TestBook.Open(TestBook.Save(wb));
        return again.Sheets[0]["D4"].Formula!;
    }

    [Theory]
    [InlineData("SUM(A1.:B2)", "SUM(_xlfn._TRO_LEADING(A2:B3))")]
    [InlineData("SUM(A1:.B2)", "SUM(_xlfn._TRO_TRAILING(A2:B3))")]
    [InlineData("SUM($A1.:.B$2)", "SUM(_xlfn._TRO_ALL($A2:B$2))")]
    [InlineData("SUM(A:.A)", "SUM(_xlfn._TRO_TRAILING(A:A))")]
    [InlineData("SUM(1.:2)", "SUM(_xlfn._TRO_LEADING(2:3))")]
    [InlineData("SUM(Sheet1!A1.:.B2,1)", "SUM(_xlfn._TRO_ALL(Sheet1!A2:B3),1)")]
    [InlineData("SUM(A1.:INDEX(B1:B9,3))", "SUM(_xlfn._TRO_LEADING(A2:INDEX(B2:B10,3)))")]
    [InlineData("_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)", "_xlfn.LET(_xlpm.x,A2,_xlpm.x+1)")]
    [InlineData("_xlfn.LAMBDA(_xlpm.a,_xlpm.a+A1)(B1)", "_xlfn.LAMBDA(_xlpm.a,_xlpm.a+A2)(B2)")]
    [InlineData("'[1]My Sheet'!A1+[1]Sheet1!A1", "'[1]My Sheet'!A2+[1]Sheet1!A2")]
    [InlineData("Table1[it''s]+A1", "Table1[it''s]+A2")]
    [InlineData("A1+100000000000000000000", "A2+100000000000000000000")]
    [InlineData("-1%+-A1%", "-1%+-A2%")]
    public void ADetachedFormulaKeepsItsSpelling(string master, string expected) => Assert.Equal(expected, Detached(master));

    [Fact]
    public void SixtyFourNestedCallsAreReadAndMoved()
    {
        static string Nest(string inner, int levels) => string.Concat(Enumerable.Repeat("IF(TRUE,", levels)) + inner + new string(')', levels);

        Assert.Equal(Nest("(-A2+1)*2", 64), Detached(Nest("(-A1+1)*2", 64)));
        Assert.False(FormulaParser.TryParse(Nest("1", 65), out _, out FormulaSyntaxError error));
        Assert.Equal("formula.too-deep", error.Code);
        Assert.False(FormulaParser.TryParse(new string('(', 4000) + "1" + new string(')', 4000), out _, out error));
        Assert.Equal("formula.too-deep", error.Code);
    }

    [Fact]
    public void ALoweredDepthLimitDoesNotStopAnExistingFormulaFromMoving()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["D3"].FormulaDetail = new CellFormula("ABS(ABS(ABS(A1)))", CellFormulaKind.Shared, "D3:D4", 0);
        wb.Sheets[0]["D4"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        byte[] file = TestBook.Save(wb);
        using Workbook strict = Workbook.Open(new MemoryStream(file), new OpenContext(new OfficeLimits { MaxFormulaDepth = 1 }));
        strict.Sheets[0]["D3"].Clear();
        Assert.Equal("ABS(ABS(ABS(A2)))", strict.Sheets[0]["D4"].Formula);
    }

    [Theory]
    [InlineData("LET(x,1,x+1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)")]
    [InlineData("LAMBDA(a,b,a+b)(1,2)", "_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)")]
    [InlineData("LET(f,LAMBDA(n,n*2),x,f(3),x+rate)", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.n,_xlpm.n*2),_xlpm.x,_xlpm.f(3),_xlpm.x+rate)")]
    [InlineData("LET(x,1,x)+x", "_xlfn.LET(_xlpm.x,1,_xlpm.x)+x")]
    public void TypedParameterNamesAreStoredWithTheirPrefix(string typed, string stored)
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["A1"].SetDynamicArrayFormula(typed);
        Assert.Equal(stored, wb.Sheets[0]["A1"].Formula);
        Assert.Equal(typed, FormulaPrinter.Print(FormulaParser.Parse(stored), new FormulaPrintOptions { Form = FormulaForm.Display }));
    }

    [Theory]
    [InlineData("Table1[it''s]", "it's")]
    [InlineData("Table1[a'[1']]", "a[1]")]
    [InlineData("Table1[''''] ", "''")]
    public void AnEscapedCharacterInAColumnNameKeepsOneCharacter(string formula, string column) =>
        Assert.Equal(column, Assert.Single(Assert.IsType<StructuredReferenceNode>(FormulaParser.Parse(formula)).GetItems()));

    [Fact]
    public void AQuotedExternalReferenceNamesItsWorkbook()
    {
        var cell = Assert.IsType<CellReferenceNode>(FormulaParser.Parse("'[1]My Sheet'!A1"));
        Assert.Equal("1", cell.Prefix!.Workbook);
        Assert.Equal("My Sheet", cell.Prefix.Sheet);
    }

    [Theory]
    [InlineData("SUM(B1:.E8)", "SUM(R[-9]C[-1]:.R[-2]C[2])")]
    [InlineData("SUM(B1.:E8)", "SUM(R[-9]C[-1].:R[-2]C[2])")]
    [InlineData("SUM(A:.A)", "SUM(C[-2]:.C[-2])")]
    public void TrimReferencesRoundTripInBothNotations(string a1, string r1c1)
    {
        var print = new FormulaPrintOptions { Syntax = FormulaSyntax.R1C1, OriginRow = 10, OriginColumn = 3 };
        Assert.Equal(r1c1, FormulaPrinter.Print(FormulaParser.Parse(a1), print));
        FormulaNode back = FormulaParser.Parse(r1c1, new FormulaParserOptions { Syntax = FormulaSyntax.R1C1, OriginRow = 10, OriginColumn = 3 });
        Assert.Equal(a1, FormulaPrinter.Print(back));
    }

    [Fact]
    public void ATrimReferenceKeepsItsStoredValueAndIsNotWrittenAsAPlainRange()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["A1"].SetNumber(1);
        wb.Sheets[0]["C1"].Formula = "ROWS(A1:.A5)";
        wb.Recalculate();
        Assert.True(wb.Sheets[0]["C1"].Value.IsEmpty);
        foreach (OfficeFormat format in new[] { OfficeFormat.Xls, OfficeFormat.Xlsb, OfficeFormat.Ods })
        {
            using var ms = new MemoryStream();
            wb.SaveAs(ms, format);
            ms.Position = 0;
            using Workbook again = Workbook.Open(ms);
            Assert.NotEqual("ROWS(A1:A5)", again.Sheets[0]["C1"].Formula);
        }
    }

    [Fact]
    public void ACopiedSheetKeepsItsSpillFormulaDynamic()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["A1"].SetNumber(3);
        wb.Sheets[0]["B1"].SetDynamicArrayFormula("SEQUENCE(A1)");
        using Workbook destination = Workbook.Create();
        wb.Sheets[0].CopyTo(destination);
        using Workbook again = TestBook.Open(TestBook.Save(destination));
        Worksheet copy = again.Sheets[^1];
        Assert.True(Calc.CalcGraph.IsDynamicArray(copy.Store, 1, 2));
        copy["A1"].SetNumber(4);
        again.Recalculate();
        Assert.Equal(4, copy["B4"].Number);
    }

    [Fact]
    public void ATemplateThatAddsRowsMovesTheInputCellsOfADataTable()
    {
        using Workbook wb = Workbook.Create();
        Worksheet data = wb.Sheets[0];
        data["A1"].SetString("{% for it in items %}");
        data["A2"].SetString("{{ it }}");
        data["A3"].SetString("{% endfor %}");
        data["A5"].SetNumber(7);
        data["A6"].SetNumber(8);
        data["D5"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.DataTable, "D5:D6", -1, " dt2D=\"1\" dtr=\"0\" r1=\"A5\" r2=\"A6\"");

        using JsonDocument json = JsonDocument.Parse("{\"items\":[1,2,3,4]}");
        XlsxTemplateBinder.Render(wb, json);

        using Workbook again = TestBook.Open(TestBook.Save(wb));
        Worksheet ws = again.Sheets[0];
        int top = Enumerable.Range(1, 20).Single(r => ws[r, 4].FormulaDetail is { Kind: CellFormulaKind.DataTable });
        CellFormula table = ws[top, 4].FormulaDetail!;
        Assert.NotEqual(5, top);
        Assert.Contains("r1=\"A" + top + "\"", table.RawAttributes!, StringComparison.Ordinal);
        Assert.Contains("r2=\"A" + (top + 1) + "\"", table.RawAttributes!, StringComparison.Ordinal);
        Assert.Equal(7, ws[top, 1].Number);
    }
}

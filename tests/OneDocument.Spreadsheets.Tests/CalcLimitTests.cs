using RecursiveAI.OneDocument.Diagnostics;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// Formulas can ask for far more than the file that holds them: the text limit and the allocation limit apply at every step.
public class CalcLimitTests
{
    private static CellValue Calculate(string formula, OpenContext? context = null)
    {
        using var made = new MemoryStream();
        using (Workbook wb = Workbook.Create())
        {
            wb.Sheets[0]["A1"].Formula = formula;
            wb.SaveAs(made, OfficeFormat.Xlsx);
        }

        using Workbook opened = Workbook.Open(new MemoryStream(made.ToArray()), context ?? new OpenContext(), leaveOpen: false);
        opened.RecalculateAll();
        return opened.Sheets[0]["A1"].Value;
    }

    [Theory]
    [InlineData("LEN(REPT(\"a\",32767)&\"\")", 32767)]
    [InlineData("LEN(REPT(\"a\",16000)&REPT(\"a\",16000))", 32000)]
    public void Text_up_to_the_cell_limit_is_joined(string formula, double length) => Assert.Equal(length, Calculate(formula).Number);

    [Theory]
    [InlineData("REPT(\"a\",32767)&\"a\"")]
    [InlineData("LEN(REDUCE(\"a\",SEQUENCE(1000),LAMBDA(s,i,s&s)))")]
    [InlineData("CONCAT(REPT(\"a\",32767),\"a\")")]
    [InlineData("CONCATENATE(REPT(\"a\",32767),\"a\")")]
    [InlineData("SUBSTITUTE(REPT(\"a\",32767),\"a\",REPT(\"b\",32767))")]
    [InlineData("REGEXREPLACE(REPT(\"a\",32767),\"a\",REPT(\"b\",32767))")]
    [InlineData("REGEXREPLACE(REPT(\"a\",32767),\"a+\",REPT(\"$0\",16000))")]
    public void Text_past_the_cell_limit_is_a_value_error(string formula) => Assert.Equal(CellError.Value, Calculate(formula).Error);

    [Fact]
    public void Long_texts_in_an_array_count_against_the_allocation_limit()
    {
        var context = new OpenContext(new OfficeLimits { MaxAllocationBytes = 10_000_000 });
        long before = GC.GetAllocatedBytesForCurrentThread();
        Assert.Equal(CellError.Value, Calculate("ROWS(MAP(SEQUENCE(100000),LAMBDA(i,REPT(\"a\",30000))))", context).Error);
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 200_000_000);
        Assert.Contains((DefectCollection)context.Defects, d => d.Code == "calc.limit-exceeded");
    }

    [Theory]
    [InlineData("t=\"array\"", "", "1", 5)]
    [InlineData("t=\"array\"", " cm=\"1\"", "1", 0)]
    [InlineData("t=\"dataTable\" dt2D=\"0\" dtr=\"0\" r1=\"A1\"", "", "", 5)]
    public void A_formula_range_over_the_whole_sheet_is_not_filled(string kind, string cell, string formula, double left)
    {
        using var made = new MemoryStream();
        using (Workbook wb = Workbook.Create())
        {
            wb.Sheets[0]["B2"].Value = 5;
            wb.SaveAs(made, OfficeFormat.Xlsx);
        }

        made.Position = 0;
        var copy = new MemoryStream();
        copy.Write(made.ToArray());
        using (var zip = new System.IO.Compression.ZipArchive(copy, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "xl/worksheets/sheet1.xml";
            string xml;
            using (var reader = new StreamReader(zip.GetEntry(name)!.Open()))
            {
                xml = reader.ReadToEnd();
            }

            zip.GetEntry(name)!.Delete();
            string anchor = "<row r=\"1\"><c r=\"B1\"" + cell + "><f " + kind + " ref=\"B1:XFD1048576\">" + formula + "</f></c></row>";
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml.Replace("<sheetData>", "<sheetData>" + anchor, StringComparison.Ordinal));
        }

        var context = new OpenContext();
        using Workbook opened = Workbook.Open(new MemoryStream(copy.ToArray()), context, leaveOpen: false);
        long before = GC.GetAllocatedBytesForCurrentThread();
        opened.RecalculateAll();
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 100_000_000);
        // A dynamic array owns the range it spilled over before and clears it; the others leave stored values alone.
        Assert.Equal(left, opened.Sheets[0]["B2"].Value.Number);
    }
}

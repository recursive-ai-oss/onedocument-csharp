using RecursiveAI.OneDocument.Spreadsheets.Biff;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

public sealed class XlsManySheetsTests
{
    // Adding the sheets one at a time would rewrite the sheet list for every one, so four times the sheets would take sixteen
    // times the memory.
    [Fact]
    public void OpeningCostsInProportionToTheNumberOfSheets()
    {
        _ = Allocated(10);
        long small = Allocated(500);
        long large = Allocated(2000);
        Assert.True(large < small * 6, $"500 sheets allocated {small} bytes, 2000 sheets {large}.");
    }

    [Fact]
    public void SheetsKeepTheirNamesAndOrder()
    {
        byte[] file = XlsBuilder.Workbook([("One", []), ("a'b&<c", []), ("one", []), ("Sheet3", []), ("", [])]);
        using Workbook wb = XlsConverter.ToWorkbook(XlsBuilder.Source(file));
        string[] names = ["One", "a'b&<c", "Sheet3", "Sheet4", "Sheet5"];
        Assert.Equal(names, wb.Sheets.Select(s => s.Name));

        using var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);
        saved.Position = 0;
        using Workbook again = Workbook.Open(saved);
        Assert.Equal(names, again.Sheets.Select(s => s.Name));
    }

    private static long Allocated(int sheets)
    {
        byte[] file = XlsBuilder.Workbook([.. Enumerable.Range(1, sheets).Select(i => ("S" + i, Array.Empty<byte[]>()))]);
        long before = GC.GetAllocatedBytesForCurrentThread();
        using Workbook wb = XlsConverter.ToWorkbook(XlsBuilder.Source(file));
        Assert.Equal(sheets, wb.Sheets.Count);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}

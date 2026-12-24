using RecursiveAI.OneDocument.Spreadsheets.Biff;
using RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>A long shared text named by many cells is written once per cell by the text formats, so what is written again is limited.</summary>
public sealed class RepeatedTextLimitTests
{
    [Theory]
    [InlineData(OfficeFormat.Ods)]
    [InlineData(OfficeFormat.Html)]
    [InlineData(OfficeFormat.Markdown)]
    public void ALongTextInManyCellsStopsAtTheAllocationLimit(OfficeFormat format)
    {
        using Workbook wb = Open(new string('x', 2000), 100);
        var ex = Assert.Throws<OfficeLimitException>(() => wb.SaveAs(new MemoryStream(), format));
        Assert.Equal(nameof(OfficeLimits.MaxAllocationBytes), ex.LimitName);
        Assert.Contains("OfficeLimits.MaxAllocationBytes", ex.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(1000, 500)]
    [InlineData(20_000, 1)]
    public void ShortTextsAndTextsWrittenOnceAreNotCounted(int length, int cells)
    {
        using Workbook wb = Open(new string('x', length), cells);
        foreach (OfficeFormat format in new[] { OfficeFormat.Ods, OfficeFormat.Html, OfficeFormat.Markdown })
        {
            wb.SaveAs(new MemoryStream(), format);
        }
    }

    private static Workbook Open(string text, int cells)
    {
        byte[][] records = [.. Enumerable.Range(0, cells).Select(r => XlsBuilder.LabelSst(r, 0, 15, 0))];
        byte[] file = XlsBuilder.Workbook([("S", records)], sst: [text]);
        return XlsConverter.ToWorkbook(XlsBuilder.Source(file), new OpenContext(new OfficeLimits { MaxAllocationBytes = 100_000 }));
    }
}

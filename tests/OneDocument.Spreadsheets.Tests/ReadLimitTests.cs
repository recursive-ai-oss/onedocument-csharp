using System.IO.Compression;
using RecursiveAI.OneDocument.Spreadsheets.Streaming;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// A limit reached while a file is read is reported as the library's own exception, whichever layer notices it.
public class ReadLimitTests
{
    private static byte[] Saved(OfficeFormat format)
    {
        using var made = new MemoryStream();
        using (Workbook wb = Workbook.Create())
        {
            wb.Sheets[0]["A1"].SetString("a value that needs more than sixteen bytes to store");
            wb.SaveAs(made, format);
        }

        return made.ToArray();
    }

    [Fact]
    public void An_expansion_limit_met_while_a_large_part_streams_is_a_limit_exception()
    {
        var file = new MemoryStream();
        file.Write(Saved(OfficeFormat.Xlsx));
        using (var zip = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "xl/worksheets/sheet1.xml";
            string xml;
            using (var reader = new StreamReader(zip.GetEntry(name)!.Open()))
            {
                xml = reader.ReadToEnd();
            }

            zip.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml.Replace("</sheetData>", new string(' ', 40_000_000) + "</sheetData>", StringComparison.Ordinal));
        }

        OfficeLimitException refused = Assert.Throws<OfficeLimitException>(() =>
        {
            using Workbook wb = Workbook.Open(new MemoryStream(file.ToArray()));
            wb.RecalculateAll();
        });
        Assert.Equal(nameof(OfficeLimits.MaxExpansionRatio), refused.LimitName);
    }

    [Fact]
    public void A_binary_record_past_the_record_size_limit_is_refused()
    {
        byte[] file = Saved(OfficeFormat.Xls);
        var context = new OpenContext(new OfficeLimits { MaxRecordSize = 16 });
        OfficeLimitException refused = Assert.Throws<OfficeLimitException>(() =>
        {
            using Workbook wb = Workbook.Open(new MemoryStream(file), context, leaveOpen: false);
            _ = wb.Sheets[0]["A1"].Value;
        });
        Assert.Equal(nameof(OfficeLimits.MaxRecordSize), refused.LimitName);

        Assert.Throws<OfficeLimitException>(() =>
        {
            using XlsStreamReader cursors = XlsStreamReader.Open(new MemoryStream(file), context);
        });
    }
}

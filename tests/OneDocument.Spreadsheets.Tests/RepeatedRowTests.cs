using System.IO.Compression;
using System.Text;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// A sheet may state one row in several pieces. They are merged, later pieces winning, at a cost that grows with their number.
public sealed class RepeatedRowTests
{
    private static byte[] Book(string rows)
    {
        const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string Pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string text)
            {
                using Stream entry = zip.CreateEntry(name).Open();
                entry.Write(Encoding.UTF8.GetBytes(text));
            }

            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"{Pkg}\"><Relationship Id=\"r1\" Type=\"{Rel}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Add("xl/workbook.xml", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{Rel}\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"r1\"/></sheets></workbook>");
            Add("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{Pkg}\"><Relationship Id=\"r1\" Type=\"{Rel}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            Add("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{Main}\"><sheetData>{rows}</sheetData></worksheet>");
        }

        return stream.ToArray();
    }

    private static string Cell(string address, int value) => $"<c r=\"{address}\"><v>{value}</v></c>";

    [Fact]
    public void LaterPiecesOfARowWin()
    {
        using Workbook workbook = Workbook.Open(new MemoryStream(Book(
            "<row r=\"1\" ht=\"20\" customHeight=\"1\">" + Cell("B1", 1) + Cell("D1", 2) + "</row>" +
            "<row r=\"2\">" + Cell("A2", 3) + "</row>" +
            "<row r=\"1\">" + Cell("A1", 4) + Cell("D1", 5) + "</row>" +
            "<row r=\"1\" ht=\"30\" customHeight=\"1\">" + Cell("C1", 6) + Cell("A1", 7) + "</row>")));
        Worksheet sheet = workbook.Sheets[0];
        double[] row = [sheet["A1"].Value.Number, sheet["B1"].Value.Number, sheet["C1"].Value.Number, sheet["D1"].Value.Number];
        Assert.Equal("7 1 6 5", string.Join(' ', row));
        Assert.Equal(3.0, sheet["A2"].Value.Number);
        Assert.Equal(30, sheet.GetRow(1).Height);
        Assert.Contains(workbook.Defects, d => d.Code == "xlsx.row-out-of-order");
    }

    private static long Allocated(int pieces)
    {
        var rows = new StringBuilder();
        for (int i = 0; i < pieces; i++)
        {
            rows.Append("<row r=\"1\">").Append(Cell(CellAddress.ColumnName((i % 16000) + 1) + "1", i)).Append("</row>");
        }

        using Workbook workbook = Workbook.Open(new MemoryStream(Book(rows.ToString())));
        long before = GC.GetAllocatedBytesForCurrentThread();
        Assert.Equal(0.0, workbook.Sheets[0]["A1"].Value.Number);
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    [Fact]
    public void TheWorkOfMergingGrowsWithThePieces()
    {
        Allocated(200);
        long small = Allocated(2000);
        long large = Allocated(16000);
        Assert.True(large < small * 8 * 2, $"8 times the pieces took {(double)large / small:0.0} times the work.");
    }
}

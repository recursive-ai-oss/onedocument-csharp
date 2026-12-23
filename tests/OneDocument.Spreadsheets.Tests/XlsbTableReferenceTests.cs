using System.IO.Compression;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

// Structured references in the binary workbook format: the reference token names the sheet of its table.
public class XlsbTableReferenceTests
{
    private static Workbook Book()
    {
        Workbook wb = Workbook.Create();
        wb.Sheets[0].Rename("Summary");
        wb.Sheets.Add("Data");
        Worksheet data = wb.Sheets["Data"];
        data["A1"].SetString("Item");
        data["B1"].SetString("Qty");
        data["C1"].SetString("Twice");
        data["B2"].Value = 4;
        data["B3"].Value = 5;
        data.Tables.Add("Stock", CellRange.Parse("A1:C3"));
        data["C2"].Formula = "[@Qty]*2";
        data["C3"].Formula = "Stock[[#This Row],[Qty]]*2";
        wb.Sheets["Summary"]["A1"].Formula = "SUM(Stock[Qty])";
        wb.Names.Add("AllQty", "SUM(Stock[Qty])");
        return wb;
    }

    private static List<byte[]> Parts(byte[] file, out byte[] workbook)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        var sheets = new List<byte[]>();
        workbook = [];
        foreach (ZipArchiveEntry entry in zip.Entries)
        {
            using var bytes = new MemoryStream();
            using (Stream stream = entry.Open())
            {
                stream.CopyTo(bytes);
            }

            if (entry.FullName == "xl/workbook.bin")
            {
                workbook = bytes.ToArray();
            }
            else if (entry.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) && entry.FullName.EndsWith(".bin", StringComparison.Ordinal))
            {
                sheets.Add(bytes.ToArray());
            }
        }

        return sheets;
    }

    // The sheet each PtgList (0x18 0x19, the reference class in bits 5 and 6 of the first byte) stands for, through BrtExternSheet.
    private static List<int> ListSheets(byte[] file)
    {
        List<byte[]> sheets = Parts(file, out byte[] workbook);
        var xtis = new List<int>();
        var found = new List<int>();
        foreach (byte[] part in sheets.Prepend(workbook))
        {
            var reader = new XlsbRecordReader(part, new OpenContext(), "part");
            while (reader.Read())
            {
                ReadOnlySpan<byte> d = reader.Data;
                if (reader.Type == XlsbRecordType.ExternSheet)
                {
                    for (int i = 0; i < BitConverter.ToInt32(d); i++)
                    {
                        xtis.Add(BitConverter.ToInt32(d.Slice(8 + (12 * i), 4)));
                    }
                }
            }
        }

        foreach (byte[] part in sheets.Prepend(workbook))
        {
            var reader = new XlsbRecordReader(part, new OpenContext(), "part");
            while (reader.Read())
            {
                ReadOnlySpan<byte> d = reader.Data;
                for (int i = 0; i + 14 <= d.Length; i++)
                {
                    // ptg, eptg, ixti, flags, then the table's id (1).
                    if (d[i] == 0x18 && d[i + 1] == 0x19 && BitConverter.ToInt32(d.Slice(i + 6, 4)) == 1)
                    {
                        found.Add(xtis[BitConverter.ToUInt16(d.Slice(i + 2, 2))]);
                    }
                }
            }
        }

        return found;
    }

    private static byte[] Save(Workbook wb)
    {
        using var made = new MemoryStream();
        wb.SaveAs(made, OfficeFormat.Xlsb);
        return made.ToArray();
    }

    private static void AssertFormulas(byte[] file)
    {
        using Workbook read = Workbook.Open(new MemoryStream(file));
        Assert.Equal("SUM(Stock[Qty])", read.Sheets["Summary"]["A1"].Formula);
        Assert.Equal("Stock[[#This Row],[Qty]]*2", read.Sheets["Data"]["C2"].Formula);
        Assert.Equal("SUM(Stock[Qty])", read.Names.Single(n => n.Name == "AllQty").Formula);
    }

    [Fact]
    public void A_table_reference_names_the_sheet_of_the_table()
    {
        using Workbook wb = Book();
        byte[] file = Save(wb);
        List<int> sheets = ListSheets(file);
        Assert.Equal(4, sheets.Count);
        Assert.All(sheets, s => Assert.Equal(1, s));
        AssertFormulas(file);
    }

    [Fact]
    public void Renaming_the_sheet_of_the_table_keeps_the_references_on_it()
    {
        using Workbook made = Book();
        using Workbook wb = Workbook.Open(new MemoryStream(Save(made)));
        wb.Sheets["Data"].Rename("Stock data");
        byte[] file = Save(wb);
        Assert.All(ListSheets(file), s => Assert.Equal(1, s));
        using Workbook read = Workbook.Open(new MemoryStream(file));
        Assert.Equal("SUM(Stock[Qty])", read.Sheets["Summary"]["A1"].Formula);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_python_formula_is_kept_only_with_the_script_part(bool withScripts)
    {
        using var made = new MemoryStream();
        using (Workbook wb = Workbook.Create())
        {
            wb.Sheets[0]["A1"].Formula = "PY(0,1)";
            if (withScripts)
            {
                wb.Package.AddPart("/xl/python.xml", "application/vnd.ms-excel.python+xml", "<python/>"u8.ToArray());
            }

            var loss = new LossReport();
            wb.SaveAs(made, OfficeFormat.Xlsb, loss);
            Assert.Equal(!withScripts, loss.Items.Any(i => i.Code == "loss.xlsb-formula-python"));
        }

        using var zip = new ZipArchive(new MemoryStream(made.ToArray()));
        Assert.Equal(withScripts, zip.GetEntry("xl/python.xml") is not null);
    }
}

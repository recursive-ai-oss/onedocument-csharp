using System.Buffers.Binary;
using System.IO.Compression;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>
/// The records of array formulas and data tables in the binary formats. Excel ends without a message on a file that leaves a cell of an
/// array's range without a record, and answers <c>#VALUE!</c> where a value is asked for and the token is a reference.
/// </summary>
public class BinaryArrayFormulaTests
{
    static BinaryArrayFormulaTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private static Workbook Blocks()
    {
        Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws.Rename("Data");
        ws["A2"].SetNumber(2);
        ws["A3"].SetNumber(3);
        ws["A4"].SetNumber(4);
        // Only the first cell of each range is in the sheet; rows 8, 9 and 12 hold nothing at all.
        ws["B1"].FormulaDetail = new CellFormula("A2:A4*2", CellFormulaKind.Array, "B1:C2");
        ws["B7"].FormulaDetail = new CellFormula("A2:A4*10", CellFormulaKind.Array, "B7:B9");
        ws["D11"].Formula = "=A2*100";
        ws["E11"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.DataTable, "E11:E12", -1, "dt2D=\"0\" dtr=\"0\" r1=\"A2\"");
        ws["B3"].Formula = "=A3*5";
        return wb;
    }

    private static byte[] Save(Workbook wb, OfficeFormat format)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms, format);
        return ms.ToArray();
    }

    private static List<(int Id, byte[] Data)> Biff(byte[] file)
    {
        using var cfb = RecursiveAI.OneDocument.Cfb.CfbPackage.Open(new MemoryStream(file));
        byte[] s = cfb.FindPart("/Workbook")!.GetBytes().ToArray();
        var records = new List<(int, byte[])>();
        for (int at = 0; at + 4 <= s.Length;)
        {
            int length = U16(s, at + 2);
            records.Add((U16(s, at), s[(at + 4)..(at + 4 + length)]));
            at += 4 + length;
        }

        return records;
    }

    private static int U16(byte[] d, int at) => BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(at));

    private static int I32(byte[] d, int at) => BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at));

    // The tokens of each FORMULA record ([MS-XLS] §2.4.127), by zero-based cell.
    private static Dictionary<(int Row, int Column), byte[]> Formulas(List<(int Id, byte[] Data)> records) =>
        records.Where(r => r.Id == 0x0006).ToDictionary(r => (U16(r.Data, 0), U16(r.Data, 2)), r => r.Data[22..(22 + U16(r.Data, 20))]);

    private static string Hex(byte[] d) => Convert.ToHexStringLower(d);

    [Fact]
    public void EveryCellOfAnArrayOrDataTableHasARecordInXls()
    {
        using Workbook wb = Blocks();
        List<(int Id, byte[] Data)> records = Biff(Save(wb, OfficeFormat.Xls));
        Dictionary<(int Row, int Column), byte[]> formulas = Formulas(records);
        List<byte[]> ranges = records.Where(r => r.Id is 0x0221 or 0x0236).Select(r => r.Data).ToList();
        Assert.Equal(3, ranges.Count);
        byte[] dimensions = records.Single(r => r.Id == 0x0200).Data;
        foreach (byte[] range in ranges)
        {
            for (int row = U16(range, 0); row <= U16(range, 2); row++)
            {
                byte[] rowRecord = records.Single(r => r.Id == 0x0208 && U16(r.Data, 0) == row).Data;
                for (int column = range[4]; column <= range[5]; column++)
                {
                    Assert.True(formulas.ContainsKey((row, column)), "no FORMULA record at " + row + "," + column);
                    Assert.InRange(column, U16(rowRecord, 2), U16(rowRecord, 4) - 1);
                    Assert.InRange(row, I32(dimensions, 0), I32(dimensions, 4) - 1);
                    Assert.InRange(column, U16(dimensions, 8), U16(dimensions, 10) - 1);
                }
            }
        }

        using Workbook again = Workbook.Open(new MemoryStream(Save(wb, OfficeFormat.Xls)));
        Assert.Equal("B7:B9", again.Sheets[0]["B7"].FormulaDetail!.Reference);
        Assert.Equal("E11:E12", again.Sheets[0]["E11"].FormulaDetail!.Reference);
    }

    private static List<(int Id, byte[] Data)> Sheet(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var ms = new MemoryStream();
        using (Stream s = zip.GetEntry("xl/worksheets/sheet1.bin")!.Open())
        {
            s.CopyTo(ms);
        }

        var reader = new Xlsb.XlsbRecordReader(ms.ToArray(), new OpenContext(), "/sheet1.bin");
        var records = new List<(int, byte[])>();
        while (reader.Read())
        {
            records.Add((reader.Type, reader.Data.ToArray()));
        }

        return records;
    }

    // Cell records by zero-based cell, with the row taken from the BrtRowHdr before them.
    private static Dictionary<(int Row, int Column), (int Id, byte[] Data)> Cells(List<(int Id, byte[] Data)> records)
    {
        var cells = new Dictionary<(int, int), (int, byte[])>();
        int row = -1;
        foreach ((int id, byte[] data) in records)
        {
            if (id == 0)
            {
                Assert.True(I32(data, 0) > row, "rows out of order");
                row = I32(data, 0);
            }
            else if (id is >= 1 and <= 11)
            {
                cells.Add((row, I32(data, 0)), (id, data));
            }
        }

        return cells;
    }

    [Fact]
    public void EveryCellOfAnArrayHasARecordInXlsb()
    {
        using Workbook wb = Blocks();
        List<(int Id, byte[] Data)> records = Sheet(Save(wb, OfficeFormat.Xlsb));
        Dictionary<(int Row, int Column), (int Id, byte[] Data)> cells = Cells(records);
        List<byte[]> arrays = records.Where(r => r.Id == 426).Select(r => r.Data).ToList();
        Assert.Equal(2, arrays.Count);
        // A sheet with a stated used range (BrtWsDim) has to state one that holds the arrays.
        byte[]? dimension = records.SingleOrDefault(r => r.Id == 148).Data;
        foreach (byte[] array in arrays)
        {
            for (int row = I32(array, 0); row <= I32(array, 4); row++)
            {
                byte[] header = records.Single(r => r.Id == 0 && I32(r.Data, 0) == row).Data;
                for (int column = I32(array, 8); column <= I32(array, 12); column++)
                {
                    Assert.True(cells.TryGetValue((row, column), out (int Id, byte[] Data) cell), "no record at " + row + "," + column);
                    Assert.InRange(cell.Id, 8, 11);
                    // BrtRowHdr ([MS-XLSB] §2.4.772): the number of spans at byte 13, then the first and last column of each.
                    Assert.InRange(column, I32(header, 17), I32(header, 21));
                    if (dimension is not null)
                    {
                        Assert.InRange(row, I32(dimension, 0), I32(dimension, 4));
                        Assert.InRange(column, I32(dimension, 8), I32(dimension, 12));
                    }
                }
            }
        }
    }

    [Theory]
    [InlineData(OfficeFormat.Xls)]
    [InlineData(OfficeFormat.Xlsb)]
    public void AnArrayThatCannotBeWrittenLeavesNoCellPointingAtIt(OfficeFormat format)
    {
        using Workbook wb = Blocks();
        wb.Sheets[0]["B7"].FormulaDetail = new CellFormula("A2.:.A4*10", CellFormulaKind.Array, "B7:B9");
        using Workbook again = Workbook.Open(new MemoryStream(Save(wb, format)));
        Assert.Null(again.Sheets[0]["B7"].FormulaDetail);
        Assert.Null(again.Sheets[0]["B8"].FormulaDetail);
    }

    // The expected bytes are those Excel 16.0.20625 wrote when it saved the same formulas as .xls.
    [Theory]
    [InlineData("B1", "450100030000c000c01e020005")]
    [InlineData("B3", "440200 00c01e050005")]
    [InlineData("D11", "440100 00c01e640005")]
    public void XlsTokenClassesAreThoseExcelWrites(string cell, string expected)
    {
        using Workbook wb = Blocks();
        List<(int Id, byte[] Data)> records = Biff(Save(wb, OfficeFormat.Xls));
        CellAddress at = CellAddress.Parse(cell);
        byte[] rgce = Formulas(records)[(at.Row - 1, at.Column - 1)];
        if (rgce[0] == 0x01)
        {
            // The body of an array: range, flags, four unused bytes, then the length and the tokens ([MS-XLS] §2.4.4).
            byte[] array = records.First(r => r.Id == 0x0221 && U16(r.Data, 0) == at.Row - 1 && r.Data[4] == at.Column - 1).Data;
            rgce = array[14..(14 + U16(array, 12))];
        }

        Assert.Equal(expected.Replace(" ", string.Empty, StringComparison.Ordinal), Hex(rgce));
    }

    // Reference, value and array classes as Excel writes them: A1 is 24, 44 or 64, A1:A3 is 25, 45 or 65. SUM of one argument is 19 10.
    [Theory]
    [InlineData("A1", false, "44000000c0")]
    [InlineData("SUM(A1:A3)", false, "250000020000c000c019100000")]
    [InlineData("ABS(A1)", false, "44000000c0411800")]
    [InlineData("ROWS(A1:A3)", false, "250000020000c000c0414c00")]
    [InlineData("SUMPRODUCT(A1:A3,B1:B3)", false, "650000020000c000c0650000020001c001c04202e400")]
    [InlineData("SUM(OFFSET(A1,1,0))", false, "19010000 24000000c01e01001e000022034e0019100000")]
    [InlineData("ABS(A1:A3)", true, "450000020000c000c0411800")]
    [InlineData("SUM(A1:A3*2)", true, "650000020000c000c01e02000519100000")]
    [InlineData("MAX(A1:A3+A1)", true, "650000020000c000c064000000c00342010700")]
    public void XlsOperandsTakeTheClassTheirPlaceAsksFor(string formula, bool array, string expected)
    {
        using Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws["D5"].FormulaDetail = array ? new CellFormula(formula, CellFormulaKind.Array, "D5") : new CellFormula(formula);
        List<(int Id, byte[] Data)> records = Biff(Save(wb, OfficeFormat.Xls));
        byte[] rgce = Formulas(records)[(4, 3)];
        if (array)
        {
            byte[] body = records.Single(r => r.Id == 0x0221).Data;
            rgce = body[14..(14 + U16(body, 12))];
        }

        Assert.Equal(expected.Replace(" ", string.Empty, StringComparison.Ordinal), Hex(rgce));
    }

    // The jump tables of CHOOSE and IFERROR as Excel writes them; with other offsets Excel does not open the workbook.
    [Theory]
    [InlineData("CHOOSE(A2,A3,A4)", "19040200060011001c00")]
    [InlineData("IFERROR(A3/0,A4)", "19800700")]
    public void XlsbJumpsAreThoseExcelWrites(string formula, string expected)
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["D5"].Formula = "=" + formula;
        Assert.Contains(expected, Hex(Cells(Sheet(Save(wb, OfficeFormat.Xlsb)))[(4, 3)].Data), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeFormat.Xls)]
    [InlineData(OfficeFormat.Xlsb)]
    public void FunctionsStoredByNameReadBack(OfficeFormat format)
    {
        // A former add-in function, the newer functions, a worksheet-only one, a Thai one and a volatile one.
        string[] formulas = ["EDATE(A1,1)", "_xlfn._xlws.FILTER(A1:A3,B1:B3)", "WORKDAY.INTL(A1,1)", "BAHTTEXT(A1)", "SUM(OFFSET(A1,1,0))", "IFERROR(CHOOSE(A1,A2,A3),0)"];
        using Workbook wb = Workbook.Create();
        for (int i = 0; i < formulas.Length; i++)
        {
            wb.Sheets[0]["D" + (i + 1)].Formula = "=" + formulas[i];
        }

        using Workbook again = Workbook.Open(new MemoryStream(Save(wb, format)));
        for (int i = 0; i < formulas.Length; i++)
        {
            Assert.Equal(formulas[i], again.Sheets[0]["D" + (i + 1)].Formula);
        }
    }

    [Fact]
    public void XlsNamesAndListsGiveReferencesAndRulesGiveValues()
    {
        using Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws.Rename("Data");
        wb.Names.Add("Block", "Data!$A$1:$A$3");
        ws.Validations.Add(new CellRange(new CellAddress(1, 3), new CellAddress(1, 3)), DataValidationSpec.ListFromRange("$A$1:$A$3"));
        ws.ConditionalFormats.Add(new CellRange(new CellAddress(1, 4), new CellAddress(1, 4)), ConditionalRuleSpec.Expression("A1>0", wb.Styles.AddDifferentialFormat(new DifferentialFormat(new CellFont(Bold: true)))));
        ws["E1"].Formula = "=Block";
        ws["E2"].Formula = "=SUM(Block)";
        List<(int Id, byte[] Data)> records = Biff(Save(wb, OfficeFormat.Xls));
        string all = string.Join(' ', records.Where(r => r.Id is 0x0018 or 0x01BE or 0x01B1).Select(r => Hex(r.Data)));
        Assert.Contains("3b00000000020000000000", all, StringComparison.Ordinal);
        Assert.Contains("250000020000000000", all, StringComparison.Ordinal);
        Assert.Contains("4c0000fdff", all, StringComparison.Ordinal);
        Assert.StartsWith("43", Hex(Formulas(records)[(0, 4)]), StringComparison.Ordinal);
        Assert.StartsWith("23", Hex(Formulas(records)[(1, 4)]), StringComparison.Ordinal);
    }

    [Fact]
    public void XlsbValueParametersTakeTheValueOfAReference()
    {
        using Workbook wb = Workbook.Create();
        wb.Sheets[0]["D5"].Formula = "=VLOOKUP(A1,A1:B3,2,FALSE)";
        byte[] cell = Cells(Sheet(Save(wb, OfficeFormat.Xlsb)))[(4, 3)].Data;
        // Column, style, an eight-byte result, flags, the token length, then PtgRef in the value class.
        Assert.Contains("4400000000", Hex(cell), StringComparison.Ordinal);
    }
}

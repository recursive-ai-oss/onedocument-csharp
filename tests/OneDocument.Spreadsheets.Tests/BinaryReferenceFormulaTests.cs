using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Packaging;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>
/// What binary workbooks hold around unions, intersections and computed ranges, the names their formulas need, and the values of cells
/// whose formula they cannot hold. The expected tokens are the ones Excel writes for the same formulas.
/// </summary>
public class BinaryReferenceFormulaTests
{
    static BinaryReferenceFormulaTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private static Workbook Numbers()
    {
        Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws.Rename("Data");
        for (int row = 2; row <= 4; row++)
        {
            ws["A" + row].SetNumber(row);
            ws["B" + row].SetNumber(row * 10);
        }

        return wb;
    }

    private static byte[] Save(Workbook wb, OfficeFormat format)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms, format);
        return ms.ToArray();
    }

    private static int U16(byte[] d, int at) => BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(at));

    private static int I32(byte[] d, int at) => BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(at));

    private static string Hex(byte[] d) => Convert.ToHexStringLower(d);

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

    private static List<(int Id, byte[] Data)> Binary(byte[] file, string part)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var ms = new MemoryStream();
        using (Stream s = zip.GetEntry(part)!.Open())
        {
            s.CopyTo(ms);
        }

        var reader = new Xlsb.XlsbRecordReader(ms.ToArray(), new OpenContext(), "/" + part);
        var records = new List<(int, byte[])>();
        while (reader.Read())
        {
            records.Add((reader.Type, reader.Data.ToArray()));
        }

        return records;
    }

    // The tokens and extra data of the formula in a cell of the first column that has one ([MS-XLS] §2.4.127).
    private static (string Rgce, string Rgcb) XlsFormula(byte[] file, int row)
    {
        byte[] d = Biff(file).Single(r => r.Id == 0x0006 && U16(r.Data, 0) == row && U16(r.Data, 2) == 3).Data;
        int cce = U16(d, 20);
        return (Hex(d[22..(22 + cce)]), Hex(d[(22 + cce)..]));
    }

    // The same from a BrtFmlaNum or BrtFmlaError cell of column D ([MS-XLSB] §2.4.655).
    private static (string Rgce, string Rgcb) XlsbFormula(byte[] file, int row)
    {
        int current = -1;
        foreach ((int id, byte[] d) in Binary(file, "xl/worksheets/sheet1.bin"))
        {
            if (id == 0)
            {
                current = I32(d, 0);
            }
            else if (current == row && id is 9 or 11 && I32(d, 0) == 3)
            {
                int at = 8 + (id == 9 ? 8 : 1) + 2;
                int cce = I32(d, at);
                return (Hex(d[(at + 4)..(at + 4 + cce)]), Hex(d[(at + 4 + cce)..]));
            }
        }

        throw new InvalidOperationException("no formula in row " + row);
    }

    [Theory]
    // Several areas as arguments, an intersection where a reference and where a value is asked for, a union where a value is asked for,
    // a range up to what a function returns.
    [InlineData("SUM((A2:A4,B2:B4))", "26000000001300250100030000c000c0250100030001c001c0101519100000", "020001000300000000000100030001000100")]
    [InlineData("SUM(A2:B4 A3:B3)", "26000000001300250100030000c001c0250200020000c001c00f19100000", "01000200020000000100")]
    [InlineData("SUM(A2:B4 A3:B3*2)", "46000000001300250100030000c001c0250200020000c001c00f1e02000519100000", "01000200020000000100")]
    [InlineData("SUM((A2:A4,B2:B4)*1)", "470f0000001300250100030000c000c0250100030001c001c010151e01000519100000", "")]
    [InlineData("SUM(A2:INDEX(A2:A4,2))", "29160024010000c0250100030000c000c01e020022021d001119100000", "")]
    public void ReferenceExpressionsInXlsAreAsExcelWritesThem(string formula, string rgce, string rgcb)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = formula;
        byte[] saved = Save(wb, OfficeFormat.Xls);
        Assert.Equal((rgce, rgcb), XlsFormula(saved, 1));
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal(formula, again.Sheets[0]["D2"].Formula);
    }

    [Theory]
    [InlineData("SUM((A2:A4,B2:B4))", "26000000001b0025010000000300000000c000c025010000000300000001c001c0101519100000",
        "24000000020000000100000003000000000000000000000001000000030000000100000001000000")]
    [InlineData("SUM(A2:B4 A3:B3*2)", "46000000001b0025010000000300000000c001c025020000000200000000c001c00f1e02000519100000",
        "140000000100000002000000020000000000000001000000")]
    [InlineData("SUM((A2:A4,B2:B4)*1)", "470f0000001b0025010000000300000000c000c025010000000300000001c001c010151e01000519100000", "00000000")]
    [InlineData("SUM(A2:INDEX(A2:A4,2))", "291c00240100000000c025010000000300000000c000c01e020022021d001119100000", "00000000")]
    public void ReferenceExpressionsInXlsbAreAsExcelWritesThem(string formula, string rgce, string rgcb)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = formula;
        byte[] saved = Save(wb, OfficeFormat.Xlsb);
        Assert.Equal((rgce, rgcb), XlsbFormula(saved, 1));
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal(formula, again.Sheets[0]["D2"].Formula);
    }

    // [MS-XLS] §2.4.150 Lbl: flags, key, cch, cce, two unused, itab, four lengths, then the name.
    private static List<string> XlsNames(List<(int Id, byte[] Data)> records) =>
        records.Where(r => r.Id == 0x0018).Select(r => r.Data[14] == 0
            ? Encoding.Latin1.GetString(r.Data, 15, r.Data[3])
            : Encoding.Unicode.GetString(r.Data, 15, 2 * r.Data[3])).ToList();

    [Fact]
    public void NamesThatOnlyRulesUseAreListedInXls()
    {
        using Workbook wb = Numbers();
        wb.Sheets.Add("Other");
        wb.Sheets["Other"]["A1"].SetNumber(1);
        Worksheet ws = wb.Sheets["Data"];
        ws.Validations.Add(CellRange.Parse("F1"), DataValidationSpec.Custom("IFERROR(F1,0)>0"));
        ws.Validations.Add(CellRange.Parse("F2"), DataValidationSpec.ListFromRange("_xlfn.XLOOKUP(1,$B$2:$B$4,$A$2:$A$4)"));
        ws.Validations.Add(CellRange.Parse("F3"), DataValidationSpec.ListFromRange("Other!$A$1:$A$2"));
        ws.ConditionalFormats.Add(CellRange.Parse("A2:A4"), ConditionalRuleSpec.Expression("MAXIFS($A$2:$A$4,$B$2:$B$4,\">0\")>1", 0));

        ws["D2"].Formula = "EDATE(Other!$A$1,1)";

        List<(int Id, byte[] Data)> records = Biff(Save(wb, OfficeFormat.Xls));
        Assert.DoesNotContain(wb.ExportLoss!.Items, i => i.Code is "loss.data-validation" or "loss.conditional-formats");
        List<string> names = XlsNames(records);
        Assert.Contains("_xlfn.IFERROR", names);
        Assert.Contains("_xlfn.XLOOKUP", names);
        Assert.Contains("_xlfn.MAXIFS", names);
        // The add-in book that EDATE is called through, and the entries for the other sheet.
        Assert.Contains(records, r => r.Id == 0x01AE && r.Data.Length == 4 && U16(r.Data, 2) == 0x3A01);
        Assert.Contains(records, r => r.Id == 0x0017 && U16(r.Data, 0) >= 2);
    }

    // What a rule must not hold ([MS-XLS] §2.5.198.5 and §2.5.198.9, [MS-XLSB] §2.5.98.6 and §2.5.98.8). Excel does not open the file
    // otherwise.
    [Theory]
    [InlineData("SUM((A2,B2))>0")]
    [InlineData("SUM(A2:B4 A3:B3)>0")]
    [InlineData("OR(A2={1,2})")]
    [InlineData("Other!$A$1>0")]
    [InlineData("SUM(Other!$A$1:$A$2)>0")]
    [InlineData("A2:A4")]
    public void ARuleExcelCannotHoldIsLeftOutAndReported(string formula)
    {
        using Workbook wb = Numbers();
        wb.Sheets.Add("Other");
        wb.Sheets["Other"]["A1"].SetNumber(1);
        Worksheet ws = wb.Sheets["Data"];
        ws.Validations.Add(CellRange.Parse("F1"), DataValidationSpec.Custom(formula));
        ws.Validations.Add(CellRange.Parse("F2"), DataValidationSpec.Custom("F2>0"));
        ws.ConditionalFormats.Add(CellRange.Parse("A2:A4"), ConditionalRuleSpec.Expression(formula, 0));
        ws.ConditionalFormats.Add(CellRange.Parse("B2:B4"), ConditionalRuleSpec.Expression("B2>0", 0));

        AssertOneRuleOfEachKind(wb, OfficeFormat.Xls, "loss.data-validation", "loss.conditional-formats");
        AssertOneRuleOfEachKind(wb, OfficeFormat.Xlsb, "loss.xlsb-validation-dropped", "loss.xlsb-conditional-format-rule");
    }

    [Theory]
    [InlineData("{1,2,3}")]
    [InlineData("($A$2,$A$3)")]
    public void AListSourceExcelCannotOpenIsLeftOutAndReported(string source)
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws.Validations.Add(CellRange.Parse("F1"), DataValidationSpec.ListFromRange(source));
        foreach (OfficeFormat format in new[] { OfficeFormat.Xls, OfficeFormat.Xlsb })
        {
            using var ms = new MemoryStream();
            LossReport loss = SaveReporting(wb, ms, format);
            Assert.Single(loss.Items, i => i.Code.EndsWith("validation-dropped", StringComparison.Ordinal) || i.Code == "loss.data-validation");
            using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
            Assert.Empty(again.Sheets[0].Validations);
        }
    }

    // Excel refuses some of these when typed, but opens and keeps a file that holds them.
    [Theory]
    [InlineData("_xlfn.UNIQUE($A$2:$A$4)")]
    [InlineData("_xlfn._xlws.SORT($A$2:$A$4)")]
    [InlineData("_xlfn._xlws.FILTER($A$2:$A$4,$A$2:$A$4>2)")]
    [InlineData("_xlfn.IFNA($A$2,0)")]
    [InlineData("MAX($A$2:$A$4)")]
    [InlineData("SUM($A$2:$A$4)")]
    [InlineData("$A$2+1")]
    public void AListSourceThatIsAFormulaIsWritten(string source)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0].Validations.Add(CellRange.Parse("F1"), DataValidationSpec.ListFromRange(source));
        foreach (OfficeFormat format in new[] { OfficeFormat.Xls, OfficeFormat.Xlsb })
        {
            using var ms = new MemoryStream();
            LossReport loss = SaveReporting(wb, ms, format);
            Assert.DoesNotContain(loss.Items, i => i.Code.EndsWith("validation-dropped", StringComparison.Ordinal) || i.Code is "loss.data-validation" or "loss.formulas");
            using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
            Assert.Single(again.Sheets[0].Validations);
        }
    }

    // Saving reports what was lost to the sink for .xlsb and on the workbook for .xls.
    private static LossReport SaveReporting(Workbook wb, Stream target, OfficeFormat format)
    {
        if (format == OfficeFormat.Xls)
        {
            wb.SaveAs(target, format);
            return wb.ExportLoss!;
        }

        var loss = new LossReport();
        wb.SaveAs(target, format, loss);
        return loss;
    }

    private static void AssertOneRuleOfEachKind(Workbook wb, OfficeFormat format, string validation, string conditional)
    {
        using var ms = new MemoryStream();
        LossReport loss = SaveReporting(wb, ms, format);
        Assert.Single(loss.Items, i => i.Code == validation);
        Assert.Single(loss.Items, i => i.Code == conditional);
        if (format == OfficeFormat.Xls)
        {
            // DVal counts the Dv records that follow it ([MS-XLS] §2.4.96).
            Assert.Equal(1, I32(Biff(ms.ToArray()).Single(r => r.Id == 0x01B2).Data, 14));
        }

        using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
        Assert.Equal("F2", again.Sheets["Data"].Validations.Single().Ranges[0].TopLeft.ToString());
        Assert.Equal("B2>0", again.Sheets["Data"].ConditionalFormats.Single().Rules.Single().Formulas[0]);
    }

    [Fact]
    public void WorksheetOnlyFunctionsAndVariablesCarryTheirPrefixes()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["D2"].Formula = "PY(0,1)";
        ws["D3"].Formula = "LET(x,A2,sum,x+1,x*sum)+x";
        ws["D4"].Formula = "LAMBDA(a,a*2)(A2)";
        wb.Names.Add("Twice", "LET(f,LAMBDA(n,n*2),f(3))");

        Assert.Contains("_xlfn._xlws.PY", XlsNames(Biff(Save(wb, OfficeFormat.Xls))));
        byte[] saved = Save(wb, OfficeFormat.Xlsb);
        // BrtName (39): flags, key, sheet, then the name.
        List<string> names = Binary(saved, "xl/workbook.bin").Where(r => r.Id == 39)
            .Select(r => Encoding.Unicode.GetString(r.Data, 13, 2 * I32(r.Data, 9))).ToList();
        foreach (string expected in new[] { "_xlfn.LET", "_xlfn.LAMBDA", "_xlpm.x", "_xlpm.sum", "_xlpm.a", "_xlpm.f", "_xlpm.n" })
        {
            Assert.Contains(expected, names);
        }

        // The x after the LET is not its variable, and is the only thing left that the workbook does not define.
        Assert.Contains("x", names);
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal("_xlfn.LET(_xlpm.x,A2,_xlpm.sum,_xlpm.x+1,_xlpm.x*_xlpm.sum)+x", again.Sheets[0]["D3"].Formula);
    }

    // Typed, and as a workbook read back from XLSX holds it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFunctionPassedByNameIsKeptInXlsbAndIsAValueInXls(bool reopened)
    {
        using Workbook source = Numbers();
        source.Sheets[0]["D2"].Formula = "BYROW(A2:B4,SUM)";
        source.Sheets[0]["D5"].Formula = "GROUPBY(A2:A4,B2:B4,HSTACK(SUM,MAX))";
        using Workbook wb = reopened ? Workbook.Open(new MemoryStream(Save(source, OfficeFormat.Xlsx))) : source;
        Assert.Equal(reopened, wb.Sheets[0]["D2"].Formula!.Contains("_xleta.SUM", StringComparison.Ordinal));

        wb.Recalculate();
        string expected = wb.Sheets[0]["D3"].Text;

        // Excel reads such a formula from an .xls file as #VALUE!, so the values are kept instead and reported.
        using var xls = new MemoryStream();
        wb.SaveAs(xls, OfficeFormat.Xls);
        Assert.Equal(2, Assert.Single(wb.ExportLoss!.Items, i => i.Feature == "formulas").Count);
        Assert.DoesNotContain(XlsNames(Biff(xls.ToArray())), n => n.StartsWith("_xleta.", StringComparison.Ordinal));
        using (Workbook values = Workbook.Open(new MemoryStream(xls.ToArray())))
        {
            Assert.Null(values.Sheets[0]["D2"].FormulaDetail);
            Assert.Equal(expected, values.Sheets[0]["D3"].Text);
        }

        var loss = new LossReport();
        using var xlsb = new MemoryStream();
        wb.SaveAs(xlsb, OfficeFormat.Xlsb, loss);
        Assert.DoesNotContain(loss.Items, i => i.Code == "loss.xlsb-formula-approximated");
        using Workbook again = Workbook.Open(new MemoryStream(xlsb.ToArray()));
        Assert.Contains("BYROW(A2:B4,_xleta.SUM)", again.Sheets[0]["D2"].Formula, StringComparison.Ordinal);
        Assert.DoesNotContain(again.Names, n => n.Name.StartsWith("_xl", StringComparison.Ordinal) && !n.IsHidden);
    }

    // BrtName as Excel writes it for a function passed by name: hidden, future and procedure, the formula #NAME?, and five empty strings
    // (comment and the four of a procedure). A newer function is a function besides.
    [Theory]
    [InlineData("_xleta.SUM", "0900020000ffffffff0a000000")]
    [InlineData("_xlfn.BYROW", "0b00020000ffffffff0b000000")]
    public void NewerNamesInXlsbHaveTheFlagsExcelGivesThem(string name, string head)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = "BYROW(A2:B4,SUM)";
        byte[] record = Binary(Save(wb, OfficeFormat.Xlsb), "xl/workbook.bin")
            .Single(r => r.Id == 39 && Encoding.Unicode.GetString(r.Data, 13, 2 * I32(r.Data, 9)) == name).Data;
        Assert.Equal(head + Hex(Encoding.Unicode.GetBytes(name)) + "020000001c1d00000000" + new string('f', 40), Hex(record));
    }

    // The tokens Excel writes. The function passed by name is in the value class (43), a newer function that returns several values is on
    // arrays where it is an argument (62), and ANCHORARRAY returns a reference (22).
    [Theory]
    [InlineData("SUM(MAP(A2:A4,ABS))", "2301000000" + "25010000000300000000c000c0" + "4302000000" + "6203ff0019100000")]
    [InlineData("SUM(A2#)", "2301000000240100000000c02202ff0019100000")]
    [InlineData("ROWS(A2#)", "2301000000240100000000c02202ff00414c00")]
    public void CallsInAnArgumentAreOfTheClassExcelWrites(string formula, string rgce)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = formula;
        Assert.Equal(rgce, XlsbFormula(Save(wb, OfficeFormat.Xlsb), 1).Rgce);
        if (!formula.Contains("ABS", StringComparison.Ordinal))
        {
            // .xls has a shorter reference.
            Assert.Equal(rgce.Replace("240100000000c0", "24010000c0", StringComparison.Ordinal), XlsFormula(Save(wb, OfficeFormat.Xls), 1).Rgce);
        }
    }

    // GROUPBY takes its values as an array, as Excel writes it.
    [Fact]
    public void TheValuesOfGroupByAreAnArrayInXlsb()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].FormulaDetail = new CellFormula("GROUPBY(A2:A4,B2:B4,SUM)", CellFormulaKind.Array, "D2:E5");
        byte[] array = Binary(Save(wb, OfficeFormat.Xlsb), "xl/worksheets/sheet1.bin").Single(r => r.Id == 426).Data;
        // BrtArrFmla: the range, a flag, the token count, the tokens: the name, A2:A4 as a reference, B2:B4 as an array.
        Assert.Contains("25010000000300000000c000c065010000000300000001c001c0", Hex(array), StringComparison.Ordinal);
    }

    // [MS-XLS] §2.1.7.20.5: Formula, then Array, then String. Excel does not open the file otherwise.
    [Fact]
    public void ATextResultOfAnArrayFollowsTheArrayRecordInXls()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].FormulaDetail = new CellFormula("\"a\"&A2:A4", CellFormulaKind.Array, "D2:D4");
        wb.Recalculate();
        byte[] saved = Save(wb, OfficeFormat.Xls);
        Assert.Equal(
            [0x0006, 0x0221, 0x0207, 0x0006, 0x0207, 0x0006, 0x0207],
            Biff(saved).Where(r => r.Id is 0x0006 or 0x0221 or 0x0207).Select(r => r.Id));
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal("a2 a3 a4", again.Sheets[0]["D2"].Text + " " + again.Sheets[0]["D3"].Text + " " + again.Sheets[0]["D4"].Text);
    }

    // [MS-XLS] §2.5.133 FormulaValue: an empty string has a tag of its own and no String record.
    [Fact]
    public void AnEmptyTextResultHasNoStringRecordInXls()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = "\"\"";
        wb.Recalculate();
        byte[] saved = Save(wb, OfficeFormat.Xls);
        List<(int Id, byte[] Data)> records = Biff(saved);
        Assert.DoesNotContain(records, r => r.Id == 0x0207);
        Assert.Equal("030000000000ffff", Hex(records.Single(r => r.Id == 0x0006).Data[6..14]));
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal(string.Empty, again.Sheets[0]["D2"].Text);
        Assert.Equal("\"\"", again.Sheets[0]["D2"].Formula);
    }

    // Excel does not open an .xlsb file with a call of PY in it.
    [Theory]
    [InlineData(CellFormulaKind.Normal)]
    [InlineData(CellFormulaKind.Array)]
    public void APythonFormulaIsAValueInXlsb(CellFormulaKind kind)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].FormulaDetail = new CellFormula("PY(0,1)", kind, kind == CellFormulaKind.Array ? "D2:D3" : null);
        var loss = new LossReport();
        using var ms = new MemoryStream();
        wb.SaveAs(ms, OfficeFormat.Xlsb, loss);
        Assert.Single(loss.Items, i => i.Code == "loss.xlsb-formula-python");
        Assert.DoesNotContain(Binary(ms.ToArray(), "xl/workbook.bin"), r => r.Id == 39);
        using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
        Assert.Null(again.Sheets[0]["D2"].FormulaDetail);
    }

    [Theory]
    [InlineData("A2#", "_xlfn.ANCHORARRAY")]
    [InlineData("SUM(Data!A2#)", "_xlfn.ANCHORARRAY")]
    [InlineData("@A2:A4", "_xlfn.SINGLE")]
    public void SpillAndIntersectionOperatorsAreWrittenToXlsAsFunctions(string formula, string name)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].Formula = formula;
        using var ms = new MemoryStream();
        wb.SaveAs(ms, OfficeFormat.Xls);
        Assert.DoesNotContain(wb.ExportLoss!.Items, i => i.Feature == "formulas");
        Assert.Contains(name, XlsNames(Biff(ms.ToArray())));
        XlsFormula(ms.ToArray(), 1);
    }

    [Fact]
    public void AFormulaXlsCannotHoldKeepsItsValueAndIsReported()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["D2"].Formula = "LET(x,1,\"kept\")";
        ws["D3"].Formula = "LET(x,7,x)";
        ws["D4"].Formula = "\"plain\"";
        // Past the last column and the last row of BIFF8.
        ws["D5"].Formula = "IW1+1";
        ws["D6"].Formula = "A70000+1";
        wb.Recalculate();

        using var ms = new MemoryStream();
        wb.SaveAs(ms, OfficeFormat.Xls);
        Assert.Equal(4, Assert.Single(wb.ExportLoss!.Items, i => i.Feature == "formulas").Count);
        using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
        Assert.Equal("1", again.Sheets[0]["D5"].Text);
        Assert.Equal("1", again.Sheets[0]["D6"].Text);
        Assert.Equal("kept", again.Sheets[0]["D2"].Text);
        Assert.Equal("7", again.Sheets[0]["D3"].Text);
        Assert.Equal("plain", again.Sheets[0]["D4"].Text);
    }

    [Fact]
    public void AFormulaUsingANameXlsCannotHoldKeepsItsValue()
    {
        using Workbook wb = Numbers();
        wb.Names.Add("Twice", "LAMBDA(x,x*2)");
        wb.Names.Add("Again", "Twice(Data!$A$2)");
        wb.Sheets[0]["D2"].Formula = "Twice(4)";
        wb.Sheets[0]["D3"].Formula = "Again+1";
        wb.Recalculate();

        using var ms = new MemoryStream();
        wb.SaveAs(ms, OfficeFormat.Xls);
        Assert.Equal(2, Assert.Single(wb.ExportLoss!.Items, i => i.Feature == "formulas").Count);
        using Workbook again = Workbook.Open(new MemoryStream(ms.ToArray()));
        Assert.Equal("8", again.Sheets[0]["D2"].Text);
        Assert.Equal("5", again.Sheets[0]["D3"].Text);
        Assert.Null(again.Sheets[0]["D2"].FormulaDetail);
    }

    [Fact]
    public void TextResultsOfAnArrayStayTextInXlsb()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["D2"].FormulaDetail = new CellFormula("\"a\"&A2:A4", CellFormulaKind.Array, "D2:D4");
        wb.Recalculate();
        byte[] saved = Save(wb, OfficeFormat.Xlsb);
        using Workbook again = Workbook.Open(new MemoryStream(saved));
        Assert.Equal("a2 a3 a4", again.Sheets[0]["D2"].Text + " " + again.Sheets[0]["D3"].Text + " " + again.Sheets[0]["D4"].Text);
        // BrtFmlaString (8) for every cell of the range.
        Assert.Equal(3, Binary(saved, "xl/worksheets/sheet1.bin").Count(r => r.Id == 8 && I32(r.Data, 0) == 3));
    }

    [Fact]
    public void ADefinedNameWithAnArrayConstantKeepsItInXls()
    {
        using Workbook wb = Numbers();
        wb.Names.Add("Steps", "{1,2,3}");
        wb.Sheets[0]["D2"].Formula = "SUM(Steps)";
        using Workbook again = Workbook.Open(new MemoryStream(Save(wb, OfficeFormat.Xls)));
        Assert.Equal("{1,2,3}", again.Names.Single(n => n.Name == "Steps").Formula);
    }
}

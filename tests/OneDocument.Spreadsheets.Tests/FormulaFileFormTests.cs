using System.Text;
using System.Text.Json;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Spreadsheets.Streaming;
using RecursiveAI.OneDocument.Spreadsheets.Templating;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>
/// Formulas Excel cannot open: trim references written as typed, and formulas inside another cell's array formula or data table.
/// </summary>
public class FormulaFileFormTests
{
    static FormulaFileFormTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private const string Leading = "SUM(_xlfn._TRO_LEADING(A2:A4))";
    private const string Trailing = "SUM(_xlfn._TRO_TRAILING(A2:A4))";
    private const string All = "SUM(_xlfn._TRO_ALL(A2:A4))";

    private static Workbook Numbers()
    {
        Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws.Rename("Data");
        ws["A2"].SetNumber(2);
        ws["A3"].SetNumber(3);
        ws["A4"].SetNumber(4);
        return wb;
    }

    private static string AllXml(byte[] file)
    {
        using OpcPackage p = OpcPackage.Open(new MemoryStream(file));
        return string.Concat(p.Parts.Where(static x => x.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            .Select(static x => Encoding.UTF8.GetString(x.GetBytes().Span)));
    }

    private static void NothingTyped(byte[] file)
    {
        string xml = AllXml(file);
        Assert.DoesNotContain(".:", xml, StringComparison.Ordinal);
        Assert.DoesNotContain(":.", xml, StringComparison.Ordinal);
    }

    // The four ways a workbook becomes an XLSX file.
    private static byte[] Write(Workbook wb, string how)
    {
        using var ms = new MemoryStream();
        string path = Path.Combine(Path.GetTempPath(), "onedocument-form-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            switch (how)
            {
                case "stream":
                    wb.SaveAs(ms, OfficeFormat.Xlsx);
                    return ms.ToArray();
                case "commit":
                    wb.CommitChanges();
                    wb.Package.WriteTo(ms);
                    return ms.ToArray();
                case "saveAs":
                    wb.SaveAs(path);
                    return File.ReadAllBytes(path);
                default:
                    wb.SaveAs(path);
                    using (Workbook again = Workbook.Open(path))
                    {
                        again.Sheets[0]["Z1"].SetNumber(1);
                        again.Save();
                    }

                    return File.ReadAllBytes(path);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("stream")]
    [InlineData("commit")]
    [InlineData("saveAs")]
    [InlineData("save")]
    public void TrimReferencesAreWrittenAsFunctionsWhereverAFormulaSits(string how)
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["C1"].Formula = "SUM(A2.:A4)";
        ws["C2"].Formula = "SUM(A2:.A4)";
        ws["C3"].Formula = "SUM(A2.:.A4)";
        ws["C4"].Formula = "SUM(A:.A)+SUM(Data!A1:.B9)";
        ws["D1"].FormulaDetail = new CellFormula("SUM(A2:.A4)", CellFormulaKind.Shared, "D1:D2", 0);
        ws["D2"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        ws["E1"].FormulaDetail = new CellFormula("A2.:.A4*2", CellFormulaKind.Array, "E1:E3");
        wb.Names.Add("Used", "Data!$A$1:.$A$9");
        ws.ConditionalFormats.Add(CellRange.Parse("A2:A4"), ConditionalRuleSpec.Expression("SUM($A$2.:$A$4)>0", 0));
        ws.Validations.Add(CellRange.Parse("F1"), DataValidationSpec.ListFromRange("$A$2:.$A$4"));

        byte[] saved = Write(wb, how);
        NothingTyped(saved);
        using Workbook again = TestBook.Open(saved);
        Worksheet copy = again.Sheets[0];
        Assert.Equal(Leading, copy["C1"].Formula);
        Assert.Equal(Trailing, copy["C2"].Formula);
        Assert.Equal(All, copy["C3"].Formula);
        Assert.Equal("SUM(_xlfn._TRO_TRAILING(A:A))+SUM(_xlfn._TRO_TRAILING(Data!A1:B9))", copy["C4"].Formula);
        Assert.Equal(Trailing, copy["D1"].Formula);
        Assert.Equal("_xlfn._TRO_ALL(A2:A4)*2", copy["E1"].Formula);
        Assert.Equal("_xlfn._TRO_TRAILING(Data!$A$1:$A$9)", again.Names.Find("Used")!.Formula);
        string xml = AllXml(saved);
        Assert.Contains("<formula>SUM(_xlfn._TRO_LEADING($A$2:$A$4))&gt;0</formula>", xml, StringComparison.Ordinal);
        Assert.Contains("_xlfn._TRO_TRAILING($A$2:$A$4)</formula1>", xml, StringComparison.Ordinal);

        // The workbook in memory still reads as typed.
        Assert.Equal("SUM(A2.:A4)", ws["C1"].Formula);
    }

    [Fact]
    public void TheOtherFormatsAreWrittenAsBeforeAfterAnExcelSave()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C1"].Formula = "SUM(A2.:A4)";
        wb.Sheets[0]["C1"].FormulaDetail = wb.Sheets[0]["C1"].FormulaDetail;
        wb.Names.Add("Used", "Data!$A$1:.$A$9");
        _ = Write(wb, "stream");
        foreach (OfficeFormat format in new[] { OfficeFormat.Xlsb, OfficeFormat.Xls, OfficeFormat.Ods })
        {
            using var ms = new MemoryStream();
            wb.SaveAs(ms, format);
            ms.Position = 0;
            using Workbook again = Workbook.Open(ms);
            Assert.Null(again.Sheets[0]["C1"].Formula);
        }

        NothingTyped(Write(wb, "stream"));
    }

    [Fact]
    public void ASheetCopyAndAnExpandedTemplateRowWriteTheFunctionForm()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C1"].Formula = "SUM(A2.:A4)";
        using Workbook destination = Workbook.Create();
        wb.Sheets[0].CopyTo(destination);
        byte[] copied = Write(destination, "stream");
        NothingTyped(copied);
        Assert.Contains(Leading, AllXml(copied), StringComparison.Ordinal);

        using Workbook template = Numbers();
        Worksheet ws = template.Sheets[0];
        ws["A6"].SetString("{% for it in items %}{{ it }}");
        ws["B6"].Formula = "SUM(A2:.A4)";
        ws["C6"].SetString("{% endfor %}");
        using JsonDocument json = JsonDocument.Parse("{\"items\":[1,2]}");
        XlsxTemplateBinder.Render(template, json);
        byte[] rendered = Write(template, "stream");
        NothingTyped(rendered);
        Assert.Contains("_xlfn._TRO_TRAILING(", AllXml(rendered), StringComparison.Ordinal);
    }

    [Fact]
    public void TheStreamingWriterWritesTheFunctionForm()
    {
        using var ms = new MemoryStream();
        using (XlsxStreamWriter w = XlsxStreamWriter.Create(ms))
        {
            SheetStreamWriter s = w.AddSheet("S");
            s.WriteFormulaNumber("=SUM(A2.:.A4)", 9);
            s.WriteFormulaString("\"a.:b\"", "a.:b");
        }

        using Workbook again = TestBook.Open(ms.ToArray());
        Assert.Equal(All, again.Sheets[0]["A1"].Formula);
        Assert.Equal("\"a.:b\"", again.Sheets[0]["B1"].Formula);
    }

    private static byte[] ExcelForm()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["C1"].Formula = Leading;
        ws["C2"].Formula = All;
        ws["C3"].Formula = "SUM(Used)";
        ws["C4"].Formula = "C1+1";
        wb.Names.Add("Used", "_xlfn._TRO_ALL(Data!$A$2:$A$4)");
        foreach ((string cell, double value) in new[] { ("C1", 9.0), ("C2", 9.0), ("C3", 9.0), ("C4", 10.0) })
        {
            ws[cell].Value = CellValue.FromNumber(value);
        }

        return Write(wb, "stream");
    }

    [Fact]
    public void ExcelsFormKeepsItsStoredValuesThroughRecalculationAndSaving()
    {
        byte[] file = ExcelForm();
        var context = new OpenContext();
        using (Workbook untouched = TestBook.Open(file))
        {
            Assert.Equal(TestBook.PartHashes(file), TestBook.PartHashes(Write(untouched, "stream")));
        }

        using Workbook wb = TestBook.Open(file, context);
        wb.Recalculate();
        Worksheet ws = wb.Sheets[0];
        Assert.Equal(9, ws["C1"].Number);
        Assert.Equal(9, ws["C2"].Number);
        Assert.Equal(9, ws["C3"].Number);
        Assert.Equal(10, ws["C4"].Number);
        Assert.Contains(TestBook.Defects(context), static d => d.Code == "calc.formula-unparsable" && d.Message.StartsWith("Trim references", StringComparison.Ordinal));
        using Workbook again = TestBook.Open(Write(wb, "stream"));
        Assert.Equal(Leading, again.Sheets[0]["C1"].Formula);
    }

    // An array formula over B7:B9 and a data table over E11:E12.
    private static Workbook Blocks()
    {
        Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["B7"].FormulaDetail = new CellFormula("A2:A4*10", CellFormulaKind.Array, "B7:B9");
        ws["E11"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.DataTable, "E11:E12", -1, "dt2D=\"0\" dtr=\"0\" r1=\"A2\"");
        return wb;
    }

    private static void Put(Worksheet ws, string cell, string kind)
    {
        if (kind == "dynamic")
        {
            ws[cell].SetDynamicArrayFormula("1+1");
        }
        else if (kind == "record")
        {
            ws[cell].FormulaDetail = ws["B7"].FormulaDetail;
        }
        else
        {
            ws[cell].Formula = "1+1";
        }
    }

    [Theory]
    [InlineData("B8", "plain", "array formula", "B7:B9")]
    [InlineData("B9", "dynamic", "array formula", "B7:B9")]
    [InlineData("B8", "record", "array formula", "B7:B9")]
    [InlineData("E12", "plain", "data table", "E11:E12")]
    [InlineData("E12", "dynamic", "data table", "E11:E12")]
    public void AFormulaInsideAnArrayOrDataTableIsRefusedAndNothingIsWritten(string cell, string kind, string block, string range)
    {
        using Workbook wb = Blocks();
        Worksheet ws = wb.Sheets[0];
        Put(ws, cell, kind);
        using var ms = new MemoryStream();
        OfficeUnsupportedException e = Assert.Throws<OfficeUnsupportedException>(() => wb.SaveAs(ms, OfficeFormat.Xlsx));
        Assert.Contains("formula in " + cell + ", inside the " + block, e.Feature, StringComparison.Ordinal);
        Assert.Contains("(" + range + ")", e.Feature, StringComparison.Ordinal);
        Assert.Equal(0, ms.Length);
        Assert.Throws<OfficeUnsupportedException>(wb.CommitChanges);
        string path = Path.Combine(Path.GetTempPath(), "onedocument-block-" + Guid.NewGuid().ToString("N") + ".xlsx");
        Assert.Throws<OfficeUnsupportedException>(() => wb.SaveAs(path));
        Assert.False(File.Exists(path));
        using Workbook destination = Workbook.Create();
        ws.CopyTo(destination);
        Assert.Throws<OfficeUnsupportedException>(() => TestBook.Save(destination));

        ws[cell].Clear();
        _ = Write(wb, "stream");
    }

    [Fact]
    public void ARefusedSaveLeavesTheFileOnDisk()
    {
        string path = Path.Combine(Path.GetTempPath(), "onedocument-kept-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            using (Workbook wb = Blocks())
            {
                wb.SaveAs(path);
            }

            byte[] before = File.ReadAllBytes(path);
            using (Workbook wb = Workbook.Open(path))
            {
                wb.Sheets[0]["B8"].Formula = "1";
                Assert.Throws<OfficeUnsupportedException>(() => wb.Save());
            }

            Assert.Equal(before, File.ReadAllBytes(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    // The binary writers already leave out what would damage the file: XLS both cases, XLSB the data table (stored as values).
    [Theory]
    [InlineData(OfficeFormat.Xls, "B8", false)]
    [InlineData(OfficeFormat.Xls, "E12", false)]
    [InlineData(OfficeFormat.Xlsb, "E12", false)]
    [InlineData(OfficeFormat.Xlsb, "B8", true)]
    [InlineData(OfficeFormat.Ods, "B8", false)]
    public void OnlyAFileThatCouldNotBeOpenedIsRefused(OfficeFormat format, string cell, bool refused)
    {
        using Workbook wb = Blocks();
        wb.Sheets[0][cell].Formula = "1";
        using var ms = new MemoryStream();
        Exception? e = Record.Exception(() => wb.SaveAs(ms, format));
        Assert.Equal(refused, e is OfficeUnsupportedException);
        Assert.Equal(refused, ms.Length == 0);
    }

    [Fact]
    public void AFileThatAlreadyHoldsSuchAFormulaOpensAndSavesUnchanged()
    {
        byte[] file = TestBook.Bytes(sheet1: "<worksheet xmlns=\"" + TestBook.Main + "\"><sheetData>"
            + "<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:A2\">1</f></c><c r=\"B1\"><f>SUM(A1.:A2)</f></c></row><row r=\"2\"><c r=\"A2\"><f>2</f></c></row></sheetData></worksheet>");
        using Workbook wb = TestBook.Open(file);
        wb.Recalculate();
        using Workbook untouched = TestBook.Open(file);
        Assert.Equal(TestBook.PartHashes(file), TestBook.PartHashes(Write(untouched, "stream")));
    }

    [Fact]
    public void AnArraySetOverFormulasReplacesThemAndKeepsValues()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["B1"].Formula = "1";
        ws["B2"].Formula = "2";
        ws["B3"].SetDynamicArrayFormula("SEQUENCE(2)");
        ws["C2"].SetNumber(5);
        ws["B1"].FormulaDetail = new CellFormula("A2:A4*2", CellFormulaKind.Array, "B1:C3");
        using Workbook again = TestBook.Open(Write(wb, "stream"));
        Worksheet copy = again.Sheets[0];
        Assert.Equal("A2:A4*2", copy["B1"].Formula);
        Assert.Null(copy["B2"].Formula);
        Assert.Null(copy["B3"].Formula);
        Assert.Equal(5, copy["C2"].Number);
        Assert.False(Calc.CalcGraph.IsDynamicArray(copy.Store, 3, 2));

        // A formula put inside afterwards is replaced when the array is entered again.
        ws["B2"].Formula = "3";
        ws["B1"].FormulaDetail = ws["B1"].FormulaDetail;
        Assert.Null(ws["B2"].Formula);
        _ = Write(wb, "stream");
    }

    [Fact]
    public void ACopiedArrayRecordGetsItsOwnCellAsRange()
    {
        using Workbook wb = Blocks();
        Worksheet ws = wb.Sheets[0];
        ws["J9"].FormulaDetail = ws["B7"].FormulaDetail;
        ws["K9"].FormulaDetail = ws["E11"].FormulaDetail;
        using Workbook again = TestBook.Open(Write(wb, "stream"));
        Assert.Equal("J9", again.Sheets[0]["J9"].FormulaDetail!.Reference);
        Assert.Equal("B7:B9", again.Sheets[0]["B7"].FormulaDetail!.Reference);
        Assert.Equal("E11:E12", again.Sheets[0]["K9"].FormulaDetail!.Reference);
    }

    [Fact]
    public void ATemplateThatRepeatsAnArrayIntoItselfIsRefused()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["A6"].SetString("{% for it in items %}{{ it }}");
        ws["B6"].FormulaDetail = new CellFormula("A2:A3*2", CellFormulaKind.Array, "B6:B7");
        ws["C6"].SetString("{% endfor %}");
        using JsonDocument json = JsonDocument.Parse("{\"items\":[1,2]}");
        XlsxTemplateBinder.Render(wb, json);
        using var ms = new MemoryStream();
        Assert.Throws<OfficeUnsupportedException>(() => wb.SaveAs(ms, OfficeFormat.Xlsx));
    }
}

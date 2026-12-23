using System.Text;
using System.Text.Json;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Spreadsheets.Streaming;
using RecursiveAI.OneDocument.Spreadsheets.Templating;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>Formulas typed as in Excel are written in the form Excel stores: function, parameter and operator prefixes.</summary>
public class FormulaFunctionPrefixTests
{
    static FormulaFunctionPrefixTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private const string Typed = "IFNA(A2,0)";
    private const string Stored = "_xlfn.IFNA(A2,0)";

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

    private static byte[] Write(Workbook wb, OfficeFormat format = OfficeFormat.Xlsx)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms, format);
        return ms.ToArray();
    }

    [Theory]
    [InlineData("=XLOOKUP(2,A2:A4,A2:A4)", "_xlfn.XLOOKUP(2,A2:A4,A2:A4)")]
    [InlineData("xlookup(2,A2:A4,A2:A4)", "_xlfn.XLOOKUP(2,A2:A4,A2:A4)")]
    [InlineData("FILTER(A2:A4,A2:A4>2)", "_xlfn._xlws.FILTER(A2:A4,A2:A4>2)")]
    [InlineData("SORT(UNIQUE(A2:A4))", "_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A4))")]
    [InlineData("SUM( STDEV.S(A2:A4) , 1 )", "SUM( _xlfn.STDEV.S(A2:A4) , 1 )")]
    [InlineData("_xlfn.IFNA(A2,IFS(A2>1,2))", "_xlfn.IFNA(A2,_xlfn.IFS(A2>1,2))")]
    [InlineData("LET(x,A2,y,x+1,x*y)", "_xlfn.LET(_xlpm.x,A2,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)")]
    [InlineData("MAP(A2:A4,LAMBDA(v,v*2))", "_xlfn.MAP(A2:A4,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))")]
    [InlineData("LAMBDA(f,f(1))(LAMBDA(v,v))", "_xlfn.LAMBDA(_xlpm.f,_xlpm.f(1))(_xlfn.LAMBDA(_xlpm.v,_xlpm.v))")]
    [InlineData("BYROW(A2:A4,SUM)", "_xlfn.BYROW(A2:A4,_xleta.SUM)")]
    [InlineData("_xlfn.GROUPBY(A2:A4,A2:A4,HSTACK(sum, MAX))", "_xlfn.GROUPBY(A2:A4,A2:A4,_xlfn.HSTACK(_xleta.SUM, _xleta.MAX))")]
    [InlineData("SUM(C1#)", "SUM(_xlfn.ANCHORARRAY(C1))")]
    [InlineData("@A2:A4", "_xlfn.SINGLE(A2:A4)")]
    [InlineData("IFNA(SUM(A2.:A4),0)", "_xlfn.IFNA(SUM(_xlfn._TRO_LEADING(A2:A4)),0)")]
    [InlineData("IFERROR(A2,0)", "IFERROR(A2,0)")]
    [InlineData("NETWORKDAYS.INTL(A2,A3)+WORKDAY.INTL(A2,1)", "NETWORKDAYS.INTL(A2,A3)+WORKDAY.INTL(A2,1)")]
    [InlineData("MyOwnFunction(A2)+sum(A3)", "MyOwnFunction(A2)+sum(A3)")]
    [InlineData("\"XLOOKUP(\"&A2&\"@#\"", "\"XLOOKUP(\"&A2&\"@#\"")]
    [InlineData("_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A4))", "_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A4))")]
    [InlineData("_xlfn.LET(_xlpm.x,1,_xlpm.x)", "_xlfn.LET(_xlpm.x,1,_xlpm.x)")]
    [InlineData("_xlfn.BYROW(A2:A4,_xleta.SUM)", "_xlfn.BYROW(A2:A4,_xleta.SUM)")]
    [InlineData("IFNA(", "IFNA(")]
    public void ACellFormulaIsWrittenAsExcelStoresItAndReadsAsTyped(string typed, string stored)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C2"].Formula = typed;
        string kept = wb.Sheets[0]["C2"].Formula!;
        byte[] first = Write(wb);
        Assert.Equal(kept, wb.Sheets[0]["C2"].Formula);
        byte[] second = Write(wb);
        Assert.Equal(TestBook.PartHashes(first), TestBook.PartHashes(second));
        using Workbook again = TestBook.Open(first);
        Assert.Equal(stored, again.Sheets[0]["C2"].Formula);
    }

    [Theory]
    [InlineData("stream")]
    [InlineData("commit")]
    [InlineData("saveAs")]
    [InlineData("flat")]
    public void EveryPlaceThatHoldsAFormulaGetsTheStoredForm(string how)
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["C1"].Formula = Typed;
        ws["D1"].FormulaDetail = new CellFormula(Typed, CellFormulaKind.Shared, "D1:D2", 0);
        ws["D2"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        ws["E1"].FormulaDetail = new CellFormula("IFNA(A2:A4,0)", CellFormulaKind.Array, "E1:E3");
        wb.Names.Add("Used", "XLOOKUP(2,Data!$A$2:$A$4,Data!$A$2:$A$4)");
        ws.ConditionalFormats.Add(CellRange.Parse("A2:A4"), ConditionalRuleSpec.Expression("IFNA($A$2,0)>0", 0));
        ws.Validations.Add(CellRange.Parse("F1"), DataValidationSpec.ListFromRange("SORT($A$2:$A$4)"));

        byte[] saved;
        if (how == "flat")
        {
            using Workbook flat = Workbook.Open(new MemoryStream(Write(wb, OfficeFormat.FlatOpcWorkbook)));
            saved = Write(flat, OfficeFormat.Xlsx);
        }
        else if (how == "commit")
        {
            wb.CommitChanges();
            using var ms = new MemoryStream();
            wb.Package.WriteTo(ms);
            saved = ms.ToArray();
        }
        else if (how == "saveAs")
        {
            string path = Path.Combine(Path.GetTempPath(), "onedocument-prefix-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                wb.SaveAs(path);
                using (Workbook opened = Workbook.Open(path))
                {
                    opened.Sheets[0]["Z1"].SetNumber(1);
                    opened.Save();
                }

                saved = File.ReadAllBytes(path);
            }
            finally
            {
                File.Delete(path);
            }
        }
        else
        {
            saved = Write(wb);
        }

        using Workbook again = TestBook.Open(saved);
        Worksheet copy = again.Sheets[0];
        Assert.Equal(Stored, copy["C1"].Formula);
        Assert.Equal(Stored, copy["D1"].Formula);
        Assert.Equal("_xlfn.IFNA(A2:A4,0)", copy["E1"].Formula);
        Assert.Equal("_xlfn.XLOOKUP(2,Data!$A$2:$A$4,Data!$A$2:$A$4)", again.Names.Find("Used")!.Formula);
        string xml = AllXml(saved);
        Assert.Contains("<formula>_xlfn.IFNA($A$2,0)&gt;0</formula>", xml, StringComparison.Ordinal);
        Assert.Contains("_xlfn._xlws.SORT($A$2:$A$4)</formula1>", xml, StringComparison.Ordinal);

        // The workbook in memory keeps the text it was given.
        Assert.Equal(Typed, ws["C1"].Formula);
        Assert.Equal("XLOOKUP(2,Data!$A$2:$A$4,Data!$A$2:$A$4)", wb.Names.Find("Used")!.Formula);
    }

    [Fact]
    public void TheStreamingWriterWritesTheStoredForm()
    {
        using var ms = new MemoryStream();
        using (XlsxStreamWriter w = XlsxStreamWriter.Create(ms))
        {
            SheetStreamWriter s = w.AddSheet("S");
            s.WriteFormulaNumber("=IFNA(A2,0)", 0);
            s.WriteFormulaString("_xlfn.CONCAT(\"a\")", "a");
        }

        using Workbook again = TestBook.Open(ms.ToArray());
        Assert.Equal(Stored, again.Sheets[0]["A1"].Formula);
        Assert.Equal("_xlfn.CONCAT(\"a\")", again.Sheets[0]["B1"].Formula);
    }

    [Fact]
    public void ASheetCopyAndAnExpandedTemplateRowWriteTheStoredForm()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C1"].Formula = Typed;
        using Workbook destination = Workbook.Create();
        wb.Sheets[0].CopyTo(destination);
        Assert.Contains(Stored, AllXml(Write(destination)), StringComparison.Ordinal);

        using Workbook template = Numbers();
        Worksheet ws = template.Sheets[0];
        ws["A6"].SetString("{% for it in items %}{{ it }}");
        ws["B6"].Formula = Typed;
        ws["C6"].SetString("{% endfor %}");
        using JsonDocument json = JsonDocument.Parse("{\"items\":[1,2]}");
        XlsxTemplateBinder.Render(template, json);
        using Workbook rendered = TestBook.Open(Write(template));
        Assert.StartsWith("_xlfn.IFNA(", rendered.Sheets[0]["B7"].Formula, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeFormat.Xls)]
    [InlineData(OfficeFormat.Xlsb)]
    [InlineData(OfficeFormat.Ods)]
    public void AConvertedWorkbookIsWrittenInTheStoredForm(OfficeFormat format)
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C1"].Formula = Typed;
        using Workbook other = Workbook.Open(new MemoryStream(Write(wb, format)));
        using Workbook again = TestBook.Open(Write(other));
        Assert.Equal(Stored, again.Sheets[0]["C1"].Formula);
    }

    [Fact]
    public void AnXml2003WorkbookIsWrittenInTheStoredForm()
    {
        const string Xml = "<?xml version=\"1.0\"?><Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">"
            + "<Worksheet ss:Name=\"S\"><Table><Row><Cell ss:Formula=\"=IFNA(RC[1],0)\"/></Row></Table></Worksheet></Workbook>";
        using Workbook wb = Workbook.Open(new MemoryStream(Encoding.UTF8.GetBytes(Xml)));
        using Workbook again = TestBook.Open(Write(wb));
        Assert.Equal("_xlfn.IFNA(B1,0)", again.Sheets[0]["A1"].Formula);
    }

    // A file's bare newer name may be a function of the user's own, so it is not renamed, even when the sheet is rewritten.
    [Fact]
    public void FormulasAFileAlreadyHoldsAreLeftAlone()
    {
        byte[] file = TestBook.Bytes(sheet1: "<worksheet xmlns=\"" + TestBook.Main + "\"><sheetData><row r=\"1\">"
            + "<c r=\"A1\"><f>CONCAT(B1)</f></c><c r=\"B1\"><f>_xlfn.XLOOKUP(1,C1,C1)</f></c></row></sheetData></worksheet>");
        using (Workbook untouched = TestBook.Open(file))
        {
            Assert.Equal(TestBook.PartHashes(file), TestBook.PartHashes(Write(untouched)));
        }

        using Workbook wb = TestBook.Open(file);
        wb.Sheets[0]["A2"].Formula = "CONCAT(B1)";
        using Workbook again = TestBook.Open(Write(wb));
        Assert.Equal("CONCAT(B1)", again.Sheets[0]["A1"].Formula);
        Assert.Equal("_xlfn.XLOOKUP(1,C1,C1)", again.Sheets[0]["B1"].Formula);
        Assert.Equal("_xlfn.CONCAT(B1)", again.Sheets[0]["A2"].Formula);
    }

    [Theory]
    [InlineData(OfficeFormat.Xlsx)]
    [InlineData(OfficeFormat.FlatOpcWorkbook)]
    public void AFormulaSetAfterASaveInPlaceIsTheOnlyOneRenamed(OfficeFormat format)
    {
        string path = Path.Combine(Path.GetTempPath(), "onedocument-inplace-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            using (Workbook source = TestBook.Open(TestBook.Bytes(sheet1: "<worksheet xmlns=\"" + TestBook.Main + "\"><sheetData><row r=\"1\"><c r=\"A1\"><f>CONCAT(B1)</f></c></row></sheetData></worksheet>")))
            {
                File.WriteAllBytes(path, Write(source, format));
            }

            using (Workbook wb = Workbook.Open(path))
            {
                wb.Sheets[0]["A2"].Formula = Typed;
                wb.Save();
                wb.Sheets[0]["A3"].Formula = Typed;
                wb.Save();
                Assert.Equal(Typed, wb.Sheets[0]["A2"].Formula);
            }

            using Workbook again = Workbook.Open(path);
            Assert.Equal("CONCAT(B1)", again.Sheets[0]["A1"].Formula);
            Assert.Equal(Stored, again.Sheets[0]["A2"].Formula);
            Assert.Equal(Stored, again.Sheets[0]["A3"].Formula);
        }
        finally
        {
            File.Delete(path);
        }
    }

    // Sheet cells are replaced in the bytes; the markup around them must stay, with any prefix, byte order mark or extension.
    [Theory]
    [InlineData("", false)]
    [InlineData("x:", false)]
    [InlineData("", true)]
    public void ARewrittenSheetKeepsItsOwnMarkup(string prefix, bool mark)
    {
        string ns = prefix.Length == 0 ? "xmlns" : "xmlns:x";
        string p = prefix;
        string sheet = $"<{p}worksheet {ns}=\"{TestBook.Main}\" xmlns:u=\"urn:u\"><{p}sheetData><{p}row r=\"1\"><{p}c r=\"A1\"><{p}f><![CDATA[CONCAT(B1)]]></{p}f></{p}c></{p}row></{p}sheetData>"
            + $"<u:kept a=\"IFNA(\"/></{p}worksheet>";
        byte[] part = Encoding.UTF8.GetBytes(sheet);
        byte[] file = TestBook.Bytes(sheet1Bytes: mark ? [0xEF, 0xBB, 0xBF, .. part] : part);
        using Workbook wb = TestBook.Open(file);
        wb.Sheets[0]["B2"].Formula = "IFNA(A1<>\"&\",0)";
        byte[] saved = Write(wb);
        using Workbook again = TestBook.Open(saved);
        Assert.Equal("CONCAT(B1)", again.Sheets[0]["A1"].Formula);
        Assert.Equal("_xlfn.IFNA(A1<>\"&\",0)", again.Sheets[0]["B2"].Formula);
        Assert.Contains("<u:kept a=\"IFNA(\"/>", AllXml(saved), StringComparison.Ordinal);
    }

    [Fact]
    public void AnExportBeforeTheExcelSaveChangesNothing()
    {
        using Workbook wb = Numbers();
        wb.Sheets[0]["C1"].Formula = Typed;
        _ = Write(wb, OfficeFormat.Ods);
        wb.CommitChanges();
        _ = Write(wb, OfficeFormat.Ods);
        using Workbook again = TestBook.Open(Write(wb));
        Assert.Equal(Stored, again.Sheets[0]["C1"].Formula);
    }

    [Fact]
    public void TheStoredFormCalculatesAsTheTypedOne()
    {
        using Workbook wb = Numbers();
        Worksheet ws = wb.Sheets[0];
        ws["C1"].Formula = "SUM(BYROW(A2:A4,SUM))";
        ws["C2"].Formula = "LET(x,A2,x*10)";
        ws["C3"].Formula = "XLOOKUP(3,A2:A4,A2:A4)";
        using Workbook again = TestBook.Open(Write(wb));
        again.Recalculate();
        Assert.Equal(9, again.Sheets[0]["C1"].Number);
        Assert.Equal(20, again.Sheets[0]["C2"].Number);
        Assert.Equal(3, again.Sheets[0]["C3"].Number);
    }
}

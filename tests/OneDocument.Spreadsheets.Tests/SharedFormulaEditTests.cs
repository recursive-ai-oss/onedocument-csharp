using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Inspection;
using RecursiveAI.OneDocument.Operations;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets.Templating;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>
/// Edits next to formulas that reach over several cells (shared formulas, arrays, data tables): every other cell keeps what it
/// computes, and the saved sheet and calculation chain stay consistent.
/// </summary>
public class SharedFormulaEditTests
{
    static SharedFormulaEditTests() => SpreadsheetFormats.Register(FormatRegistry.Default);

    private const string Rows =
        "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"C1\"><f>A1*10</f><v>10</v></c></row>"
        + "<row r=\"3\"><c r=\"A3\"><v>0.5</v></c><c r=\"D3\"><f t=\"shared\" ref=\"D3:D5\" si=\"0\">A3*2</f><v>1</v></c>"
        + "<c r=\"F3\"><f t=\"shared\" ref=\"F3:H3\" si=\"1\">A3+$A$1</f><v>1.5</v></c><c r=\"G3\"><f t=\"shared\" si=\"1\"/><v>1</v></c><c r=\"H3\"><f t=\"shared\" si=\"1\"/><v>1</v></c></row>"
        + "<row r=\"4\"><c r=\"A4\"><v>2</v></c><c r=\"D4\"><f t=\"shared\" si=\"0\"/><v>4</v></c></row>"
        + "<row r=\"5\"><c r=\"A5\"><v>3</v></c><c r=\"D5\"><f t=\"shared\" si=\"0\"/><v>6</v></c></row>";

    private const string Blocks =
        "<row r=\"7\"><c r=\"B7\"><f t=\"array\" ref=\"B7:B9\">A3:A5*10</f><v>5</v></c><c r=\"C7\" cm=\"1\"><f t=\"array\" ref=\"C7:C9\">A3:A5*100</f><v>50</v></c></row>"
        + "<row r=\"8\"><c r=\"B8\"><v>20</v></c><c r=\"C8\"><v>200</v></c></row>"
        + "<row r=\"9\"><c r=\"B9\"><v>30</v></c><c r=\"C9\"><v>300</v></c></row>"
        + "<row r=\"11\"><c r=\"E11\"><f t=\"dataTable\" ref=\"E11:E12\" dt2D=\"0\" dtr=\"0\" r1=\"A1\"/><v>1</v></c></row>"
        + "<row r=\"12\"><c r=\"E12\"><v>2</v></c></row>";

    private static readonly XNamespace S = TestBook.Main;

    // A shared cell whose master is never given: the one state saving an Excel file refuses.
    private static readonly CellFormula Orphan = new(string.Empty, CellFormulaKind.Shared, null, 7);

    private static string Stored(byte[] file, string address) => Part(file, "/xl/worksheets/sheet1.xml").Descendants(S + "c")
        .Single(c => (string?)c.Attribute("r") == address).Element(S + "f")!.ToString(SaveOptions.DisableFormatting)
        .Replace(" xmlns=\"" + TestBook.Main + "\"", string.Empty, StringComparison.Ordinal);

    private static byte[] Book(string rows = Rows + Blocks, params string[] chain)
    {
        string[] cells = chain.Length > 0 ? chain : ["C1", "D3", "D4", "D5", "F3", "G3", "H3"];
        byte[] file = TestBook.Bytes(sheet1: "<worksheet xmlns=\"" + TestBook.Main + "\"><sheetData>" + rows + "</sheetData></worksheet>");
        using OpcPackage p = OpcPackage.Open(new MemoryStream(file));
        p.FindPart("/xl/calcChain.xml")!.SetBytes(Encoding.UTF8.GetBytes("<calcChain xmlns=\"" + TestBook.Main + "\">"
            + string.Concat(cells.Select(static c => "<c r=\"" + c + "\" i=\"1\"/>")) + "</calcChain>"));
        using var ms = new MemoryStream();
        p.WriteTo(ms);
        return ms.ToArray();
    }

    private static XElement Part(byte[] file, string name)
    {
        using OpcPackage p = OpcPackage.Open(new MemoryStream(file));
        return XElement.Parse(Encoding.UTF8.GetString(p.FindPart(name)!.GetBytes().Span).TrimStart('\uFEFF'));
    }

    private static bool HasPart(byte[] file, string name)
    {
        using OpcPackage p = OpcPackage.Open(new MemoryStream(file));
        return p.FindPart(name) is not null;
    }

    /// <summary>The formula each cell computes, a shared dependent read through its master.</summary>
    private static string? Effective(Workbook wb, string sheet, string address)
    {
        Worksheet ws = wb.Sheets[sheet];
        CellFormula? f = ws[address].FormulaDetail;
        if (f is null || f.Kind != CellFormulaKind.Shared || f.Text.Length > 0)
        {
            return f?.Text;
        }

        foreach (CellRowView row in ws.Store.EnumerateRows())
        {
            for (int i = 0; i < row.Count; i++)
            {
                if (row.FormulaAt(i) is { Kind: CellFormulaKind.Shared, Text.Length: > 0 } m && m.SharedIndex == f.SharedIndex)
                {
                    CellAddress at = CellAddress.Parse(address);
                    return FormulaPrinter.Print(FormulaTranslator.Translate(FormulaParser.Parse(m.Text), at.Row - row.Row, at.Column - row.ColumnAt(i)));
                }
            }
        }

        return "(no master)";
    }

    /// <summary>The structural rules of the saved sheet: a master for every shared cell, inside its range, and a chain of formula cells only.</summary>
    private static void AssertSound(byte[] saved, string sheetPart = "/xl/worksheets/sheet1.xml")
    {
        XElement sheet = Part(saved, sheetPart);
        var formulas = sheet.Descendants(S + "c").Where(c => c.Element(S + "f") is not null)
            .Select(c => (Cell: (string)c.Attribute("r")!, F: c.Element(S + "f")!)).ToList();
        var shared = formulas.Where(x => (string?)x.F.Attribute("t") == "shared").ToList();
        foreach (var group in shared.GroupBy(x => (string)x.F.Attribute("si")!))
        {
            var master = Assert.Single(group, x => x.F.Value.Length > 0);
            Assert.True(CellRange.TryParse((string)master.F.Attribute("ref")!, out CellRange range));
            Assert.All(group, x => Assert.True(range.Contains(CellAddress.Parse(x.Cell)), x.Cell + " is outside " + range));
        }

        if (HasPart(saved, "/xl/calcChain.xml"))
        {
            var named = Part(saved, "/xl/calcChain.xml").Elements(S + "c").Select(c => (string)c.Attribute("r")!);
            Assert.All(named, n => Assert.Contains(n, formulas.Select(x => x.Cell)));
        }
    }

    // Saves, checks the structure, and checks each "cell=formula" (empty formula: the cell has none) before and after reopening.
    private static byte[] Check(Workbook wb, params string[] expected)
    {
        foreach (string e in expected)
        {
            string[] p = e.Split('=', 2);
            Assert.Equal(e, p[0] + "=" + Effective(wb, "Data", p[0]));
        }

        byte[] saved = TestBook.Save(wb);
        AssertSound(saved);
        using Workbook again = TestBook.Open(saved);
        foreach (string e in expected)
        {
            string[] p = e.Split('=', 2);
            Assert.Equal(e, p[0] + "=" + Effective(again, "Data", p[0]));
        }

        return saved;
    }

    private static readonly string[] Untouched = ["D3=A3*2", "D4=A4*2", "D5=A5*2", "F3=A3+$A$1", "G3=B3+$A$1", "H3=C3+$A$1"];

    [Fact]
    public void UneditedSheetsRoundTripByteForByte()
    {
        byte[] input = Book();
        using Workbook wb = TestBook.Open(input);
        wb.Sheets["Data"].Load();
        Assert.Equal(TestBook.PartHashes(input), TestBook.PartHashes(TestBook.Save(wb)));
    }

    [Fact]
    public void ARewrittenSheetWritesUntouchedGroupsArraysAndChainAsBefore()
    {
        byte[] input = Book();
        using Workbook wb = TestBook.Open(input);
        wb.Sheets["Data"]["A1"].SetNumber(2);
        byte[] saved = Check(wb, Untouched);
        Assert.Equal(
            Part(input, "/xl/worksheets/sheet1.xml").Descendants(S + "f").Select(f => f.ToString()),
            Part(saved, "/xl/worksheets/sheet1.xml").Descendants(S + "f").Select(f => f.ToString()));
        Assert.Equal(TestBook.PartHashes(input)["/xl/calcChain.xml"], TestBook.PartHashes(saved)["/xl/calcChain.xml"]);
    }

    [Theory]
    [InlineData("number")]
    [InlineData("string")]
    [InlineData("boolean")]
    [InlineData("error")]
    [InlineData("date")]
    [InlineData("value")]
    [InlineData("clearValue")]
    [InlineData("range")]
    [InlineData("style")]
    public void SettingAValueOnAMasterKeepsItsFormulaAndGroup(string how)
    {
        using Workbook wb = TestBook.Open(Book());
        Cell d3 = wb.Sheets["Data"]["D3"];
        switch (how)
        {
            case "number": d3.SetNumber(9); break;
            case "string": d3.SetString("x"); break;
            case "boolean": d3.SetBoolean(true); break;
            case "error": d3.SetError(CellError.NotAvailable); break;
            case "date": d3.SetDate(new DateTime(2024, 1, 2)); break;
            case "value": d3.Value = CellValue.FromNumber(9); break;
            case "clearValue": d3.ClearValue(); break;
            case "range": wb.Sheets["Data"].Range("D3").Values = new object?[,] { { 9 } }; break;
            default: d3.StyleIndex = 0; break;
        }

        Check(wb, Untouched);
    }

    [Fact]
    public void RemovingTheMastersFormulaThenSettingAValueKeepsTheOthers()
    {
        using Workbook wb = TestBook.Open(Book());
        Cell d3 = wb.Sheets["Data"]["D3"];
        d3.Formula = null;
        d3.SetNumber(9);
        byte[] saved = Check(wb, "D3=", "D4=A4*2", "D5=A5*2", "G3=B3+$A$1");
        Assert.False(HasPart(saved, "/xl/calcChain.xml"));
        using Workbook again = TestBook.Open(saved);
        Assert.Equal(4, again.Sheets["Data"]["D4"].Number); // cached results stay
    }

    [Theory]
    [InlineData("formula")]
    [InlineData("detail")]
    [InlineData("empty")]
    [InlineData("detailNull")]
    [InlineData("clear")]
    [InlineData("rangeClear")]
    [InlineData("dynamic")]
    public void ReplacingOrRemovingAMasterDetachesItsGroup(string how)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        string expected = "D3=";
        switch (how)
        {
            case "formula": ws["D3"].Formula = "A1"; expected = "D3=A1"; break;
            case "detail": ws["D3"].FormulaDetail = CellFormula.FromText("A1"); expected = "D3=A1"; break;
            case "empty": ws["D3"].Formula = string.Empty; break;
            case "detailNull": ws["D3"].FormulaDetail = null; break;
            case "clear": Assert.True(ws["D3"].Clear()); break;
            case "rangeClear": ws.Range("D2:D3").Clear(); break;
            default: ws["D3"].SetDynamicArrayFormula("A1"); expected = "D3=A1"; break;
        }

        Check(wb, expected, "D4=A4*2", "D5=A5*2", "F3=A3+$A$1", "G3=B3+$A$1");
    }

    [Fact]
    public void ClearingAWholeGroupLeavesNothingBehind()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        wb.Sheets["Data"].Range("D3:D5").Clear();
        Check(wb, "D3=", "D4=", "D5=", "G3=B3+$A$1");
    }

    [Theory]
    [InlineData("formula")]
    [InlineData("null")]
    [InlineData("clear")]
    public void EditingAMemberLeavesTheGroupInPlace(string how)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Cell d4 = wb.Sheets["Data"]["D4"];
        switch (how)
        {
            case "formula": d4.Formula = "1+1"; break;
            case "null": d4.FormulaDetail = null; break;
            default: d4.Clear(); break;
        }

        byte[] saved = Check(wb, how == "formula" ? "D4=1+1" : "D4=", "D3=A3*2", "D5=A5*2");
        Assert.Contains(Part(saved, "/xl/worksheets/sheet1.xml").Descendants(S + "f"), f => (string?)f.Attribute("ref") == "D3:D5");
    }

    [Theory]
    [InlineData("D3")]
    [InlineData("G3")]
    public void MergingOverAMasterKeepsTheCellsOutsideTheMerge(string covered)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        wb.Sheets["Data"].Range(covered == "D3" ? "C3:D3" : "E3:G3").Merge();
        if (covered == "D3")
        {
            Check(wb, "D3=", "D4=A4*2", "D5=A5*2");
        }
        else
        {
            Check(wb, "F3=", "G3=", "H3=C3+$A$1", "D4=A4*2");
        }
    }

    [Theory]
    [InlineData("D4")]
    [InlineData("J9")]
    public void CopyingAMastersRecordNeverMakesASecondMaster(string target)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws[target].FormulaDetail = ws["D3"].FormulaDetail;
        Check(wb, target + "=A3*2", "D3=A3*2", "D5=A5*2");
    }

    [Theory]
    [InlineData("J9", "G9*2")]
    [InlineData("D3", "A3*2")]
    public void CopyingAMembersRecordOutsideItsGroupCopiesTheFormula(string target, string expected)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws[target].FormulaDetail = ws["D4"].FormulaDetail;
        Check(wb, target + "=" + expected, "D4=A4*2", "D5=A5*2");
    }

    [Fact]
    public void MovingAMasterByCopyAndClearKeepsEveryFormula()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws["J9"].FormulaDetail = ws["D3"].FormulaDetail;
        ws["D3"].Clear();
        Check(wb, "J9=A3*2", "D3=", "D4=A4*2", "D5=A5*2");
    }

    [Fact]
    public void AMemberPutBackStaysInItsGroupAndAMastersNewTextAppliesToTheGroup()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws["D4"].FormulaDetail = ws["D4"].FormulaDetail;
        ws["D3"].FormulaDetail = ws["D3"].FormulaDetail! with { Text = "A3*3" };
        byte[] saved = Check(wb, "D3=A3*3", "D4=A4*3", "D5=A5*3");
        Assert.Equal(2, Part(saved, "/xl/worksheets/sheet1.xml").Descendants(S + "f").Count(f => (string?)f.Attribute("si") == "0" && f.Value.Length == 0));
    }

    [Fact]
    public void ASharedRecordThatNeverGetsAMasterIsRefusedAtSave()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        wb.Sheets["Data"]["J9"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 7);
        OfficeUnsupportedException ex = Assert.Throws<OfficeUnsupportedException>(() => TestBook.Save(wb));
        Assert.Contains("J9", ex.Message, StringComparison.Ordinal);
        wb.Sheets["Data"]["J9"].Clear();
        Check(wb, Untouched);
    }

    [Fact]
    public void MembersMayBeGivenBeforeTheirMaster()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws["J3"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 7);
        ws["J2"].FormulaDetail = new CellFormula("A2", CellFormulaKind.Shared, "J2:J3", 7);
        Check(wb, "J2=A2", "J3=A3");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ASecondGroupUnderAnIndexAlreadyUsedKeepsItsOwnFormulas(bool membersFirst)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        var master = new CellFormula("A3*100", CellFormulaKind.Shared, "J3:J4", 0);
        var member = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        if (membersFirst)
        {
            ws["J4"].FormulaDetail = member;
            ws["J3"].FormulaDetail = master;
        }
        else
        {
            ws["J3"].FormulaDetail = master;
            ws["J4"].FormulaDetail = member;
        }

        Check(wb, "J3=A3*100", "J4=A4*100", "D4=A4*2", "D5=A5*2");
    }

    [Fact]
    public void AMasterGivenAgainOnALargerRangeRedefinesTheGroup()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws["D3"].FormulaDetail = new CellFormula("A3*3", CellFormulaKind.Shared, "D3:D6", 0);
        Check(wb, "D3=A3*3", "D4=A4*3", "D5=A5*3");
    }

    [Fact]
    public void RemovingAMasterThatCannotBeReadIsRefusedOnlyWhileOtherCellsDependOnIt()
    {
        using Workbook wb = TestBook.Open(Book(Rows.Replace(">A3*2<", ">A3*(<", StringComparison.Ordinal)));
        Worksheet ws = wb.Sheets["Data"];
        ws["D3"].Clear();
        Assert.Throws<OfficeUnsupportedException>(() => TestBook.Save(wb));
        ws.Range("D4:D5").Clear();
        Check(wb, "D3=", "D4=", "D5=");
    }

    [Fact]
    public void RecalculationFollowsTheDetachedFormulas()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        wb.Recalculate();
        ws["D3"].Formula = null;
        ws["D3"].SetNumber(9);
        ws["A4"].SetNumber(21);
        wb.Recalculate();
        Assert.Equal(42, ws["D4"].Number);
        Assert.Equal(9, ws["D3"].Number);
        Assert.Equal(6, ws["D5"].Number);
    }

    [Theory]
    [InlineData(OfficeFormat.Xls)]
    [InlineData(OfficeFormat.Ods)]
    [InlineData(OfficeFormat.Xlsb)]
    public void OtherWritersGetTheDetachedFormulas(OfficeFormat format)
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        wb.Sheets["Data"]["D3"].Clear();
        using var ms = new MemoryStream();
        wb.SaveAs(ms, format);
        ms.Position = 0;
        using Workbook again = Workbook.Open(ms);
        Assert.Equal("A4*2", Effective(again, "Data", "D4"));
        Assert.Equal("A5*2", Effective(again, "Data", "D5"));
    }

    [Theory]
    [InlineData(OfficeFormat.Xlsx, true)]
    [InlineData(OfficeFormat.Xlsb, true)]
    [InlineData(OfficeFormat.Xls, true)]
    [InlineData(OfficeFormat.Ods, false)]
    [InlineData(OfficeFormat.Csv, false)]
    [InlineData(OfficeFormat.Html, false)]
    public void OnlyExcelFormatsRefuseWhatExcelCannotStore(OfficeFormat format, bool refused)
    {
        using Workbook wb = TestBook.Open(Book());
        wb.Sheets["Data"]["J9"].FormulaDetail = Orphan;
        using var ms = new MemoryStream();
        Exception? ex = Record.Exception(() => wb.SaveAs(ms, format));
        Assert.Equal(refused, ex is OfficeUnsupportedException);
        Assert.Equal(refused, ms.Length == 0);
    }

    [Fact]
    public void ARefusedSaveLeavesTheFileAsItWas()
    {
        string path = Path.Combine(Path.GetTempPath(), "onedocument-refused-" + Environment.ProcessId.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xlsx");
        byte[] input = Book();
        File.WriteAllBytes(path, input);
        try
        {
            using (Workbook wb = Workbook.Open(path))
            {
                wb.Sheets["Data"]["J9"].FormulaDetail = Orphan;
                Assert.Throws<OfficeUnsupportedException>(() => wb.Save());
            }

            Assert.Equal(input, File.ReadAllBytes(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ASheetCopyKeepsWhatIsStillToBeRefused()
    {
        using Workbook wb = TestBook.Open(Book());
        wb.Sheets["Data"]["J9"].FormulaDetail = Orphan;
        using Workbook destination = Workbook.Create();
        wb.Sheets["Data"].CopyTo(destination);
        Assert.Throws<OfficeUnsupportedException>(() => TestBook.Save(destination));
    }

    // How Excel reads the next three states is unconfirmed, so they are saved as given.
    [Theory]
    [InlineData("B8", false, "<f>1</f>")]
    [InlineData("E12", false, "<f>1</f>")]
    [InlineData("B8", true, "<f t=\"array\" ref=\"B8\">1</f>")]
    [InlineData("E12", true, "<f t=\"array\" ref=\"E12\">1</f>")]
    public void AFormulaInsideAnArrayOrDataTableIsSavedAsGiven(string address, bool dynamic, string stored)
    {
        using Workbook wb = TestBook.Open(Book());
        Worksheet ws = wb.Sheets["Data"];
        if (dynamic)
        {
            ws[address].SetDynamicArrayFormula("1");
        }
        else
        {
            ws[address].Formula = "1";
        }

        byte[] saved = Check(wb, address + "=1", "B7=A3:A5*10", "D4=A4*2");
        Assert.Equal(stored, Stored(saved, address));
        Assert.Contains("ref=\"B7:B9\"", Stored(saved, "B7"), StringComparison.Ordinal);
        Assert.Contains("ref=\"E11:E12\"", Stored(saved, "E11"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("A3:A5")]
    [InlineData("D4:D5")]
    public void AnArrayCreatedOverFormulasKeepsThemAll(string over)
    {
        using Workbook wb = TestBook.Open(Book(Rows.Replace("<c r=\"A4\"><v>2</v></c>", "<c r=\"A4\"><f>1+1</f><v>2</v></c>", StringComparison.Ordinal)));
        Worksheet ws = wb.Sheets["Data"];
        CellRange range = CellRange.Parse(over);
        string anchor = range.TopLeft.ToString();
        ws[anchor].FormulaDetail = new CellFormula("C1*2", CellFormulaKind.Array, over);
        byte[] saved = Check(wb, anchor + "=C1*2", "A4=1+1", "D5=A5*2");
        Assert.Equal("<f t=\"array\" ref=\"" + over + "\">C1*2</f>", Stored(saved, anchor));
    }

    [Theory]
    [InlineData("B7")]
    [InlineData("E11")]
    public void AnArrayRecordCopiedAwayFromItsRangeIsSavedAsGiven(string anchor)
    {
        using Workbook wb = TestBook.Open(Book());
        Worksheet ws = wb.Sheets["Data"];
        ws["J9"].FormulaDetail = ws[anchor].FormulaDetail;
        byte[] saved = TestBook.Save(wb);
        Assert.Equal(Stored(saved, anchor), Stored(saved, "J9"));
    }

    [Fact]
    public void AnArrayCreatedOverASharedMasterLeavesTheOtherGroupsAlone()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        Worksheet ws = wb.Sheets["Data"];
        ws["D3"].FormulaDetail = new CellFormula("A1:A3*2", CellFormulaKind.Array, "D3:D5");
        Check(wb, "D3=A1:A3*2", "D4=A4*2", "D5=A5*2", "G3=B3+$A$1");
    }

    [Fact]
    public void AOneCellArrayRecordMovesWithItsCopy()
    {
        using Workbook wb = TestBook.Open(Book());
        Worksheet ws = wb.Sheets["Data"];
        ws["J9"].FormulaDetail = new CellFormula("SUM(A3:A5*2)", CellFormulaKind.Array, "J9");
        ws["K9"].FormulaDetail = ws["J9"].FormulaDetail;
        Assert.Equal("K9", ws["K9"].FormulaDetail!.Reference);
        Check(wb, "K9=SUM(A3:A5*2)");
    }

    [Theory]
    [InlineData("B8")]
    [InlineData("E12")]
    public void ValuesInsideAnArrayOrDataTableLeaveItsFormula(string address)
    {
        using Workbook wb = TestBook.Open(Book());
        wb.Sheets["Data"][address].SetNumber(99);
        wb.Sheets["Data"][address].Clear();
        Check(wb, "B7=A3:A5*10");
    }

    [Theory]
    [InlineData("B7")]
    [InlineData("E11")]
    public void TheFirstCellOfAnArrayOrDataTableCanBeClearedOrReplaced(string anchor)
    {
        using Workbook wb = TestBook.Open(Book());
        Worksheet ws = wb.Sheets["Data"];
        ws[anchor].Formula = "1";
        ws[anchor].Clear();
        byte[] saved = Check(wb, anchor + "=", "D4=A4*2");
        Assert.DoesNotContain(Part(saved, "/xl/worksheets/sheet1.xml").Descendants(S + "f"), f => ((string?)f.Attribute("ref"))?.StartsWith(anchor, StringComparison.Ordinal) == true);
    }

    [Fact]
    public void AFormulaInASpillRangeStopsTheSpill()
    {
        using Workbook wb = TestBook.Open(Book());
        Worksheet ws = wb.Sheets["Data"];
        ws["C8"].Formula = "1+1";
        byte[] saved = Check(wb, "C7=A3:A5*100", "C8=1+1", "C9=");
        Assert.Contains(Part(saved, "/xl/worksheets/sheet1.xml").Descendants(S + "f"), f => (string?)f.Attribute("ref") == "C7");
        Assert.True(ws["C9"].Value.IsEmpty);
    }

    [Fact]
    public void CopyingASheetKeepsGroupsAndDataTableInputs()
    {
        using Workbook wb = TestBook.Open(Book());
        using Workbook destination = Workbook.Create();
        wb.Sheets["Data"].CopyTo(destination);
        byte[] saved = TestBook.Save(destination);
        using Workbook again = TestBook.Open(saved);
        Assert.Equal("A4*2", Effective(again, "Data", "D4"));
        Assert.Contains("r1=\"A1\"", again.Sheets["Data"]["E11"].FormulaDetail!.RawAttributes!, StringComparison.Ordinal);
    }

    [Fact]
    public void FindReplaceLeavesSharedFormulasAlone()
    {
        using Workbook wb = TestBook.Open(Book(Rows));
        wb.Replace("A3", "A9", new WorkbookReplaceOptions { Formulas = true, Values = false });
        Check(wb, Untouched);
    }

    [Fact]
    public void RedactingAMasterKeepsTheFormulasOutsideTheRegion()
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(new CellRangeRegion("Data", "D3"));
        using Workbook wb = TestBook.Open(Book(Rows));
        using var output = new MemoryStream();
        wb.Redact(plan, output);
        byte[] saved = output.ToArray();
        AssertSound(saved);
        Assert.False(HasPart(saved, "/xl/calcChain.xml"));
        using Workbook again = TestBook.Open(saved);
        Assert.Equal("A4*2", Effective(again, "Data", "D4"));
        Assert.Equal("A5*2", Effective(again, "Data", "D5"));
        Assert.Null(again.Sheets["Data"]["D3"].Formula);
    }

    [Fact]
    public void TemplateExpansionKeepsGroupsOnExpandedAndOnReferringSheets()
    {
        using Workbook wb = Workbook.Create();
        Worksheet data = wb.Sheets[0];
        data.Rename("Data");
        data["A1"].SetString("{% for it in items %}{{ it }}");
        data["C1"].SetString("{% endfor %}");
        data["A2"].SetNumber(100);
        data["A3"].SetNumber(200);
        data["B2"].FormulaDetail = new CellFormula("A2*2", CellFormulaKind.Shared, "B2:B3", 0);
        data["B3"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        data["D2"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.DataTable, "D2:D3", -1, "dt2D=\"0\" dtr=\"0\" r1=\"E1\"");
        Worksheet other = wb.Sheets.Add("Other");
        other["A1"].FormulaDetail = new CellFormula("Data!A1", CellFormulaKind.Shared, "A1:A3", 0);
        other["A2"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        other["A3"].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);

        using JsonDocument json = JsonDocument.Parse("{\"items\":[1,2,3]}");
        XlsxTemplateBinder.Render(wb, json);

        byte[] saved = TestBook.Save(wb);
        using Workbook again = TestBook.Open(saved);
        Assert.Equal("A4*2", Effective(again, "Data", "B4"));
        Assert.Equal("A5*2", Effective(again, "Data", "B5"));
        Assert.Equal("D4:D5", again.Sheets["Data"]["D4"].FormulaDetail!.Reference);
        Assert.Equal("Data!A4", Effective(again, "Other", "A2"));
        Assert.Equal("Data!A5", Effective(again, "Other", "A3"));
        string first = Effective(again, "Other", "A1")!;
        Assert.StartsWith("Data!A1", first, StringComparison.Ordinal);
        foreach (string part in TestBook.PartHashes(saved).Keys.Where(static k => k.StartsWith("/xl/worksheets/sheet", StringComparison.Ordinal)))
        {
            AssertSound(saved, part);
        }
    }

    [Fact]
    public void ClearingTheMasterOfALongGroupIsQuick()
    {
        using Workbook wb = Workbook.Create();
        Worksheet ws = wb.Sheets[0];
        ws["B1"].FormulaDetail = new CellFormula("A1*2", CellFormulaKind.Shared, "B1:B50000", 0);
        for (int r = 2; r <= 50000; r++)
        {
            ws[r, 2].FormulaDetail = new CellFormula(string.Empty, CellFormulaKind.Shared, null, 0);
        }

        ws["B1"].Clear();
        Assert.Equal("A50000*2", ws["B50000"].Formula);
    }

    [Fact]
    public void SanitisingAHiddenRowThatHoldsAMasterLeavesTheSheetAlone()
    {
        using Workbook wb = TestBook.Open(Book(Rows.Replace("<row r=\"3\">", "<row r=\"3\" hidden=\"1\">", StringComparison.Ordinal)));
        wb.Sanitize(SanitizeOptions.Only(InspectionCategory.HiddenRowsColumns));
        Check(wb, Untouched);
    }
}

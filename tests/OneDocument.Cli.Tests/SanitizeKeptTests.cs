using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Inspection;
using Builder = RecursiveAI.OneDocument.Cli.Tests.TortureFiles.Builder;

namespace RecursiveAI.OneDocument.Cli.Tests;

/// <summary>
/// What sanitising leaves in a file must be named: each test plants text in a place that stays and checks the status, the kept item with
/// its place, the inspection of the written file, and that the text is still where the report says it is.
/// </summary>
public partial class SanitizeKeptTests
{
    private const string Planted = "PLANTED-Stays";
    private const string OdRel = TortureFiles.OdRel;
    private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Ct = "application/vnd.openxmlformats-officedocument.";

    static SanitizeKeptTests()
    {
        Documents.DocumentFormats.Register(Formats.FormatRegistry.Default);
        Spreadsheets.SpreadsheetFormats.Register(Formats.FormatRegistry.Default);
        Presentations.PresentationFormats.Register(Formats.FormatRegistry.Default);
    }

    public static TheoryData<string> Kinds => ["docx", "xlsx", "pptx"];

    // ---- parts that are not looked into ----

    [Theory]
    [MemberData(nameof(Kinds))]
    public void A_malformed_part_that_no_category_reads_is_kept_and_named(string kind)
    {
        byte[] input = Package(kind, (b, main) =>
        {
            b.Part("/extra/bad.xml", "application/vnd.example.extra+xml", "<a><b>" + Planted + "</a>");
            b.Rel(main, "rId90", OdRel + "customProperty", "/extra/bad.xml");
        });
        AssertNotChecked(input, "/extra/bad.xml", "could not be read");
    }

    [Theory]
    [MemberData(nameof(Kinds))]
    public void A_part_named_only_by_a_relationship_of_an_unknown_type_is_kept_and_named(string kind)
    {
        byte[] input = Package(kind, (b, main) =>
        {
            b.Part("/extra/note.xml", "application/vnd.example.extra+xml", "<x>" + Planted + "</x>");
            b.Binary("/extra/note.bin", "application/octet-stream", Encoding.ASCII.GetBytes(Planted));
            b.Part("/extra/child.xml", "application/xml", "<x>" + Planted + "</x>");
            b.Rel(main, "rId90", "http://example.com/rel/extra", "/extra/note.xml");
            b.Rel(null, "rId91", "http://example.com/rel/extra", "/extra/note.bin");
            b.Rel("/extra/note.xml", "rId1", OdRel + "customProperty", "child.xml");
        });
        foreach (string part in (string[])["/extra/note.xml", "/extra/note.bin", "/extra/child.xml"])
        {
            AssertNotChecked(input, part, "unknown type");
        }
    }

    [Theory]
    [MemberData(nameof(Kinds))]
    public void A_part_whose_general_content_type_hides_what_it_is_is_kept_and_named(string kind)
    {
        byte[] input = Package(kind, (b, main) =>
        {
            b.Part("/extra/comments.xml", "application/xml", "<comments>" + Planted + "</comments>");
            b.Rel(main, "rId90", OdRel + "comments", "/extra/comments.xml");
        });
        AssertNotChecked(input, "/extra/comments.xml", "content type");
    }

    [Theory]
    [InlineData(true, "/!rId90")]
    [InlineData(false, "/word/document.xml!rId90")]
    public void An_address_named_by_a_relationship_of_an_unknown_type_is_an_external_link(bool ofThePackage, string where)
    {
        byte[] input = Package("docx", (b, main) => b.Rel(ofThePackage ? null : main, "rId90", "http://example.com/rel/extra", "file:///C:/" + Planted, external: true));
        Assert.Contains(Inspect(input).FindingsOf(InspectionCategory.ExternalLinks), f => f.Location == where && f.Detail!.Contains(Planted, StringComparison.Ordinal));
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Everything);
        InspectionReport again = Inspect(output);
        if (ofThePackage)
        {
            Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.ExternalLinks));
            Assert.Contains(report.NotRemoved, n => n.Category == InspectionCategory.ExternalLinks && n.Location == where);
            Assert.Contains(again.FindingsOf(InspectionCategory.ExternalLinks), f => f.Location == where);
        }
        else
        {
            Assert.Equal(SanitizeStatus.Removed, report.StatusOf(InspectionCategory.ExternalLinks));
            Assert.DoesNotContain("rId90", Parts(output), StringComparison.Ordinal);
            Assert.Equal(0, again.CountOf(InspectionCategory.ExternalLinks));
        }
    }

    [Theory]
    [MemberData(nameof(Kinds))]
    public void An_ordinary_generated_document_has_no_unchecked_parts(string kind)
    {
        byte[] input = kind switch { "docx" => TortureFiles.Docx(), "xlsx" => TortureFiles.Xlsx(), _ => TortureFiles.Pptx() };
        (_, SanitizeReport report) = Clean(input, SanitizeOptions.Everything);
        Assert.DoesNotContain(report.NotRemoved, n => n.Code == "sanitize.not-checked");
    }

    // ---- hidden rows and columns through tables and PivotTables ----

    [Theory]
    [InlineData("table", "hidden=\"1\"", "hidden=\"1\"")]
    [InlineData("table", "ht=\"0\" customHeight=\"1\"", "width=\"0\" customWidth=\"1\"")]
    [InlineData("pivotTable", "hidden=\"1\"", "hidden=\"1\"")]
    public void Hidden_rows_and_columns_through_a_table_stay_hidden_and_are_listed(string what, string row, string column)
    {
        byte[] input = Sheet(what, "A1:C3", row, column);
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Default);

        Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(InspectionCategory.HiddenRowsColumns));
        List<NotRemovedItem> kept = [.. report.NotRemoved.Where(n => n.Category == InspectionCategory.HiddenRowsColumns)];
        Assert.Equal(["S!rows 2", "S!columns C"], kept.Select(n => n.Location));
        Assert.All(kept, n => Assert.Contains("sanitise again", n.Reason, StringComparison.Ordinal));
        InspectionReport again = Inspect(output);
        Assert.Contains(again.FindingsOf(InspectionCategory.HiddenRowsColumns), f => f.Location == "S!rows");
        Assert.Contains(again.FindingsOf(InspectionCategory.HiddenRowsColumns), f => f.Location == "S!columns");

        string xml = Text(output, "xl/worksheets/sheet1.xml");
        foreach (string text in (string[])[Planted + "-row", Planted + "-column", Planted + "-outside-row", Planted + "-outside-column"])
        {
            Assert.Contains(text, xml, StringComparison.Ordinal);
        }

        Assert.Contains(row, xml, StringComparison.Ordinal);
        Assert.Contains(column, xml, StringComparison.Ordinal);
    }

    [Fact]
    public void Hidden_rows_away_from_the_table_are_still_cleared_while_those_through_it_stay()
    {
        byte[] input = Sheet("table", "A1:B2", "hidden=\"1\"", "hidden=\"1\"");
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Default);

        string xml = Text(output, "xl/worksheets/sheet1.xml");
        Assert.Contains(Planted + "-row", xml, StringComparison.Ordinal);
        Assert.DoesNotContain(Planted + "-column", xml, StringComparison.Ordinal);
        Assert.DoesNotContain(Planted + "-outside-column", xml, StringComparison.Ordinal);
        Assert.Equal(["S!rows 2"], report.NotRemoved.Where(n => n.Category == InspectionCategory.HiddenRowsColumns).Select(n => n.Location));
        Assert.True(report.RemovedCount(InspectionCategory.HiddenRowsColumns) > 0);
    }

    [Fact]
    public void Nothing_is_listed_as_kept_for_a_hidden_sheet_that_is_removed()
    {
        byte[] input = Sheet("table", "A1:C3", "hidden=\"1\"", "hidden=\"1\"", sheetState: " state=\"hidden\"");
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Default);

        Assert.Equal(SanitizeStatus.Removed, report.StatusOf(InspectionCategory.HiddenSheets));
        Assert.DoesNotContain(report.NotRemoved, n => n.Category == InspectionCategory.HiddenRowsColumns);
        Assert.Equal(0, Inspect(output).CountOf(InspectionCategory.HiddenRowsColumns));
    }

    [Fact]
    public void The_command_line_shows_what_is_kept()
    {
        string dir = Path.Combine(Path.GetTempPath(), "kept-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(dir);
        string input = Path.Combine(dir, "in.xlsx");
        File.WriteAllBytes(input, Sheet("table", "A1:C3", "hidden=\"1\"", "hidden=\"1\""));
        TextWriter console = Console.Out;
        var shown = new StringWriter();
        try
        {
            Console.SetOut(shown);
            Assert.Equal(0, InspectCommand.Sanitize([input, Path.Combine(dir, "out.xlsx")], new StringWriter()));
        }
        finally
        {
            Console.SetOut(console);
            Directory.Delete(dir, recursive: true);
        }

        Assert.Contains("kept S!rows 2: ", shown.ToString(), StringComparison.Ordinal);
        Assert.Contains("kept S!columns C: ", shown.ToString(), StringComparison.Ordinal);
    }

    // ---- helpers ----

    private static void AssertNotChecked(byte[] input, string part, string why)
    {
        (byte[] output, SanitizeReport report) = Clean(input, SanitizeOptions.Default);
        foreach (InspectionCategory c in SanitizeOptions.Default.Categories)
        {
            Assert.Equal(SanitizeStatus.PartlyRemoved, report.StatusOf(c));
            Assert.Contains(report.NotRemoved, n => n.Category == c && n.Location == part && n.Code == "sanitize.not-checked");
        }

        Assert.Contains(Inspect(output).Notes, n => n.StartsWith(part + " ", StringComparison.Ordinal) && n.Contains(why, StringComparison.Ordinal));
        Assert.Contains(Planted, Text(output, part[1..]), StringComparison.Ordinal);
    }

    private static (byte[] Output, SanitizeReport Report) Clean(byte[] input, SanitizeOptions options)
    {
        using var output = new MemoryStream();
        SanitizeReport report = Sanitizer.Sanitize(new MemoryStream(input), output, options);
        return (output.ToArray(), report);
    }

    private static InspectionReport Inspect(byte[] file) => Inspector.Inspect(new MemoryStream(file));

    private static string Text(byte[] zip, string name)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry(name)!.Open());
        return reader.ReadToEnd();
    }

    // Every part's text, relationships included.
    private static string Parts(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        return string.Concat(archive.Entries.Select(e => Text(zip, e.FullName)));
    }

    // The smallest document of a kind, with whatever a test adds to it.
    private static byte[] Package(string kind, Action<Builder, string> add, string body = "", string sheetContent = "<sheetData/>", string sheets = "", string names = "")
    {
        var b = new Builder();
        string main;
        switch (kind)
        {
            case "docx":
                main = "/word/document.xml";
                b.Part(main, Ct + "wordprocessingml.document.main+xml", "<w:document xmlns:w=\"" + TortureFiles.W + "\"><w:body>" + (body.Length == 0 ? "<w:p/>" : body) + "</w:body></w:document>");
                break;
            case "xlsx":
                main = "/xl/workbook.xml";
                b.Part(main, Ct + "spreadsheetml.sheet.main+xml", "<workbook xmlns=\"" + S + "\" xmlns:r=\"" + TortureFiles.R + "\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/>" + sheets + "</sheets>" + names + "</workbook>");
                b.Part("/xl/worksheets/sheet1.xml", Ct + "spreadsheetml.worksheet+xml", "<worksheet xmlns=\"" + S + "\">" + sheetContent + "</worksheet>");
                b.Rel(main, "rId1", OdRel + "worksheet", "worksheets/sheet1.xml");
                break;
            default:
                main = "/ppt/presentation.xml";
                b.Part(main, Ct + "presentationml.presentation.main+xml", "<p:presentation xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:r=\"" + TortureFiles.R + "\">" + body + "</p:presentation>");
                break;
        }

        b.Rel(null, "rId1", OdRel + "officeDocument", main[1..]);
        add(b, main);
        return b.ToBytes();
    }

    // A 3 by 3 sheet whose second row and third column are hidden, with cells beyond the given range in both, and a table or PivotTable.
    private static byte[] Sheet(string what, string range, string row, string column, string sheetState = "")
    {
        var b = new Builder();
        const string wb = "/xl/workbook.xml";
        const string sheet = "/xl/worksheets/sheet1.xml";
        b.Rel(null, "rId1", OdRel + "officeDocument", wb[1..]);
        b.Part(wb, Ct + "spreadsheetml.sheet.main+xml", "<workbook xmlns=\"" + S + "\" xmlns:r=\"" + TortureFiles.R + "\"><sheets><sheet name=\"S\" sheetId=\"1\"" + sheetState
            + " r:id=\"rId1\"/><sheet name=\"Other\" sheetId=\"2\" r:id=\"rId2\"/></sheets></workbook>");
        string data = "<row r=\"1\">" + Cell("A1", "H1") + Cell("B1", "H2") + Cell("C1", "H3") + "</row>"
            + "<row r=\"2\" " + row + ">" + Cell("A2", Planted + "-row") + Cell("E2", Planted + "-outside-row") + "</row>"
            + "<row r=\"3\">" + Cell("A3", "v") + Cell("C3", Planted + "-column") + "</row>"
            + "<row r=\"9\">" + Cell("C9", Planted + "-outside-column") + "</row>";
        b.Part(sheet, Ct + "spreadsheetml.worksheet+xml", "<worksheet xmlns=\"" + S + "\"><cols><col min=\"3\" max=\"3\" " + column + "/></cols><sheetData>" + data + "</sheetData></worksheet>");
        b.Part("/xl/worksheets/sheet2.xml", Ct + "spreadsheetml.worksheet+xml", "<worksheet xmlns=\"" + S + "\"><sheetData/></worksheet>");
        b.Rel(wb, "rId1", OdRel + "worksheet", "worksheets/sheet1.xml");
        b.Rel(wb, "rId2", OdRel + "worksheet", "worksheets/sheet2.xml");
        if (what == "table")
        {
            b.Part("/xl/tables/table1.xml", Ct + "spreadsheetml.table+xml", "<table xmlns=\"" + S + "\" id=\"1\" name=\"T\" displayName=\"T\" ref=\"" + range + "\"/>");
            b.Rel(sheet, "rId1", OdRel + "table", "/xl/tables/table1.xml");
        }
        else
        {
            b.Part("/xl/pivotTables/pivotTable1.xml", Ct + "spreadsheetml.pivotTable+xml", "<pivotTableDefinition xmlns=\"" + S + "\" name=\"P\" cacheId=\"1\"><location ref=\"" + range + "\"/></pivotTableDefinition>");
            b.Rel(sheet, "rId1", OdRel + "pivotTable", "/xl/pivotTables/pivotTable1.xml");
        }

        return b.ToBytes();
    }
}

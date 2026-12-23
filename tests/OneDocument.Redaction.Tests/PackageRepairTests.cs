using System.Text;
using System.Text.RegularExpressions;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Packaging;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Places that cannot hold a mark: what redaction leaves there has to be something an application reads.
public class PackageRepairTests
{
    private const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Main = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";

    private static byte[] Redact(byte[] input, params RedactionMatch[] matches)
    {
        var plan = new RedactionPlan();
        foreach (RedactionMatch match in matches)
        {
            plan.Matches.Add(match);
        }

        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        file.Redact(plan, output);
        return output.ToArray();
    }

    private static string? Part(byte[] package, string name)
    {
        using OpcPackage p = OpcPackage.Open(new MemoryStream(package), leaveOpen: true);
        return p.FindPart(name) is { } part ? Encoding.UTF8.GetString(part.GetBytes().Span) : null;
    }

    [Fact]
    public void AThresholdThatHeldTheTextTakesItsRuleAlong()
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>",
            sheetExtra: "<conditionalFormatting sqref=\"A1\"><cfRule type=\"colorScale\" priority=\"1\"><colorScale><cfvo type=\"num\" val=\"4419\"/><cfvo type=\"max\"/>"
                + "<color rgb=\"FF000000\"/><color rgb=\"FFFFFFFF\"/></colorScale></cfRule></conditionalFormatting>");

        string sheet = Part(Redact(input, RedactionMatch.Literal("4419")), "/xl/worksheets/sheet1.xml")!;

        Assert.DoesNotContain("conditionalFormatting", sheet, StringComparison.Ordinal);
        Assert.DoesNotContain("4419", sheet, StringComparison.Ordinal);
    }

    [Fact]
    public void ASheetNameGrownTooLongIsShortenedWithItsReferences()
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>",
            sheets: "<sheet name=\"one two six ten\" sheetId=\"2\" r:id=\"rId2\"/>",
            workbookExtra: "<definedNames><definedName name=\"there\">'one two six ten'!$A$1</definedName></definedNames>",
            extra: static b => b.Add("/xl/worksheets/sheet2.xml", Sml + "worksheet+xml", "<worksheet " + Main + "><sheetData/></worksheet>")
                .Rel("/xl/workbook.xml", "rId2", "worksheet", "worksheets/sheet2.xml"));

        string workbook = Part(Redact(input, RedactionMatch.Pattern("one|two|six|ten")), "/xl/workbook.xml")!;

        string name = Regex.Matches(workbook, "<sheet name=\"([^\"]*)\"")[1].Groups[1].Value;
        Assert.InRange(name.Length, 1, 31);
        Assert.Contains(">" + name + "!$A$1</definedName>", workbook, StringComparison.Ordinal);
    }

    [Fact]
    public void SlicersStillNameTheirCacheAndField()
    {
        const string x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>",
            extra: static b => b
                .Add("/xl/slicerCaches/slicerCache1.xml", "application/vnd.ms-excel.slicerCache+xml", "<slicerCacheDefinition xmlns=\"" + x14 + "\" name=\"Slicer_Quokka\" sourceName=\"Quokka\"/>")
                .Add("/xl/slicers/slicer1.xml", "application/vnd.ms-excel.slicer+xml", "<slicers xmlns=\"" + x14 + "\"><slicer name=\"Quokka\" cache=\"Slicer_Quokka\" rowHeight=\"1\"/></slicers>")
                .Rel("/xl/workbook.xml", "rId7", "http://schemas.microsoft.com/office/2007/relationships/slicerCache", "slicerCaches/slicerCache1.xml")
                .Rel("/xl/worksheets/sheet1.xml", "rId1", "http://schemas.microsoft.com/office/2007/relationships/slicer", "../slicers/slicer1.xml"));

        byte[] output = Redact(input, RedactionMatch.Literal("Quokka"));

        string cache = Part(output, "/xl/slicerCaches/slicerCache1.xml")!;
        string slicer = Part(output, "/xl/slicers/slicer1.xml")!;
        string mark = Regex.Match(cache, "sourceName=\"([^\"]*)\"").Groups[1].Value;
        Assert.StartsWith("REDACTED", mark, StringComparison.Ordinal);
        Assert.Contains("name=\"Slicer_" + mark + "\"", cache, StringComparison.Ordinal);
        Assert.Contains("name=\"" + mark + "\"", slicer, StringComparison.Ordinal);
        Assert.Contains("cache=\"Slicer_" + mark + "\"", slicer, StringComparison.Ordinal);
    }

    [Fact]
    public void IdentifiersTheFormatOwnsStay()
    {
        const string guid = "{4F6A0B1C-2D3E-4F50-8A9B-0C1D2E3F4A5B}";
        byte[] input = Attacks.Docx(
            "<w:sdt><w:sdtPr><w:dataBinding w:xpath=\"/a\" w:storeItemID=\"" + guid + "\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
            static b => b.Add("/word/webextensions/taskpanes.xml", "application/vnd.ms-office.webextensiontaskpanes+xml",
                    "<wetp:taskpanes xmlns:wetp=\"http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11\"><wetp:taskpane dockstate=\"right\" visibility=\"0\" width=\"350\" row=\"4\"/></wetp:taskpanes>")
                .Rel(null, "rId4", "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes", "word/webextensions/taskpanes.xml"));

        byte[] output = Redact(input, RedactionMatch.Pattern("[0-9]+"), RedactionMatch.Literal("right"));

        Assert.Contains(guid, Part(output, "/word/document.xml")!, StringComparison.Ordinal);
        Assert.Contains("dockstate=\"right\" visibility=\"0\" width=\"350\" row=\"4\"", Part(output, "/word/webextensions/taskpanes.xml")!, StringComparison.Ordinal);
    }

    [Fact]
    public void AChartPointThatWasTheTextGoes()
    {
        byte[] input = File.ReadAllBytes(Attacks.Fixture("charts", "chart-area-stacked.xlsx"));

        string chart = Part(Redact(input, RedactionMatch.Literal("19")), "/xl/charts/chart1.xml")!;

        Assert.DoesNotContain("<c:v>19</c:v>", chart, StringComparison.Ordinal);
        Assert.DoesNotContain("<c:v>\u2588\u2588</c:v></c:pt></c:numCache>", chart, StringComparison.Ordinal);
        foreach (Match cache in Regex.Matches(chart, "<c:numCache>.*?</c:numCache>"))
        {
            Assert.DoesNotContain("\u2588", cache.Value, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void PivotNumbersThatHeldTheTextGoAndTheFieldsSayWhatIsLeft()
    {
        byte[] output = Redact(File.ReadAllBytes(Attacks.Fixture("pivots", "calculated-field.xlsx")), RedactionMatch.Pattern("[0-9]{2,}"));

        string records = Part(output, "/xl/pivotCache/pivotCacheRecords1.xml")!;
        string definition = Part(output, "/xl/pivotCache/pivotCacheDefinition1.xml")!;
        Assert.Contains("<m/>", records, StringComparison.Ordinal);
        Assert.DoesNotContain("\u2588", records, StringComparison.Ordinal);
        Assert.DoesNotContain("Value=\"\u2588", definition, StringComparison.Ordinal);
        Assert.Contains("containsBlank=\"1\"", definition, StringComparison.Ordinal);
    }

    [Fact]
    public void PivotFieldNamesStayDistinctAndAreWhatTheSourceHeaderSays()
    {
        byte[] output = Redact(File.ReadAllBytes(Attacks.Fixture("pivots", "calculated-field.xlsx")), RedactionMatch.Pattern("[A-Za-z]{2,}"));

        string definition = Part(output, "/xl/pivotCache/pivotCacheDefinition1.xml")!;
        string[] names = [.. Regex.Matches(definition, "<(?:x:)?cacheField [^>]*?name=\"([^\"]*)\"").Select(static m => m.Groups[1].Value)];
        Assert.True(names.Length > 1);
        Assert.Equal(names.Length, names.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        string sheet = Regex.Match(definition, "<(?:x:)?worksheetSource [^>]*?sheet=\"([^\"]*)\"").Groups[1].Value;
        Assert.Contains("name=\"" + sheet + "\"", Part(output, "/xl/workbook.xml")!, StringComparison.Ordinal);
        using var workbook = RecursiveAI.OneDocument.Spreadsheets.Workbook.Open(new MemoryStream(output));
        Assert.Equal(names[0], workbook.Sheets[sheet]["A1"].Text);
    }

    [Theory]
    [InlineData("0.25", "[0-9]{2,}", "REDACTEDA")]
    [InlineData("1.5E+10*A1", "10", "REDACTEDA*A1")]
    [InlineData("-40%", "4", "-REDACTEDA%")]
    [InlineData("SUM({1,25;3,4})", "25", "SUM({1,\"REDACTEDA\";3,4})")]
    [InlineData("IF(A1=\"say \"\"hi\"\" now\",#N/A,#REF!)", "say \"hi\"|N/A|REF", "IF(A1=\"REDACTEDA now\",#N/A,#REF!)")]
    [InlineData("'O''Hara 2031'!A1+1", "O'Hara", "'REDACTEDA 2031'!A1+1")]
    [InlineData("Table1[[#This Row],[Qty 2031]]*2", "2031|Row", "Table1[[#This Row],[Qty REDACTEDA]]*2")]
    [InlineData("SUM($3:$7)+[1]Sheet1!B2", "[0-9]", "SUM($3:$7)+[1]SheetREDACTEDA!B2")]
    public void WhatIsLeftOfAFormulaIsAFormula(string formula, string pattern, string expected)
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>7</v></c></row>",
            workbookExtra: "<definedNames><definedName name=\"held\">" + System.Security.SecurityElement.Escape(formula) + "</definedName></definedNames>");

        string workbook = Part(Redact(input, RedactionMatch.Pattern(pattern)), "/xl/workbook.xml")!;

        string written = System.Net.WebUtility.HtmlDecode(Regex.Match(workbook, "<definedName [^>]*>([^<]*)<").Groups[1].Value);
        Assert.Equal(expected, written);
        Assert.True(FormulaParser.TryParse(written, out _, out _), written);
    }

    [Fact]
    public void ANumberFormatThatHeldTheTextBecomesGeneral()
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>7</v></c></row>",
            extra: static b => b.Add("/xl/styles.xml", Sml + "styles+xml", "<styleSheet " + Main + "><numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"#,##0.00\"/>"
                    + "<numFmt numFmtId=\"165\" formatCode=\"0 &quot;kg&quot;\"/></numFmts></styleSheet>")
                .Rel("/xl/workbook.xml", "rId8", "styles", "styles.xml"));

        string styles = Part(Redact(input, RedactionMatch.Literal("00")), "/xl/styles.xml")!;

        Assert.Contains("formatCode=\"General\"", styles, StringComparison.Ordinal);
        Assert.Contains("kg", styles, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("number-ranges.xlsx")]
    [InlineData("date-groups.xlsx")]
    public void AGroupedPivotWhoseValuesWereTakenGoesAndItsCellsStay(string name)
    {
        byte[] input = File.ReadAllBytes(Attacks.Fixture("pivots", name));

        byte[] output = Redact(input, RedactionMatch.Pattern("[^ ]+"));

        Assert.Null(Part(output, "/xl/pivotTables/pivotTable1.xml"));
        Assert.Null(Part(output, "/xl/pivotCache/pivotCacheDefinition1.xml"));
        Assert.Null(Part(output, "/xl/pivotCache/pivotCacheRecords1.xml"));
        Assert.DoesNotContain("pivotCache", Part(output, "/xl/workbook.xml")!, StringComparison.Ordinal);
        Assert.Contains("<c ", Part(output, "/xl/worksheets/sheet2.xml")!, StringComparison.Ordinal);
    }

    [Fact]
    public void AGroupedPivotStaysWhenItsValuesDo()
    {
        byte[] output = Redact(File.ReadAllBytes(Attacks.Fixture("pivots", "number-ranges.xlsx")), RedactionMatch.Literal("East"));

        Assert.NotNull(Part(output, "/xl/pivotTables/pivotTable1.xml"));
    }

    [Fact]
    public void AChangeHistoryWithADateThatWasTakenGoesWhole()
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>",
            extra: static b => b
                .Add("/xl/revisions/revisionHeaders.xml", Sml + "revisionHeaders+xml",
                    "<headers " + Main + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" guid=\"{4F6A0B1C-2D3E-4F50-8A9B-0C1D2E3F4A5B}\">"
                    + "<header guid=\"{4F6A0B1C-2D3E-4F50-8A9B-0C1D2E3F4A5B}\" dateTime=\"2031-05-04T10:00:00\" maxSheetId=\"2\" userName=\"u\" r:id=\"rId1\"><sheetIdMap count=\"1\"><sheetId val=\"1\"/></sheetIdMap></header></headers>")
                .Add("/xl/revisions/revisionLog1.xml", Sml + "revisionLog+xml", "<revisions " + Main + "/>")
                .Rel("/xl/workbook.xml", "rId8", "revisionHeaders", "revisions/revisionHeaders.xml")
                .Rel("/xl/revisions/revisionHeaders.xml", "rId1", "revisionLog", "revisionLog1.xml"));

        byte[] output = Redact(input, RedactionMatch.Literal("2031"));

        Assert.Null(Part(output, "/xl/revisions/revisionHeaders.xml"));
        Assert.Null(Part(output, "/xl/revisions/revisionLog1.xml"));
        Assert.DoesNotContain("revision", Part(output, "/xl/_rels/workbook.xml.rels")!, StringComparison.Ordinal);
    }
}

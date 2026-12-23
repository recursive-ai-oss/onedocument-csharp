using System.Buffers.Binary;
using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

/// <summary>What a region held can stand elsewhere in another kind of content or in the form it was shown in.</summary>
public sealed class RegionHeldTests
{
    static RegionHeldTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        SpreadsheetFormats.Register(FormatRegistry.Default);
    }

    private const string Copy = "Jane Roebuck wrote this";
    private const string Rel = "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    private static string P(string text) => "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static RedactionReport Paragraph(byte[] input)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(new ParagraphRegion(0, 0));
        using var output = new MemoryStream();
        using Document doc = Document.Open(new MemoryStream(input));
        return doc.Redact(plan, output);
    }

    private static RedactionReport Cell(byte[] input)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(new CellRangeRegion("Sheet1", "A1"));
        using var output = new MemoryStream();
        using Workbook wb = Workbook.Open(new MemoryStream(input));
        return wb.Redact(plan, output);
    }

    private static void Copied(RedactionReport report)
    {
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-copy");
    }

    // A paragraph that refers to one part, and a second paragraph that repeats what the part holds.
    private static byte[] Holding(string name, string contentType, byte[] content, string copy) => Attacks.Docx(
        "<w:p><w:r><w:object><o:OLEObject xmlns:o=\"urn:schemas-microsoft-com:office:office\" " + Rel + " Type=\"Embed\" r:id=\"rId10\"/></w:object></w:r></w:p>" + P(copy),
        b => b.AddBytes("/word/embeddings/" + name, contentType, content).Rel("/word/document.xml", "rId10", "package", "embeddings/" + name));

    [Fact]
    public void TextOfAnEmbeddedWorkbookThatGoesWithTheRegionIsLookedFor()
    {
        byte[] held = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>" + Copy + "</t></is></c></row>");
        Copied(Paragraph(Holding("book.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", held, Copy)));
    }

    [Fact]
    public void TextAMetafileDrawsIsLookedFor()
    {
        var data = new MemoryStream();
        byte[] header = new byte[88];
        BinaryPrimitives.WriteInt32LittleEndian(header, 1);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(4), 88);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(40), 0x464D4520);
        data.Write(header);
        byte[] chars = Encoding.Unicode.GetBytes(Copy);
        byte[] record = new byte[76 + ((chars.Length + 3) & ~3)];
        BinaryPrimitives.WriteInt32LittleEndian(record, 84);
        BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(4), record.Length);
        BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(44), Copy.Length);
        BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(48), 76);
        chars.CopyTo(record, 76);
        data.Write(record);
        byte[] end = new byte[20];
        BinaryPrimitives.WriteInt32LittleEndian(end, 14);
        BinaryPrimitives.WriteInt32LittleEndian(end.AsSpan(4), 20);
        data.Write(end);
        Copied(Paragraph(Holding("picture.emf", "image/x-emf", data.ToArray(), Copy)));
    }

    [Fact]
    public void AnEmbeddedObjectThatCannotBeReadKeepsTheFileUnverified()
    {
        RedactionReport report = Paragraph(Holding("oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject",
            Attacks.CompoundWithStream("Workbook", [1, 2, 3, 4]), "nothing of it"));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.unrecognised" && g.Message.Contains("A region removed", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("5550104477", "(000) 000\\-0000", "(555) 010-4477")]
    [InlineData("31118", "d mmmm yyyy", "12 March 1985")]
    public void AChartNumberIsLookedForAsTheChartShowsIt(string number, string format, string shown)
    {
        string chart = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numLit><c:formatCode>"
            + format + "</c:formatCode><c:pt idx=\"0\"><c:v>" + number + "</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>";
        byte[] input = Attacks.Docx(
            "<w:p><w:r><w:drawing><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" " + Rel + " r:id=\"rId10\"/></w:drawing></w:r></w:p>" + P(shown),
            b => b.AddBytes("/word/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", Encoding.UTF8.GetBytes(chart))
                .Rel("/word/document.xml", "rId10", "chart", "charts/chart1.xml"));
        Copied(Paragraph(input));
    }

    private static byte[] Styled(string cell, string format, string copy, string sheetExtra = "") => Attacks.Xlsx(
        "<row r=\"1\">" + cell + "</row><row r=\"2\"><c r=\"A2\" t=\"inlineStr\"><is><t>" + copy + "</t></is></c></row>",
        sheetExtra: sheetExtra,
        extra: b => b.AddBytes("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", Encoding.UTF8.GetBytes(
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><numFmts count=\"1\"><numFmt numFmtId=\"200\" formatCode=\"" + format + "\"/></numFmts>"
            + "<cellXfs count=\"2\"><xf numFmtId=\"0\"/><xf numFmtId=\"200\"/></cellXfs><dxfs count=\"1\"><dxf><numFmt numFmtId=\"201\" formatCode=\"(000) 000\\-0000\"/></dxf></dxfs></styleSheet>"))
            .Rel("/xl/workbook.xml", "rId8", "styles", "styles.xml"));

    [Theory]
    [InlineData("d mmmm yyyy", "12 March 1985")]
    [InlineData("General", "3/12/1985")]
    public void ADateStoredAsOneIsLookedForAsTheCellShowsIt(string format, string shown) =>
        Copied(Cell(Styled("<c r=\"A1\" s=\"1\" t=\"d\"><v>1985-03-12</v></c>", format, shown)));

    // The serial number behind a stored date is nothing the cell showed.
    [Fact]
    public void TheSerialNumberOfARemovedDateElsewhereIsNotACopyOfIt() => Assert.True(Cell(Styled("<c r=\"A1\" s=\"1\" t=\"d\"><v>1985-03-12</v></c>", "d mmmm yyyy", "31118")).Verified);

    [Fact]
    public void ANumberIsLookedForAsConditionalFormattingShowsIt() => Copied(Cell(Styled("<c r=\"A1\"><v>5550104477</v></c>", "General", "(555) 010-4477",
        "<conditionalFormatting sqref=\"A1\"><cfRule type=\"expression\" dxfId=\"0\" priority=\"1\"><formula>TRUE</formula></cfRule></conditionalFormatting>")));

    [Theory]
    [InlineData("<w:helpText w:type=\"text\" w:val=\"" + Copy + "\"/><w:textInput/>")]
    [InlineData("<w:statusText w:type=\"text\" w:val=\"" + Copy + "\"/><w:textInput/>")]
    [InlineData("<w:textInput><w:default w:val=\"" + Copy + "\"/></w:textInput>")]
    [InlineData("<w:ddList><w:listEntry w:val=\"Nobody\"/><w:listEntry w:val=\"" + Copy + "\"/></w:ddList>")]
    public void WhatAFormFieldIsGivenIsLookedFor(string data) => Copied(Paragraph(Attacks.Docx(
        "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData>" + data + "</w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>ok</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" + P(Copy))));

    [Fact]
    public void TheListOfAContentControlIsLookedFor() => Copied(Paragraph(Attacks.Docx(
        "<w:p><w:sdt><w:sdtPr><w:dropDownList><w:listItem w:displayText=\"" + Copy + "\" w:value=\"1\"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>pick</w:t></w:r></w:sdtContent></w:sdt></w:p>" + P(Copy))));

    [Fact]
    public void AWorkbookWithAChartSheetCanBeVerified()
    {
        byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>QUOKKA4419</t></is></c></row>",
            sheets: "<sheet name=\"Chart1\" sheetId=\"2\" r:id=\"rId7\"/>",
            extra: b => b.AddBytes("/xl/chartsheets/sheet1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
                    Encoding.UTF8.GetBytes("<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews></chartsheet>"))
                .Rel("/xl/workbook.xml", "rId7", "chartsheet", "chartsheets/sheet1.xml"));
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("QUOKKA4419"));
        using var output = new MemoryStream();
        using Workbook wb = Workbook.Open(new MemoryStream(input));
        RedactionReport report = wb.Redact(plan, output);
        Assert.True(report.Verified, string.Join("; ", report.Gaps));
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("character")]
    [InlineData("table")]
    [InlineData("page")]
    public void AWordTheSchemaFixesForAnAttributeIsNotTheSearchedWord(string word)
    {
        byte[] input = Attacks.Docx(P("The " + word + " here") + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>",
            b => b.AddBytes("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", Encoding.UTF8.GetBytes(
                    "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:style w:type=\"paragraph\" w:styleId=\"a\"/><w:style w:type=\"character\" w:styleId=\"c\"/><w:style w:type=\"table\" w:styleId=\"t\"/></w:styles>"))
                .Rel("/word/document.xml", "rId10", "styles", "styles.xml"));
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(word));
        using var output = new MemoryStream();
        using Document doc = Document.Open(new MemoryStream(input));
        RedactionReport report = doc.Redact(plan, output);
        Assert.True(report.Verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
    }

    [Theory]
    [InlineData("notes.txt", true)]
    [InlineData("notes.zip", true)]
    [InlineData("notes.dat", false)]
    public void AFileThePackagerCarriesIsReadWhenItIsTextOrAZip(string name, bool verified)
    {
        byte[] content = Encoding.UTF8.GetBytes("nothing here at all");
        if (name.EndsWith(".zip", StringComparison.Ordinal))
        {
            using var zip = new MemoryStream();
            using (var z = new System.IO.Compression.ZipArchive(zip, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
            {
                using Stream s = z.CreateEntry("a.txt").Open();
                s.Write(content);
            }

            content = zip.ToArray();
        }

        // Size, flags, label, path, type word, temporary path, then the file.
        var body = new MemoryStream();
        var w = new BinaryWriter(body);
        byte[] label = Encoding.ASCII.GetBytes(name + "\0");
        w.Write((ushort)2);
        w.Write(label);
        w.Write(label);
        w.Write(0x00030000);
        w.Write(label.Length);
        w.Write(label);
        w.Write(content.Length);
        w.Write(content);
        byte[] stream = [.. BitConverter.GetBytes((int)body.Length), .. body.ToArray()];
        byte[] input = Attacks.Docx(P("QUOKKA4419"), b => b
            .AddBytes("/word/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject", Attacks.CompoundWithStream("\u0001Ole10Native", stream))
            .Rel("/word/document.xml", "rId10", "oleObject", "embeddings/oleObject1.bin"));
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("QUOKKA4419"));
        using var output = new MemoryStream();
        using Document doc = Document.Open(new MemoryStream(input));
        RedactionReport report = doc.Redact(plan, output);
        Assert.True(report.Verified == verified, string.Join("; ", report.Gaps));
    }
}

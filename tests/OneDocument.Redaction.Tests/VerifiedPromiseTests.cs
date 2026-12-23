using System.Buffers.Binary;
using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Each case leaves (or once left) redacted text in the saved file, or refused a file that holds none of it.
public sealed class VerifiedPromiseTests
{
    static VerifiedPromiseTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        SpreadsheetFormats.Register(FormatRegistry.Default);
    }

    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string Decl = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>";

    private static string R(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string P(params string[] runs) => "<w:p>" + string.Concat(runs) + "</w:p>";

    private static byte[] WithHeader(string body, string header, string declaration = Decl) => Attacks.Docx(body, b => b
        .AddBytes("/word/header1.xml", Wml + "header+xml", Encoding.UTF8.GetBytes(declaration + "<w:hdr " + W + ">" + header + "</w:hdr>"))
        .Rel("/word/document.xml", "rId5", "header", "/word/header1.xml"));

    private static RedactionReport Redact(byte[] input, RedactionRegion region)
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(region);
        using var output = new MemoryStream();
        using Document document = Document.Open(new MemoryStream(input));
        return document.Redact(plan, output);
    }

    private static RedactionReport RedactSheet(byte[] input, string? term = null, string? cells = null)
    {
        var plan = new RedactionPlan();
        if (term is not null)
        {
            plan.Matches.Add(RedactionMatch.Literal(term));
        }

        if (cells is not null)
        {
            plan.Regions.Add(new CellRangeRegion("Sheet1", cells));
        }

        using var output = new MemoryStream();
        using Workbook workbook = Workbook.Open(new MemoryStream(input));
        return workbook.Redact(plan, output);
    }

    private static string Why(RedactionReport report) => string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors);

    public static TheoryData<string> Separated => new()
    {
        P(R("Jane Roebuck"), "<w:r><w:tab/></w:r>", R("4411-2233")),
        P(R("Jane Roebuck"), "<w:r><w:br/></w:r>", R("17 Elm Street")),
        P(R("Account 4411"), "<w:r><w:noBreakHyphen/></w:r>", R("2233")),
        P(R("Patient "), "<w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>Jon</w:delText></w:r></w:del><w:ins w:id=\"2\" w:author=\"a\">", R("John"), "</w:ins>", R(" Smithson")),
        P("<w:r><w:ruby><w:rubyPr/><w:rt>" + R("yamada") + "</w:rt><w:rubyBase>" + R("Yamada Kenji") + "</w:rubyBase></w:ruby></w:r>"),
    };

    [Theory]
    [MemberData(nameof(Separated))]
    public void AHeaderCopyOfARemovedParagraphIsFoundHoweverItIsPutTogether(string paragraph)
    {
        // The copy in the header is written the way the removed paragraph reads.
        string copy = paragraph.Contains("ruby", StringComparison.Ordinal) ? P(R("Yamada Kenji"))
            : paragraph.Contains("w:del ", StringComparison.Ordinal) ? P(R("Patient John Smithson")) : paragraph;
        RedactionReport report = Redact(WithHeader(paragraph + P(R("keep")), copy), new ParagraphRegion(0, 0));
        Assert.False(report.Verified, Why(report));
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-copy" && g.Location == "/word/header1.xml");
    }

    [Fact]
    public void AShortRemovedParagraphDoesNotHideTheLongOneAfterIt()
    {
        RedactionReport report = Redact(WithHeader(P(R("7")) + P(R("Jane Roebuck lives here")) + P(R("keep")), P(R("7")) + P(R("Jane Roebuck lives here"))), new ParagraphRegion(0, 1));
        Assert.False(report.Verified, Why(report));
    }

    [Theory]
    [InlineData("Flat", "Flat 9 is let", false)]
    [InlineData("Yes", "Yesterday it rained", true)]
    [InlineData("4419", "code 4419.", false)]
    [InlineData("4419", "code 944190", true)]
    [InlineData("No", "No 7 Elm", true)]
    public void ShortValuesCountAsWholeWords(string removed, string header, bool verified)
    {
        RedactionReport report = Redact(WithHeader(P(R(removed)) + P(R("keep")), P(R(header))), new ParagraphRegion(0, 0));
        Assert.True(report.Verified == verified, Why(report));
    }

    [Fact]
    public void AHeaderInAnEncodingThatIsNotReadIsNamed()
    {
        byte[] input = WithHeader(P(R("x")), P(R("+AEo-ane")), "<?xml version=\"1.0\" encoding=\"UTF-7\"?>");
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(input, [RedactionMatch.Literal("Jane")], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        Assert.False(report.Verified);
    }

    [Fact]
    public void AnAccentedCopyInItsOtherFormStopsVerification()
    {
        RedactionReport report = Redact(WithHeader(P(R("Ren\u00E9e Fontaine")) + P(R("keep")), P(R("Rene\u0301e Fontaine"))), new ParagraphRegion(0, 0));
        Assert.False(report.Verified, Why(report));
    }

    [Theory]
    [InlineData("line one\nline two", "line one\nline two")]
    [InlineData("line one_x000D_\nline two", "line one\nline two")]
    public void ATwoLineCellIsFoundInAComment(string cell, string comment)
    {
        byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>", "<si><t>" + cell + "</t></si>", b => b
            .AddBytes("/xl/comments1.xml", Sml + "comments+xml", Encoding.UTF8.GetBytes(Decl + "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors><author>a</author></authors><commentList><comment ref=\"C5\" authorId=\"0\"><text><t>" + comment + "</t></text></comment></commentList></comments>"))
            .Rel("/xl/worksheets/sheet1.xml", "rId3", "comments", "/xl/comments1.xml"));
        RedactionReport report = RedactSheet(input, cells: "A1");
        Assert.False(report.Verified, Why(report));
    }

    [Fact]
    public void ASharedStringsPartOfAnotherNameIsStillRead()
    {
        byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>", null,
            b => b.AddBytes("/xl/strings.dat", Sml + "sharedStrings+xml", Encoding.UTF8.GetBytes(Decl + "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>Jane Roebuck</t></si></sst>"))
                .Rel("/xl/workbook.xml", "rId9", "sharedStrings", "strings.dat"),
            sheetExtra: "<headerFooter><oddHeader>&amp;LJane Roebuck</oddHeader></headerFooter>");
        RedactionReport report = RedactSheet(input, cells: "A1");
        Assert.False(report.Verified, Why(report));
    }

    private static byte[] Dated(string cell, string format) => Attacks.Xlsx("<row r=\"1\">" + cell + "</row>", null, b => b
        .AddBytes("/xl/styles.xml", Sml + "styles+xml", Encoding.UTF8.GetBytes(Decl + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            + format + "</styleSheet>"))
        .Rel("/xl/workbook.xml", "rId8", "styles", "styles.xml"));

    private static string Style(int id, string? code) => (code is null ? string.Empty : "<numFmts count=\"1\"><numFmt numFmtId=\"" + id + "\" formatCode=\"" + code + "\"/></numFmts>")
        + "<fonts count=\"1\"><font/></fonts><fills count=\"1\"><fill/></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs>"
        + "<cellXfs count=\"2\"><xf/><xf numFmtId=\"" + id + "\" applyNumberFormat=\"1\"/></cellXfs>";

    [Fact]
    public void ADateStoredAsTextIsRemovedByWhatItsFormatShows()
    {
        byte[] input = Dated("<c r=\"A1\" s=\"1\" t=\"d\"><v>1985-03-12</v></c>", Style(200, "d\\ mmmm\\ yyyy"));
        RedactionReport report = RedactSheet(input, term: "12 March 1985");
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0);
    }

    [Theory]
    [InlineData(200, "[$-419]d\\ mmmm\\ yyyy", "15 \u044F\u043D\u0432\u0430\u0440\u044F 2020")]
    [InlineData(200, "[$-405]d\\.\\ mmmm\\ yyyy", "15. ledna 2020")]
    [InlineData(200, "[DBNum2]General", "\u58F9\u4EDF")]
    [InlineData(200, "aaaa", "\u661F\u671F\u4E09")]
    [InlineData(31, null, "2020\u5E741\u670815\u65E5")]
    public void AFormatThatIsNotKnownToBeShownFaithfullyStopsAMatchItCouldShow(int id, string? code, string term)
    {
        byte[] input = Dated("<c r=\"A1\" s=\"1\"><v>43845</v></c>", Style(id, code));
        RedactionReport report = RedactSheet(input, term: term);
        Assert.False(report.Verified, Why(report));
    }

    [Theory]
    [InlineData(200, "[$-419]d\\ mmmm\\ yyyy", "Jane Roebuck")]
    [InlineData(200, "[$-405]d\\.\\ mmmm\\ yyyy", "Jane Roebuck")]
    [InlineData(200, "[$-405]d\\.\\ mmmm\\ yyyy", "4411-2233")]
    [InlineData(31, null, "Roebuck")]
    [InlineData(200, "[$-407]d\\.\\ mmmm\\ yyyy", "Roebuck")]
    [InlineData(200, "[$-409]d\\ mmm\\ yyyy h:mm AM/PM", "Roebuck")]
    [InlineData(14, null, "Roebuck")]
    public void AFormatStaysQuietForWhatItCannotSpell(int id, string? code, string term)
    {
        byte[] input = Dated("<c r=\"A1\" s=\"1\"><v>43845</v></c>", Style(id, code));
        RedactionReport report = RedactSheet(input, term: term);
        Assert.True(report.Verified, Why(report));
    }

    [Theory]
    [InlineData("[$-419]d\\ mmmm\\ yyyy", false)]
    [InlineData("d\\ mmmm\\ yyyy", true)]
    public void ARemovedDateInWordsThatAreNotWorkedOutCannotBeLookedFor(string code, bool verified)
    {
        RedactionReport report = RedactSheet(Dated("<c r=\"A1\" s=\"1\"><v>43845</v></c>", Style(200, code)), cells: "A1");
        Assert.True(report.Verified == verified, Why(report));
    }

    [Fact]
    public void AWordRunInTheSymbolFontIsReadAsTheLettersItShows()
    {
        byte[] input = Attacks.Docx("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/></w:rPr><w:t>abg</w:t></w:r></w:p>");
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("\u03B1\u03B2\u03B3"));
        using var output = new MemoryStream();
        using Document document = Document.Open(new MemoryStream(input));
        RedactionReport report = document.Redact(plan, output);
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0);
    }

    [Theory]
    [InlineData("<w:p><w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:positionH relativeFrom=\"page\"><wp:align>center</wp:align></wp:positionH></wp:anchor></w:drawing></w:r>{0}</w:p>")]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE   \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>{0}</w:p>")]
    [InlineData("<w:p><w:fldSimple w:instr=\" DATE \\@ &quot;d MMMM yyyy&quot; \"/>{0}</w:p>")]
    public void SettingsAndFieldKeywordsAreNotRemovedText(string paragraph)
    {
        string removed = string.Format(System.Globalization.CultureInfo.InvariantCulture, paragraph, R("Jane Roebuck"));
        string header = string.Format(System.Globalization.CultureInfo.InvariantCulture, paragraph, R("Other words"));
        RedactionReport report = Redact(WithHeader(removed + P(R("keep")), header), new ParagraphRegion(0, 0));
        Assert.True(report.Verified, Why(report));
    }

    [Fact]
    public void WhatAFieldIsGivenIsRemovedText()
    {
        string field = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> HYPERLINK \"https://example.org/roebuck\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        RedactionReport report = Redact(WithHeader(field + P(R("keep")), P(R("see https://example.org/roebuck"))), new ParagraphRegion(0, 0));
        Assert.False(report.Verified, Why(report));
    }

    // [MS-EMF] 2.3.5.8 EMR_EXTTEXTOUTW records, each at its own place.
    private static byte[] Emf(params (string Text, int X, int Y)[] texts)
    {
        var data = new MemoryStream();
        byte[] header = new byte[88];
        BinaryPrimitives.WriteInt32LittleEndian(header, 1);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(4), 88);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(40), 0x464D4520);
        data.Write(header);
        foreach ((string text, int x, int y) in texts)
        {
            byte[] chars = Encoding.Unicode.GetBytes(text);
            byte[] record = new byte[76 + ((chars.Length + 3) & ~3)];
            BinaryPrimitives.WriteInt32LittleEndian(record, 84);
            BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(4), record.Length);
            BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(36), x);
            BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(40), y);
            BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(44), text.Length);
            BinaryPrimitives.WriteInt32LittleEndian(record.AsSpan(48), 76);
            chars.CopyTo(record, 76);
            data.Write(record);
        }

        byte[] end = new byte[20];
        BinaryPrimitives.WriteInt32LittleEndian(end, 14);
        BinaryPrimitives.WriteInt32LittleEndian(end.AsSpan(4), 20);
        data.Write(end);
        return data.ToArray();
    }

    public static TheoryData<string[], int[], bool> Drawn => new()
    {
        { ["Roebuck", "Jane "], [60, 10], false },
        { ["Ja", "ne", "Roebuck"], [10, 22, 60], false },
        // Every record at one point, as when a transform places each: any order may be the one seen.
        { ["buck", "Jane Roe"], [0, 0], false },
        { ["Total", "Sales", "2024"], [10, 60, 120], true },
    };

    [Theory]
    [MemberData(nameof(Drawn))]
    public void MetafileTextIsReadWhereItIsPlaced(string[] texts, int[] places, bool verified)
    {
        byte[] emf = Emf([.. texts.Select((t, i) => (t, places[i], 20))]);
        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.emf", "image/x-emf", emf).Rel("/word/document.xml", "rId7", "image", "/word/media/image1.emf"));
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(input, [RedactionMatch.Literal("Jane Roebuck")], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        Assert.True(report.Verified == verified, Why(report));
    }

    [Fact]
    public void ALineBreakInAShapeReadsTheSameAsInItsCopy()
    {
        const string A = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        CheckNode paragraph = CheckNode.Parse(Encoding.UTF8.GetBytes("<a:p " + A + "><a:r><a:t>Jane Roebuck</a:t></a:r><a:br/><a:r><a:t>17 Elm Street</a:t></a:r></a:p>"), OfficeLimits.Default, []);
        var values = new List<string>();
        CheckXml.Readings(paragraph, new CheckPackageFacts(), values);
        Assert.Contains("Jane Roebuck\n17 Elm Street", values);
    }

    [Theory]
    [InlineData("lo-roundtrip.docm")]
    [InlineData("lo-roundtrip.xlsm")]
    public void AFileWithMacrosIsVerifiedOnlyAfterTheyAreRemoved(string name)
    {
        byte[] input = File.ReadAllBytes(Attacks.Fixture("vba", name));
        using var cleaned = new MemoryStream();
        using (OfficeFile file = Open(name, input))
        {
            Assert.False(Run(file).Verified);
        }

        using (OfficeFile file = Open(name, input))
        {
            _ = file is Document document ? document.RemoveVbaProject() : ((Workbook)file).RemoveVbaProject();
            file.SaveAs(cleaned, file is Document ? OfficeFormat.Docx : OfficeFormat.Xlsx);
        }

        using (OfficeFile file = Open(name.Replace("docm", "docx").Replace("xlsm", "xlsx"), cleaned.ToArray()))
        {
            RedactionReport report = Run(file);
            Assert.True(report.Verified, Why(report));
        }

        static OfficeFile Open(string name, byte[] data) => name.Contains(".doc", StringComparison.Ordinal) ? Document.Open(new MemoryStream(data)) : Workbook.Open(new MemoryStream(data));

        static RedactionReport Run(OfficeFile file)
        {
            var plan = new RedactionPlan();
            plan.Matches.Add(RedactionMatch.Literal("Zqxjkv Wpfl"));
            using var output = new MemoryStream();
            return file.Redact(plan, output);
        }
    }

    [Fact]
    public void MoreSheetNamesThanAreTriedInAHeaderAreNamed()
    {
        string sheets = string.Concat(Enumerable.Range(2, 1100).Select(static i => "<sheet name=\"s" + i + "\" sheetId=\"" + i + "\" r:id=\"rId1\"/>"));
        byte[] input = Attacks.Xlsx(string.Empty, sheetExtra: "<headerFooter><oddHeader>&amp;LPage of &amp;A</oddHeader></headerFooter>", sheets: sheets);
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(input, [RedactionMatch.Literal("quokka")], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        Assert.False(report.Verified);
    }
}

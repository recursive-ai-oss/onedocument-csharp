using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Content the final check reads rather than refusing: markup of unknown namespaces, coded values, converters' leftovers and lists
// that are never used. Each is searched, so text planted in it is still found.
public sealed class ReadWhatWasRefusedTests
{
    private const string Term = "Plovdiv-88213";

    private const string Decl = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>";

    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private const string Body = "<w:p><w:r><w:t>x</w:t></w:r></w:p>";

    private static RedactionReport Check(byte[] package, RedactionMatch? match = null)
    {
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [match ?? RedactionMatch.Literal(Term)], new CheckTerms.Removed(), OfficeLimits.Default, report, default);
        return report;
    }

    private static void Verifies(byte[] package, RedactionMatch? match = null)
    {
        RedactionReport report = Check(package, match);
        Assert.True(report.Verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
    }

    private static void Refused(byte[] package, RedactionMatch? match = null) => Assert.False(Check(package, match).Verified);

    private static byte[] With(string name, string type, byte[] data, string relationship = "customData") =>
        Attacks.Docx(Body, b => b.AddBytes("/" + name, type, data).Rel("/word/document.xml", "rId20", relationship, "/" + name));

    private static byte[] Xml(string markup, string relationship = "customData") => With("word/extra.xml", "application/xml", Encoding.UTF8.GetBytes(Decl + markup), relationship);

    [Theory]
    [InlineData("<q:a xmlns:q=\"urn:q\" q:hashCode=\"1\"><q:b q:v=\"Sofia\">Sofia</q:b></q:a>", true)]
    [InlineData("<q:a xmlns:q=\"urn:q\"><q:b>Plovdiv-88213</q:b></q:a>", false)]
    [InlineData("<q:a xmlns:q=\"urn:q\"><q:b>Plovdiv-</q:b><q:b>88213</q:b></q:a>", false)]
    [InlineData("<q:a xmlns:q=\"urn:q\" first=\"Plovdiv-\" second=\"88213\"/>", false)]
    [InlineData("<w:ext xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:b xmlns:q=\"urn:q\">Plovdiv-</q:b><q:b xmlns:q=\"urn:q\">88213</q:b></w:ext>", false)]
    public void MarkupOfAnUnknownNamespaceIsSearched(string markup, bool verified) => Assert.Equal(verified, Check(Xml(markup)).Verified);

    [Fact]
    public void WordsThatHappenToBeBase64AreNotMarkup()
    {
        // Each of these decodes to bytes that begin with '<' and are not text.
        Verifies(Attacks.Docx("<w:p><w:r><w:t>PERMANENT SIGNING</w:t></w:r></w:p><w:p><w:r><w:t>PE teaching across</w:t></w:r></w:p>"));
    }

    [Theory]
    [InlineData("<a><b>Sofia</b></a>", true)]
    [InlineData("<a><b>Plovdiv-88213</b></a>", false)]
    [InlineData("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>Plovdiv-</w:t></w:r><w:r><w:t>88213</w:t></w:r></w:p></w:body></w:document>", false)]
    [InlineData("<html><body>Sofia</body></html>", false)]
    [InlineData("<a><b>unclosed</a>", false)]
    public void MarkupHeldInBase64IsRead(string markup, bool verified) =>
        Assert.Equal(verified, Check(Xml("<a><blob>" + Convert.ToBase64String(Encoding.UTF8.GetBytes(markup)) + "</blob></a>", "customXml")).Verified);

    [Fact]
    public void PartsWithNothingInThemVerify()
    {
        Verifies(With("word/empty.xml", "application/xml", Encoding.UTF8.GetBytes(Decl + "\r\n")));
        Verifies(With("trash/0000.dat", "application/octet-stream", [0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0]));
        Verifies(With("word/custom.bin", "application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty", Encoding.Unicode.GetBytes("Sofia|1"), "customProperty"));
        Refused(With("word/custom.bin", "application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty", Encoding.Unicode.GetBytes(Term), "customProperty"));
        Refused(With("word/other.bin", "application/octet-stream", [1, 2, 3, 4]));
    }

    private static byte[] Little(uint value) => BitConverter.GetBytes(value);

    // A small JPEG with the given bytes after its end.
    private static byte[] Jpeg(params byte[] after) => [0xFF, 0xD8, 0xFF, 0xE0, 0, 4, 1, 2, 0xFF, 0xD9, .. after];

    // [MS-ODRAW] 2.2.27: a JPEG record, here cut off after part of its identifier.
    private static byte[] CutRecord => [0xA0, 0x46, 0x1D, 0xF0, .. Little(5000), 1, 2, 3, 4, 5, 6, 7, 8, 9];

    // [MS-ODRAW] 2.2.24: an enhanced metafile record, deflated, whose metafile draws the given text.
    private static byte[] MetafileRecord(string text)
    {
        byte[] chars = Encoding.Unicode.GetBytes(text);
        int size = 76 + ((chars.Length + 3) & ~3);
        byte[] draw = new byte[size];
        Little(84).CopyTo(draw, 0);
        Little((uint)size).CopyTo(draw, 4);
        Little((uint)text.Length).CopyTo(draw, 44);
        Little(76).CopyTo(draw, 48);
        chars.CopyTo(draw, 76);
        byte[] header = new byte[88];
        Little(1).CopyTo(header, 0);
        Little(88).CopyTo(header, 4);
        " EMF"u8.CopyTo(header.AsSpan(40));
        byte[] end = [14, 0, 0, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 20, 0, 0, 0];
        using var packed = new MemoryStream();
        using (var deflate = new ZLibStream(packed, CompressionMode.Compress, leaveOpen: true))
        {
            deflate.Write([.. header, .. draw, .. end]);
        }

        byte[] body = [.. new byte[16], .. new byte[32], 0, 0xFE, .. packed.ToArray()];
        return [0x40, 0x3D, 0x1A, 0xF0, .. Little((uint)body.Length), .. body];
    }

    [Fact]
    public void DrawingStoreRecordsAfterAPictureAreRead()
    {
        static byte[] Picture(byte[] data) => With("word/media/a.jpeg", "image/jpeg", data, "image");
        Verifies(Picture(Jpeg(CutRecord)));
        Verifies(Picture(Jpeg(MetafileRecord("Sofia"))));
        Refused(Picture(Jpeg(MetafileRecord(Term))));
        Refused(Picture(Jpeg([.. MetafileRecord("Sofia"), .. CutRecord, .. Encoding.ASCII.GetBytes(Term)])));
        Refused(Picture(Jpeg(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)));
    }

    private static byte[] Numbered(string format, bool used) => Attacks.Docx(
        "<w:p>" + (used ? "<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" : string.Empty) + "<w:r><w:t>x</w:t></w:r></w:p>",
        b => b.Add("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                Decl + "<w:numbering " + W + "><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"" + format + "\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>")
            .Rel("/word/document.xml", "rId21", "numbering", "numbering.xml"));

    [Fact]
    public void ANumberFormatNotWorkedOutMattersOnlyWhereItCanShowTheText()
    {
        Verifies(Numbered("cardinalText", used: false));
        Refused(Numbered("cardinalText", used: true));
        Verifies(Numbered("russianUpper", used: true));
        Refused(Numbered("russianUpper", used: true), RedactionMatch.Literal("\u0411 x"));
        Refused(Numbered("russianUpper", used: true), RedactionMatch.Pattern("Plovdiv"));
    }

    [Theory]
    [InlineData("Annual Quokkason report", "Quokkason", false)]
    [InlineData("Annual report", "Quokkason report summary", true)]
    [InlineData("Quokkason", "Quokkason", false)]
    [InlineData("Letter to Ana Quokkason today", "Ana Quokkason", false)]
    [InlineData("File AB-88213 for review", "AB-88213", false)]
    [InlineData("Sofia Quokkason and Plovdiv", "Quokkason|Plovdiv", false)]
    public void APropertyHoldingWhatARegionRemovedIsRefused(string title, string removed, bool verified)
    {
        var values = new CheckTerms.Removed();
        foreach (string value in removed.Split('|'))
        {
            values.Add(value);
        }

        byte[] package = Attacks.Docx(Body, b => b.Add("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml",
                Decl + "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>" + title + "</dc:title></cp:coreProperties>")
            .Rel(null, "rId7", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"));
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [], values, OfficeLimits.Default, report, default);

        Assert.Equal(verified, report.Verified);
    }

    // A kept formula's stored result may be the same number as a removed one. It is a reason not to verify, whether or not the rest of
    // the file still gives it.
    [Theory]
    [InlineData("<f>A1*2</f><v>88213</v>", "44106.5", false)]
    [InlineData("<f>A1*2</f><v>88213</v>", "1", false)]
    [InlineData("<f>WEBSERVICE(\"x\")</f><v>88213</v>", "1", false)]
    [InlineData("<f>A1&amp;\"-Plovdiv\"</f><v>1</v>", "1", true)]
    public void AStoredResultThatSpellsRemovedTextIsACopy(string formula, string input, bool verified)
    {
        byte[] package = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\"><v>" + input + "</v></c><c r=\"B1\"" + (formula.Contains('&') ? " t=\"str\"" : string.Empty) + ">" + formula + "</c></row>");
        var values = new CheckTerms.Removed();
        values.Add("88213");
        using var workbook = Workbook.Open(new MemoryStream(package));
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [], values, OfficeLimits.Default, report, default, workbook.CalculateForCheck);

        Assert.Equal(verified, report.Verified);
    }

    [Theory]
    [InlineData("<f>Plovdiv1!A88213+88213</f><v>2</v>", true)]
    [InlineData("<f>\"ref 88213\"</f><v>2</v>", false)]
    public void OfAFormulaOnlyWhatItQuotesIsContent(string formula, bool verified)
    {
        var values = new CheckTerms.Removed();
        values.Add("88213");
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(Attacks.Xlsx("<row r=\"1\"><c r=\"B1\">" + formula + "</c></row>"), [], values, OfficeLimits.Default, report, default);

        Assert.Equal(verified, report.Verified);
    }

    // A reader may pass over an element it does not know with all that it holds, so what stands before and after reads as one.
    [Fact]
    public void ContentInsideAnUnknownElementMayBePassedOver() =>
        Refused(Attacks.Docx("<w:p><w:pPr><w:rPr><w:del w:id=\"9\" w:author=\"a\"/></w:rPr></w:pPr><w:r><w:t>Plovdiv-</w:t></w:r></w:p><k:box xmlns:k=\"urn:k\"><w:p><w:r><w:t>xx</w:t></w:r></w:p></k:box><w:p><w:r><w:t>88213</w:t></w:r></w:p>"));
}

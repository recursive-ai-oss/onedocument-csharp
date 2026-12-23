using System.IO.Compression;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Text an application puts together again (formulas, number formats, fields), text cut apart in the XML, pictures and regions.
public class RebuiltTextTests
{
    private const string T = Attacks.T;

    private static RedactionPlan Plan(string literal = T)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(literal));
        return plan;
    }

    private static string All(byte[] zip)
    {
        using var archive = new ZipArchive(new MemoryStream(zip));
        return string.Join("\n", archive.Entries.Select(static e =>
        {
            using var reader = new StreamReader(e.Open());
            return e.FullName + ": " + reader.ReadToEnd();
        }));
    }

    private static (byte[] Output, RedactionReport Report) Redact(OfficeFile file, RedactionPlan plan)
    {
        using (file)
        {
            var output = new MemoryStream();
            RedactionReport report = file.Redact(plan, output);
            return (output.ToArray(), report);
        }
    }

    private static (byte[] Output, RedactionReport Report) Word(byte[] input, RedactionPlan? plan = null) => Redact(Document.Open(new MemoryStream(input)), plan ?? Plan());

    private static string Why(RedactionReport r) => string.Join("; ", r.Survivors) + string.Join("; ", r.Gaps);

    [Fact]
    public void AFormulaThatRebuildsTheTextIsReplacedByItsResult()
    {
        using var wb = Workbook.Create();
        Worksheet ws = wb.Sheets.Count > 0 ? wb.Sheets[0] : wb.Sheets.Add("Sheet1");
        ws["A1"].SetString("John");
        ws["B1"].SetString("Smith");
        ws["C1"].Formula = "A1&\" \"&B1";
        ws["D1"].Formula = "LEN(A1)";
        var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);

        // Saved without stored results, so only calculating finds the match.
        (byte[] output, RedactionReport report) = Redact(Workbook.Open(new MemoryStream(saved.ToArray())), Plan("John Smith"));
        Assert.True(report.Verified, Why(report));
        Assert.Contains(report.Items, static i => i.Category == "formula-replaced" && i.Location.EndsWith("C1", StringComparison.Ordinal));
        using var result = Workbook.Open(new MemoryStream(output));
        result.RecalculateAll();
        Assert.Null(result.Sheets[0]["C1"].Formula);
        Assert.DoesNotContain("John Smith", result.Sheets[0]["C1"].FormattedText, StringComparison.Ordinal);
        Assert.Equal("LEN(A1)", result.Sheets[0]["D1"].Formula);
    }

    [Theory]
    [InlineData("<row r=\"1\"><c r=\"A1\"><f t=\"shared\" ref=\"A1:A2\" si=\"0\">\"QUO\"&amp;\"KKA4419\"</f></c></row><row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/></c></row>")]
    [InlineData("<row r=\"1\"><c r=\"A1\"><f t=\"array\" ref=\"A1:A2\">\"QUO\"&amp;\"KKA4419\"</f></c></row><row r=\"2\"><c r=\"A2\"><v>0</v></c></row>")]
    public void SharedAndArrayFormulasAreReplacedAsAGroup(string rows)
    {
        (byte[] output, RedactionReport report) = Redact(Workbook.Open(new MemoryStream(Attacks.Xlsx(rows))), Plan());
        Assert.True(report.Verified, Why(report));
        using var result = Workbook.Open(new MemoryStream(output));
        result.RecalculateAll();
        foreach (string cell in (string[])["A1", "A2"])
        {
            Assert.DoesNotContain("QUO", result.Sheets[0][cell].FormattedText, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TextThatOnlyANumberFormatShowsIsReplaced()
    {
        using var wb = Workbook.Create();
        Worksheet ws = wb.Sheets.Count > 0 ? wb.Sheets[0] : wb.Sheets.Add("Sheet1");
        ws["A1"].SetNumber(4419);
        ws.Range("A1").NumberFormat = "\"QUOKKA\"0";
        var saved = new MemoryStream();
        wb.SaveAs(saved, OfficeFormat.Xlsx);
        (byte[] output, RedactionReport report) = Redact(Workbook.Open(new MemoryStream(saved.ToArray())), Plan());
        Assert.True(report.Verified, Why(report));
        using var result = Workbook.Open(new MemoryStream(output));
        Assert.DoesNotContain("QUOKKA", result.Sheets[0]["A1"].FormattedText, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("NOSUCHFUNCTION(1)")]
    [InlineData("CELL(\"filename\")")]
    [InlineData("[1]Sheet1!A1")]
    [InlineData("SUM((")]
    public void AFormulaThatCannotBeCalculatedIsCheckedByWhatItStored(string formula)
    {
        foreach (bool stored in (bool[])[true, false])
        {
            byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"str\"><f>" + formula + "</f>" + (stored ? "<v>ok</v>" : string.Empty) + "</c></row>");
            (_, RedactionReport report) = Redact(Workbook.Open(new MemoryStream(input)), Plan());
            Assert.Equal(stored, report.Verified);
            Assert.Contains(report.Gaps, g => g.Code == (stored ? "redaction.formula-not-calculated" : "redaction.unchecked") && g.Location.EndsWith("A1", StringComparison.Ordinal));
        }
    }

    [Fact]
    public void AFieldWhoseResultLostTextBecomesPlainText()
    {
        const string Body = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> REF bm </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
            + "<w:r><w:t>QUOKKA4419</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p><w:p><w:fldSimple w:instr=\" DOCPROPERTY x \"><w:r><w:t>QUOKKA4419</w:t></w:r></w:fldSimple></w:p>";
        (byte[] output, RedactionReport report) = Word(Attacks.Docx(Body));
        Assert.True(report.Verified, Why(report));
        string xml = All(output);
        Assert.DoesNotContain("fldChar", xml, StringComparison.Ordinal);
        Assert.DoesNotContain("instrText", xml, StringComparison.Ordinal);
        Assert.DoesNotContain("fldSimple", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void AFieldThatPutsTextTogetherIsNotVerified()
    {
        const string Body = "<w:p><w:fldSimple w:instr=\" QUOTE &quot;QUO&quot; &quot;KKA4419&quot; \"><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>";
        (_, RedactionReport report) = Word(Attacks.Docx(Body));
        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.unchecked" && g.Location.Contains("QUOTE", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("<c><![CDATA[QUO]]>&#75;&#75;&#65;4419</c>")]
    [InlineData("<c>QUO<!-- note -->KKA4419</c>")]
    [InlineData("<c>QUO<?pi x?>KKA4419</c>")]
    [InlineData("<c><d/>QUO<!-- note -->KKA4419<d/></c>")]
    public void CharacterDataCutInPiecesIsReadAsOne(string element)
    {
        byte[] input = Attacks.Docx("<w:p/>", b => b.Add("/customXml/item1.xml", "application/xml", "<a>" + element + "</a>").Rel("/word/document.xml", "rId2", "customXml", "../customXml/item1.xml"));
        (byte[] output, RedactionReport report) = Word(input);
        Assert.True(report.Verified, Why(report));
        Assert.True(report.TotalReplacements > 0);
        Assert.DoesNotContain("KKA", All(output), StringComparison.Ordinal);
    }

    [Fact]
    public void AParagraphRegionPastTheEndIsAGap()
    {
        var plan = new RedactionPlan();
        plan.Regions.Add(new ParagraphRegion(40, 41));
        (_, RedactionReport report) = Word(Attacks.Docx("<w:p/>"), plan);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.region-failed");
        Assert.False(report.Verified);
    }

    [Theory]
    [InlineData("text-record", false)]
    [InlineData("no-text", true)]
    public void AMetafileWithTextRecordsIsNotVerified(string kind, bool verified)
    {
        // [MS-EMF]: a header record, an optional EMR_EXTTEXTOUTW record and the end record.
        var emf = new MemoryStream();
        var w = new BinaryWriter(emf);
        w.Write(1);
        w.Write(88);
        w.Write(new byte[32]);
        w.Write(0x464D4520);
        w.Write(new byte[44]);
        if (kind == "text-record")
        {
            w.Write(0x54);
            w.Write(16);
            w.Write(0L);
        }

        w.Write(0x0E);
        w.Write(20);
        w.Write(new byte[12]);
        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.emf", "image/x-emf", emf.ToArray()).Rel("/word/document.xml", "rId2", "image", "media/image1.emf"));
        (_, RedactionReport report) = Word(input);
        Assert.Equal(verified, report.Verified);
        Assert.Contains(report.Gaps, static g => g.Location == "word/media/image1.emf");
    }

    [Fact]
    public void ACharacterReferenceInPictureMetadataIsDecoded()
    {
        // PNG: the signature, an iTXt chunk holding XMP, and the end chunk (the check does not read the sums).
        var png = new MemoryStream();
        png.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        foreach ((string type, byte[] data) in new[] { ("iTXt", "XML:com.adobe.xmp\0\0\0\0\0<x>QUOKKA&#x34;419</x>"u8.ToArray()), ("IEND", Array.Empty<byte>()) })
        {
            png.Write([0, 0, 0, (byte)data.Length]);
            png.Write(System.Text.Encoding.ASCII.GetBytes(type));
            png.Write(data);
            png.Write(new byte[4]);
        }

        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/image1.png", "image/png", png.ToArray()).Rel("/word/document.xml", "rId2", "image", "media/image1.png"));
        (_, RedactionReport report) = Word(input);
        Assert.False(report.Verified, Why(report));
    }

    [Fact]
    public void AThumbnailOfAPartIsRemoved()
    {
        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/media/preview.jpeg", "image/jpeg", [0xFF, 0xD8, 0xFF, 0xD9])
            .Rel("/word/document.xml", "rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail", "media/preview.jpeg"));
        (byte[] output, RedactionReport report) = Word(input);
        Assert.True(report.Verified, Why(report));
        Assert.DoesNotContain("preview.jpeg", All(output), StringComparison.Ordinal);
    }
}

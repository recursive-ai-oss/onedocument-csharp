using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Presentations;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

/// <summary>What a report says about content it did not judge or read, and text in the zip headers.</summary>
public sealed class ReportGapTests
{
    static ReportGapTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        SpreadsheetFormats.Register(FormatRegistry.Default);
        PresentationFormats.Register(FormatRegistry.Default);
    }

    private const string ShortValues = "redaction.region-short-values";
    private const string NotRead = "redaction.not-read";

    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    private static string Para(string text) => "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static (RedactionReport Report, byte[] Output) Redact(byte[] input, RedactionRegion? region = null, string? literal = null, OfficeKind kind = OfficeKind.Document)
    {
        var plan = new RedactionPlan();
        if (region is not null)
        {
            plan.Regions.Add(region);
        }

        if (literal is not null)
        {
            plan.Matches.Add(RedactionMatch.Literal(literal));
        }

        var source = new MemoryStream(input);
        using OfficeFile file = kind switch
        {
            OfficeKind.Workbook => Workbook.Open(source),
            OfficeKind.Presentation => Presentation.Open(source),
            _ => Document.Open(source),
        };
        using var output = new MemoryStream();
        RedactionReport report = file.Redact(plan, output);
        return (report, output.ToArray());
    }

    private static RedactionReport FirstParagraph(string removed, string other) => Redact(Attacks.Docx(Para(removed) + Para(other)), new ParagraphRegion(0, 0)).Report;

    [Theory]
    [InlineData("42", "Age: 42")]
    [InlineData("7", "Ward 7")]
    [InlineData("No", "Answer: No")]
    [InlineData("42", "42")]
    [InlineData("42", "nothing")]
    public void ARemovedShortValueIsAlwaysReported(string removed, string other)
    {
        RedactionReport report = FirstParagraph(removed, other);

        RedactionGap gap = Assert.Single(report.Gaps, static g => g.Code == ShortValues);
        Assert.DoesNotContain(removed, gap.Message + gap.Location, StringComparison.Ordinal);
        Assert.True(report.Verified, string.Join("; ", report.Gaps.Select(static g => g.Code + " " + g.Location)));
    }

    [Fact]
    public void NoShortValueNoEntry()
    {
        Assert.DoesNotContain(FirstParagraph("Secret words", "Ward 7").Gaps, static g => g.Code == ShortValues);

        byte[] book = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Secret words</t></is></c></row>");
        Assert.DoesNotContain(Redact(book, new CellRangeRegion("Sheet1", "A1"), kind: OfficeKind.Workbook).Report.Gaps, static g => g.Code == ShortValues);

        Assert.DoesNotContain(Redact(Torture.Pptx(), new SlideRegion(2), kind: OfficeKind.Presentation).Report.Gaps, static g => g.Code == ShortValues);
    }

    [Theory]
    [InlineData("Smith", "Mr Smithson left", true)]
    [InlineData("Smith", "Mr Smith left", false)]
    [InlineData("Smiths", "Mr Smithson left", false)]
    public void FiveCharactersCountAsWordsAndSixAnywhere(string removed, string other, bool verified)
    {
        RedactionReport report = FirstParagraph(removed, other);

        Assert.Equal(verified, report.Verified);
        Assert.Equal(!verified, report.Gaps.Any(static g => g.Code == "redaction.region-copy"));
    }

    private static byte[] Pictured() => Attacks.Docx(Para("Secret words") + Para("kept"), static b => b
        .AddBytes("/word/media/a.png", "image/png", Png)
        .AddBytes("/word/media/b.png", "image/png", Png)
        .Rel("/word/document.xml", "rId10", "image", "media/a.png")
        .Rel("/word/document.xml", "rId11", "image", "media/b.png"));

    [Theory]
    [InlineData(null)]
    [InlineData("words")]
    public void EachPictureOfADocumentIsListedOnce(string? literal)
    {
        RedactionReport report = Redact(Pictured(), new ParagraphRegion(0, 0), literal).Report;

        Assert.Equal(["word/media/a.png", "word/media/b.png"], report.Gaps.Where(static g => g.Code == NotRead).Select(static g => g.Location).Order(StringComparer.Ordinal));
    }

    [Fact]
    public void EachPictureOfADeckIsListedWithRegionsAlone()
    {
        byte[] deck = Attacks.Mutate(Torture.Pptx(), static p =>
        {
            p.AddPart("/ppt/media/second.png", "image/png", Png);
            Attacks.AddRel(p, "/ppt/slides/slide1.xml", "rId90", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "../media/second.png");
        });

        RedactionReport report = Redact(deck, new SlideRegion(2), kind: OfficeKind.Presentation).Report;

        string[] listed = [.. report.Gaps.Where(static g => g.Code == NotRead).Select(static g => g.Location)];
        Assert.Contains("ppt/media/image1.png", listed);
        Assert.Contains("ppt/media/second.png", listed);
        Assert.Equal(listed.Length, listed.Distinct().Count());
    }

    // A field nobody defines, holding the text.
    private static byte[] Field(string text)
    {
        byte[] data = Encoding.UTF8.GetBytes(text);
        return [0x34, 0x12, (byte)data.Length, 0, .. data];
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void TextInAnExtraFieldIsRemoved(bool local, bool central)
    {
        const string Secret = Attacks.T;
        byte[] document = Attacks.Docx(Para(Secret) + Para("kept"));
        byte[] input = Attacks.ZipWithExtra(document, _ => local ? Field(Secret) : [], _ => central ? Field(Secret) : []);

        foreach ((RedactionRegion? region, string? literal) in new (RedactionRegion?, string?)[] { (null, Secret), (new ParagraphRegion(0, 0), null) })
        {
            (RedactionReport report, byte[] output) = Redact(input, region, literal);

            Assert.True(report.Verified, string.Join("; ", report.Gaps.Select(static g => g.Code + " " + g.Location + " " + g.Message)));
            // Local headers are written afresh; central ones are carried over and have to be blanked.
            Assert.Equal(central, report.Items.Any(static i => i.Category == "zip-metadata"));
            Assert.Equal(-1, output.AsSpan().IndexOf(Encoding.UTF8.GetBytes(Secret)));
            using Document opened = Document.Open(new MemoryStream(output));
            Assert.Contains("kept", opened.ExtractText(), StringComparison.Ordinal);
        }
    }

    // A package inside the file that nothing else changes keeps its own headers.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TextInAnExtraFieldOfAnEmbeddedPackageIsRemoved(bool pattern)
    {
        byte[] inner = Attacks.ZipWithExtra(Attacks.Xlsx("<row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"), _ => Field(Attacks.T), _ => []);
        byte[] input = Attacks.Docx(Para("kept"), b => b
            .AddBytes("/word/embeddings/sheet.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", inner)
            .Rel("/word/document.xml", "rId10", "package", "embeddings/sheet.xlsx"));

        var plan = new RedactionPlan();
        plan.Matches.Add(pattern ? RedactionMatch.Pattern("QUOKKA[0-9]+") : RedactionMatch.Literal(Attacks.T));
        using Document file = Document.Open(new MemoryStream(input));
        using var output = new MemoryStream();
        RedactionReport report = file.Redact(plan, output);

        Assert.True(report.Verified, string.Join("; ", report.Gaps.Select(static g => g.Code + " " + g.Location + " " + g.Message)));
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(output.ToArray()));
        using var written = new MemoryStream();
        using (Stream entry = archive.GetEntry("word/embeddings/sheet.xlsx")!.Open())
        {
            entry.CopyTo(written);
        }

        Assert.Equal(-1, written.ToArray().AsSpan().IndexOf(Encoding.UTF8.GetBytes(Attacks.T)));
    }

    [Fact]
    public void AnEmbeddedRtfNestedPastTheLimitIsNotVerified()
    {
        byte[] rtf = Encoding.ASCII.GetBytes("{\\rtf1 " + new string('{', 300) + "text" + new string('}', 301));
        byte[] input = Attacks.Docx(Para("kept"), b => b
            .AddBytes("/word/afchunk.rtf", "application/rtf", rtf)
            .Rel("/word/document.xml", "rId10", "aFChunk", "afchunk.rtf"));

        RedactionReport report = Redact(input, literal: Attacks.T).Report;

        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, static g => g.Code == "redaction.depth");
    }

    [Fact]
    public void TheZip64SizesOfAHeaderStayAndAllElseGoes()
    {
        // Text in a field, and bytes that are no field at all after it.
        byte[] extra = [.. Field(Attacks.T), .. Encoding.UTF8.GetBytes(Attacks.T)];
        byte[] zip = Attacks.ZipWithExtra(Attacks.Docx(Para("kept")), _ => extra, _ => extra, zip64: true);

        Assert.True(ZipMetadata.Clear(zip) > 0);

        Assert.Equal(-1, zip.AsSpan().IndexOf(Encoding.UTF8.GetBytes(Attacks.T)));
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(zip));
        Assert.All(archive.Entries, static e =>
        {
            using var reader = new StreamReader(e.Open());
            Assert.Equal(e.Length, Encoding.UTF8.GetByteCount(reader.ReadToEnd()) + 0L);
        });
        using Document opened = Document.Open(new MemoryStream(zip));
        Assert.Contains("kept", opened.ExtractText(), StringComparison.Ordinal);
        Assert.Equal(0, ZipMetadata.Clear(zip));
    }
}

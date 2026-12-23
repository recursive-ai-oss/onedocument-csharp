using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Text a reader sees that a formula puts into a link, that the Symbol font draws, or that automatic numbering writes.
public class LateHoleTests
{
    private const string Pml = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Ns = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    private static (string Output, RedactionReport Report) Redact(byte[] input, string literal)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(literal));
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()));
        var all = new StringBuilder();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            using var reader = new StreamReader(entry.Open());
            all.Append(reader.ReadToEnd());
        }

        return (all.ToString(), report);
    }

    private static byte[] Slide(string paragraphs)
    {
        var b = new PackageBuilder();
        b.Add("/ppt/presentation.xml", Pml + "presentation.main+xml", "<p:presentation " + Ns + "><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId1\"/></p:sldIdLst></p:presentation>")
            .Add("/ppt/slides/slide1.xml", Pml + "slide+xml", "<p:sld " + Ns + "><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"t\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>" + paragraphs + "</p:txBody></p:sp></p:spTree></p:cSld></p:sld>")
            .Rel("/", "rId1", "officeDocument", "ppt/presentation.xml")
            .Rel("/ppt/presentation.xml", "rId1", "slide", "slides/slide1.xml");
        return b.Build();
    }

    [Fact]
    public void ALinkPutTogetherByItsFormulaGoes()
    {
        (string output, RedactionReport report) = Redact(Attacks.Xlsx("<row r=\"1\"><c r=\"C1\" t=\"str\"><f>HYPERLINK(\"http://e.com/QUO\"&amp;\"KKA4419\",\"here\")</f><v>here</v></c></row>"), "QUOKKA4419");
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.DoesNotContain("KKA4419", output, StringComparison.Ordinal);
        Assert.Contains("here", output, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<a:rPr><a:sym typeface=\"Symbol\"/></a:rPr>", "&#xF041;&#xF042;")]
    [InlineData("<a:rPr><a:latin typeface=\"Symbol\"/></a:rPr>", "AB")]
    public void DrawingTextInTheSymbolFontIsReadAsDrawn(string properties, string stored)
    {
        (string output, RedactionReport report) = Redact(Slide("<a:p><a:r>" + properties + "<a:t>" + stored + "</a:t></a:r></a:p>"), "\u0391\u0392");
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.True(report.TotalReplacements > 0);
        Assert.Contains("\u2588\u2588", output, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAutomaticNumberReadsOnIntoItsParagraph()
    {
        const string Paragraph = "<a:p><a:pPr><a:buAutoNum type=\"arabicPlain\" startAt=\"44\"/></a:pPr><a:r><a:t>19</a:t></a:r></a:p>";
        (string output, RedactionReport report) = Redact(Slide(Paragraph), "4419");
        Assert.False(report.Verified && output.Contains(">19<", StringComparison.Ordinal), "verified with the number and its paragraph still spelling the text");
    }
}

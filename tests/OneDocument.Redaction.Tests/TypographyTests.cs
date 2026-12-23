using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// A plain-text search does not tell straight from curly quotes, ordinary from no-break spaces and hyphens, and does not see soft hyphens.
public class TypographyTests
{
    private static string R(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static (string Output, RedactionReport Report) Redact(byte[] input, RedactionMatch match)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(match);
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        using var archive = new ZipArchive(new MemoryStream(output.ToArray()));
        var sb = new StringBuilder();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            using var copy = new MemoryStream();
            using Stream s = entry.Open();
            s.CopyTo(copy);
            sb.Append(Encoding.UTF8.GetString(copy.ToArray())).Append(Encoding.Unicode.GetString(copy.ToArray()));
        }

        return (sb.ToString(), report);
    }

    [Theory]
    [InlineData("O'Quokka", "O\u2019Quokka")]
    [InlineData("O\u2019Quokka", "O'Quokka")]
    [InlineData("\"Quokka\"", "\u201CQuokka\u201D")]
    [InlineData("Jane Quokka", "Jane\u00A0Quokka")]
    [InlineData("Anne-Quokka", "Anne\u2011Quokka")]
    [InlineData("Quokkaberry", "Quok\u00ADkaberry")]
    [InlineData("Quok\u00ADkaberry", "Quokkaberry")]
    public void ALiteralTakesTheTypographicForms(string search, string written)
    {
        // Whole in one run, and split between two.
        foreach (string body in (string[])[R("a " + written + " b"), R("a " + written[..3]) + R(written[3..] + " b")])
        {
            (string output, RedactionReport report) = Redact(Attacks.Docx("<w:p>" + body + "</w:p>"), RedactionMatch.Literal(search));
            Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
            Assert.True(report.TotalReplacements > 0);
            Assert.DoesNotContain("uokka", output, StringComparison.Ordinal);
            Assert.DoesNotContain("kaberry", output, StringComparison.Ordinal);
            Assert.Contains(report.Gaps, static g => g.Code == "redaction.typographic-variant");
        }
    }

    [Theory]
    [InlineData("<w:r><w:t>Anne</w:t><w:noBreakHyphen/><w:t>Quokka</w:t></w:r>", "Anne-Quokka")]
    [InlineData("<w:r><w:t>Anne-Quok</w:t><w:softHyphen/><w:t>ka</w:t></w:r>", "Anne-Quokka")]
    public void TheElementFormsAreTakenToo(string run, string search)
    {
        (string output, RedactionReport report) = Redact(Attacks.Docx("<w:p>" + run + "</w:p>"), RedactionMatch.Literal(search));
        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.DoesNotContain("Quok", output, StringComparison.Ordinal);
    }

    [Fact]
    public void BinaryTextIsReadTheSameWay()
    {
        byte[] data = [.. new byte[16], .. Encoding.Unicode.GetBytes("O\u2019Quok\u00ADka4419"), .. new byte[8], .. Encoding.UTF8.GetBytes("O\u2019Quokka4419"), 0, 0];
        byte[] input = Attacks.Docx("<w:p/>", b => b.AddBytes("/word/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject", data));
        (string output, _) = Redact(input, RedactionMatch.Literal("O'Quokka4419"));
        Assert.DoesNotContain("4419", output, StringComparison.Ordinal);
    }

    [Fact]
    public void APatternIsMatchedAsWritten()
    {
        (string output, RedactionReport report) = Redact(Attacks.Docx("<w:p>" + R("O\u2019Quokka") + "</w:p>"), RedactionMatch.Pattern("O'Quokka"));
        Assert.Contains("O\u2019Quokka", output, StringComparison.Ordinal);
        Assert.Equal(0, report.TotalReplacements);
        Assert.DoesNotContain(report.Gaps, static g => g.Code == "redaction.typographic-variant");
    }

    [Fact]
    public void AnExactMatchIsNotReportedAsAVariant()
    {
        (_, RedactionReport report) = Redact(Attacks.Docx("<w:p>" + R("Jane Quokka") + "</w:p>"), RedactionMatch.Literal("jane quokka", ignoreCase: true));
        Assert.True(report.Verified);
        Assert.DoesNotContain(report.Gaps, static g => g.Code == "redaction.typographic-variant");
    }
}

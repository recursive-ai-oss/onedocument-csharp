using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// What the format itself writes (types, choices, positions, references, built-in names) is never rewritten, whatever is redacted.
public class FormatValueTests
{
    private static (RedactionReport Report, byte[] Output) Redact(byte[] input, RedactionMatch match)
    {
        var plan = new RedactionPlan();
        plan.Matches.Add(match);
        using var output = new MemoryStream();
        using OfficeFile file = Office.Open(RecursiveAI.OneDocument.IO.ByteSource.FromMemory(input));
        RedactionReport report = file.Redact(plan, output);
        return (report, output.ToArray());
    }

    private static string Part(byte[] package, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(package));
        using var reader = new StreamReader(zip.GetEntry(name)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    [Theory]
    [InlineData("inline")]
    [InlineData("Str")]
    public void ACellTypeSurvivesATermThatSpellsIt(string term)
    {
        byte[] input = Attacks.Xlsx("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>an inline Str note</t></is></c><c r=\"B1\" t=\"str\"><f>\"x\"</f><v>x</v></c></row>");

        (_, byte[] output) = Redact(input, RedactionMatch.Literal(term));

        string sheet = Part(output, "xl/worksheets/sheet1.xml");
        Assert.Contains("t=\"inlineStr\"", sheet, StringComparison.Ordinal);
        Assert.Contains("t=\"str\"", sheet, StringComparison.Ordinal);
        Assert.DoesNotContain(">an " + (term == "inline" ? "inline" : "inline Str"), sheet, StringComparison.Ordinal);
        using var opened = Workbook.Open(new MemoryStream(output));
        Assert.Contains("note", opened.ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void APatternForDigitsLeavesPositionsSizesAndReferences()
    {
        byte[] input = Attacks.Xlsx(
            "<row r=\"1\"><c r=\"A1\"><v>4419</v></c><c r=\"B1\"><f>A1*2+Data!C3+SUM(D4:D5)+LOG10(100)</f><v>8838</v></c></row>",
            workbookExtra: string.Empty);

        (_, byte[] output) = Redact(input, RedactionMatch.Pattern("[0-9]+"));

        string sheet = Part(output, "xl/worksheets/sheet1.xml");
        Assert.Contains("<row r=\"1\">", sheet, StringComparison.Ordinal);
        Assert.Contains("r=\"A1\"", sheet, StringComparison.Ordinal);
        Assert.DoesNotContain("4419", sheet, StringComparison.Ordinal);
        using var opened = Workbook.Open(new MemoryStream(output));
        Assert.NotNull(opened.ExtractText());
    }

    [Fact]
    public void ADocumentKeepsItsChoicesAndSizesAndLosesTheText()
    {
        byte[] input = Attacks.Docx("<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"24\"/></w:rPr><w:t>center 24</w:t></w:r></w:p>");

        foreach (RedactionMatch match in new[] { RedactionMatch.Literal("center"), RedactionMatch.Literal("24") })
        {
            (_, byte[] output) = Redact(input, match);
            string body = Part(output, "word/document.xml");
            Assert.Contains("<w:jc w:val=\"center\"/>", body, StringComparison.Ordinal);
            Assert.Contains("<w:sz w:val=\"24\"/>", body, StringComparison.Ordinal);
            Assert.DoesNotContain(">center 24<", body, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void ANumberInAPositionIsNotCountedAsLeftOver()
    {
        byte[] input = Attacks.Docx("<w:p><w:pPr><w:ind w:left=\"4419\"/></w:pPr><w:r><w:t>code 4419</w:t></w:r></w:p>");

        (RedactionReport report, byte[] output) = Redact(input, RedactionMatch.Literal("4419"));

        Assert.Contains("w:left=\"4419\"", Part(output, "word/document.xml"), StringComparison.Ordinal);
        // The search written with the removal names a part without a leading slash; the independent final check has its own rules.
        Assert.DoesNotContain(report.Survivors, static s => !s.Location.StartsWith('/'));
    }

    [Fact]
    public void TextWhereTheSchemaHasANumberIsStillRemoved()
    {
        byte[] input = Attacks.Docx("<w:p><w:pPr><w:ind w:left=\"QUOKKA4419\"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>");

        (_, byte[] output) = Redact(input, RedactionMatch.Literal("QUOKKA4419"));

        Assert.DoesNotContain("QUOKKA4419", Part(output, "word/document.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void APropertyWithATypeBecomesTextAndADateGoes()
    {
        const string Xml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>";
        byte[] input = Attacks.Docx("<w:p><w:r><w:t>x</w:t></w:r></w:p>", b => b
            .Add("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml", Xml
                + "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">"
                + "<property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Account\"><vt:i4>4419</vt:i4></property></Properties>"));

        (_, byte[] output) = Redact(input, RedactionMatch.Literal("4419"));

        string properties = Part(output, "docProps/custom.xml");
        Assert.DoesNotContain("4419", properties, StringComparison.Ordinal);
        Assert.Contains("lpwstr", properties, StringComparison.Ordinal);
        Assert.Contains("pid=\"2\"", properties, StringComparison.Ordinal);
    }
}

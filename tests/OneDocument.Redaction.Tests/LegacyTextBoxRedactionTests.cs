using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;
using RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

namespace RecursiveAI.OneDocument.Redaction.Tests;

/// <summary>Text that stands only in a text box of a legacy workbook is carried into the converted file, so redaction must reach it there.</summary>
public class LegacyTextBoxRedactionTests
{
    private const string Secret = "Quokka4419";

    private static byte[] Book() => XlsDrawingBuilder.File(
    [
        new XlsDrawn(Text: "The code is Quokka4419\nkeep it") { Runs = [(0, 0), (15, 1)] },
        new XlsDrawn(ObjectType: 0x00) { Members = [new XlsDrawn(Text: "grouped " + Secret)] },
    ]);

    private static Dictionary<string, string> Parts(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        return zip.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var reader = new StreamReader(e.Open(), Encoding.UTF8);
            return reader.ReadToEnd();
        });
    }

    private static string Text(string xml) => System.Text.RegularExpressions.Regex.Replace(xml, "<[^>]*>", string.Empty);

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xls")]
    public void AWordThatStandsOnlyInATextBoxIsRemoved(string extension)
    {
        string directory = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string converted = Path.Combine(directory, "converted.xlsx");
            string source = Path.Combine(directory, "source" + extension);
            using (Workbook workbook = Workbook.Open(new MemoryStream(Book())))
            {
                workbook.SaveAs(source);
                workbook.SaveAs(converted);
            }

            // The box of the converted file holds the word before redaction, split over two runs.
            Assert.Contains(Secret, Text(Parts(converted)["xl/drawings/drawing1.xml"]), StringComparison.Ordinal);
            Assert.Contains("grouped " + Secret, Text(Parts(converted)["xl/drawings/drawing1.xml"]), StringComparison.Ordinal);

            string output = Path.Combine(directory, "redacted.xlsx");
            var plan = new RedactionPlan();
            plan.Matches.Add(RedactionMatch.Literal(Secret));
            RedactionReport report = Office.Redact(source, output, plan);
            Assert.True(report.Verified, string.Join("; ", report.Gaps) + string.Join("; ", report.Survivors));
            Dictionary<string, string> parts = Parts(output);
            Assert.DoesNotContain(parts, p => p.Value.Contains("Quokka", StringComparison.Ordinal) || Text(p.Value).Contains("Quokka", StringComparison.Ordinal));
            Assert.Contains("keep it", Text(parts["xl/drawings/drawing1.xml"]), StringComparison.Ordinal);

            // Redacted back into a legacy workbook, the word is gone there too.
            string legacy = Path.Combine(directory, "redacted.xls");
            RedactionReport again = Office.Redact(source, legacy, plan);
            Assert.True(again.Verified, string.Join("; ", again.Gaps) + string.Join("; ", again.Survivors));
            string reopened = Path.Combine(directory, "reopened.xlsx");
            using (Workbook workbook = Workbook.Open(legacy))
            {
                workbook.SaveAs(reopened);
            }

            string box = Text(Parts(reopened)["xl/drawings/drawing1.xml"]);
            Assert.DoesNotContain("Quokka", box, StringComparison.Ordinal);
            Assert.Contains("keep it", box, StringComparison.Ordinal);
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    // A shape that follows a cell shows its text: taking the cell out must not leave that text behind unsaid.
    [Fact]
    public void RedactingTheCellABoxFollowsDoesNotLeaveItsTextUnreported()
    {
        string directory = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string source = Path.Combine(directory, "source.xls");
            File.WriteAllBytes(source, XlsBuilder.InCompoundFile(XlsBuilder.Workbook(
            [
                ("S", [XlsBuilder.Label(0, 11, 15, Secret), .. XlsDrawingBuilder.Records(new XlsDrawn(Text: Secret) { Linked = true })]),
            ])));
            var plan = new RedactionPlan();
            plan.Regions.Add(new CellRangeRegion("S", "L1"));
            string output = Path.Combine(directory, "redacted.xlsx");
            RedactionReport report = Office.Redact(source, output, plan);
            Assert.False(report.Verified && Parts(output).Values.Any(v => v.Contains(Secret, StringComparison.Ordinal)));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void SanitisingRemovesTheTextBoxOfAHiddenSheet()
    {
        byte[] file = XlsBuilder.InCompoundFile(XlsBuilder.Workbook(
        [
            ("Shown", [XlsBuilder.Number(0, 0, 15, 1)]),
            ("Hidden", [.. XlsDrawingBuilder.Records(new XlsDrawn(Text: Secret))]),
        ]));
        using Workbook source = Workbook.Open(new MemoryStream(file));
        source.Sheets["Hidden"].State = SheetState.Hidden;
        source.Sanitize();
        using var saved = new MemoryStream();
        source.SaveAs(saved, OfficeFormat.Xlsx);
        saved.Position = 0;
        using var zip = new ZipArchive(saved, ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in zip.Entries)
        {
            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            Assert.DoesNotContain(Secret, reader.ReadToEnd(), StringComparison.Ordinal);
        }
    }
}

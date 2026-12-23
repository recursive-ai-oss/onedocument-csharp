using System.Globalization;
using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Redaction calculates running totals from one reading of their data; the totals are the ones SUM gives.
public class RunningSumTests
{
    [Fact]
    public void ATotalThatShowsTheTextIsFoundAndTheOthersKeepTheirs()
    {
        var rows = new StringBuilder();
        for (int i = 1; i <= 600; i++)
        {
            string a = i == 400 ? "<c r=\"A400\" t=\"str\"><v>gap</v></c>" : string.Create(CultureInfo.InvariantCulture, $"<c r=\"A{i}\"><v>{i}.1</v></c>");
            rows.Append(CultureInfo.InvariantCulture, $"<row r=\"{i}\">{a}<c r=\"B{i}\"><f>SUM($A$1:A{i})</f></c></row>");
        }

        using var plain = Workbook.Open(new MemoryStream(Attacks.Xlsx(rows.ToString())));
        plain.RecalculateAll();
        string secret = plain.Sheets[0]["B500"].Value.ToString();

        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal(secret));
        using var output = new MemoryStream();
        using var workbook = Workbook.Open(new MemoryStream(Attacks.Xlsx(rows.ToString())));
        RedactionReport report = workbook.Redact(plan, output);

        Assert.True(report.Verified, string.Join("; ", report.Survivors) + string.Join("; ", report.Gaps));
        Assert.Contains(report.Items, static i => i.Category == "formula-replaced" && i.Location.EndsWith("B500", StringComparison.Ordinal));
        Assert.Single(report.Items, static i => i.Category == "formula-replaced");
    }
}
